"""追踪错误业务数据的后果，包括流程阻断与实际报告中的差异。"""

import shutil
import sys

import pytest
from openpyxl import load_workbook

from integration_support import Case, DIRECT_RECORD, JOB, JOB_RECORD, PROGRAM, SECOND_PROGRAM


pytestmark = pytest.mark.input_error


def blocked(exit_code, *messages):
    return {
        '退出码': exit_code,
        '新报告扩展名': [],
        '标准错误含': list(messages),
        '输入保持原样': True,
    }


REPORTED = {
    '退出码': 0,
    '新报告扩展名': ['.json', '.md', '.xlsx'],
    '标准错误含': [],
    '输入保持原样': True,
    '报告内容一致': True,
}

MISFILED = f'{SECOND_PROGRAM}/Q-MH-B-RD3-D1 审批记录.csv'


def add_duplicate_row(book, disk, output):
    workbook = load_workbook(book)
    try:
        sheet = workbook['研发部']
        sheet['O9'] = '第二次登记'
        sheet['P9'] = 'Q-MH-B-RD03-C01-D01'
        workbook.save(book)
    finally:
        workbook.close()


def add_duplicate_program_folder(book, disk, output):
    (disk / f'{PROGRAM}副本').mkdir()


def move_record_to_other_program(book, disk, output):
    (disk / DIRECT_RECORD).rename(disk / MISFILED)


def copy_job_record(book, disk, output):
    duplicate = disk / JOB / 'Q-MH-B-RD3-C1-D1 检查记录 副本.csv'
    shutil.copyfile(disk / JOB_RECORD, duplicate)


def omit_job_record(book, disk, output):
    (disk / JOB_RECORD).unlink()


def omit_second_program(book, disk, output):
    shutil.rmtree(disk / SECOND_PROGRAM)


CASES = [
    Case(
        id='IT-06', title='清单重复登记记录时阻断核查', kind='错误',
        setup='在模拟清单副本「研发部」工作表 O9 填「第二次登记」，P9 填 Q-MH-B-RD03-C01-D01，'
              '与第 6 行记录编号规范化后相同。两个程序目录均完整。',
        prepare=add_duplicate_row,
        expected=blocked(1, '清单存在结构错误', '记录编号重复', '第 9 行'),
    ),
    Case(
        id='IT-07', title='一个查询条件无效时停止整批核查', kind='错误',
        setup='保留两个完整程序目录，同时查询存在的 R&D03 和不存在的 R&D99。',
        args=('--query', 'R&D03,R&D99'),
        expected=blocked(2, '查询条件未全部解析', 'R&D99'),
    ),
    Case(
        id='IT-08', title='开启范围放行后仍拦截重复程序目录', kind='错误',
        setup='保留 RD3 原目录，额外建立同编号的「Q-MH-B-RD3 产品设计程序副本」目录，'
              '开启 --allow-scope-mismatch。',
        args=('--allow-scope-mismatch',), prepare=add_duplicate_program_folder,
        expected=blocked(3, '口径校验未通过', '盘上重复', 'Q-MH-B-RD3'),
    ),
    Case(
        id='IT-09', title='记录跨程序错放产生一条缺失和一条多余', kind='错误',
        setup='把 RD3 程序直属的「Q-MH-B-RD3-D1 审批记录.csv」移到 RD13 程序直属层，全量核查。',
        prepare=move_record_to_other_program,
        expected={
            **REPORTED, '缺失编号': ['Q-MH-B-RD3-D1'], '多余路径': [MISFILED],
            '汇总': {'total': 2, 'complete': 0, 'missing': 1, 'extra': 1, 'anomaly': 0,
                   'counts': {'missingRecords': 1, 'extraFiles': 1}},
        },
    ),
    Case(
        id='IT-10', title='作业目录内的两份同编号正本被标为重复', kind='错误',
        setup='保留 RD3-C1 的检查记录，在同一作业目录复制一份，副本文件名仍含原记录编号。',
        prepare=copy_job_record,
        expected={
            **REPORTED, '重复编号': ['Q-MH-B-RD3-C1-D1'], '异常类型': ['record_duplicate'],
            '汇总': {'total': 2, 'complete': 1, 'missing': 0, 'extra': 0, 'anomaly': 1,
                   'counts': {'anomalies': 1, 'duplicateCodes': 1}},
        },
    ),
    Case(
        id='IT-11', title='单条作业记录缺失时继续生成差异报告', kind='错误',
        setup='仅移除 RD3-C1 的「Q-MH-B-RD3-C1-D1 检查记录.csv」，保留该作业正文和另一程序全部文件。',
        prepare=omit_job_record,
        expected={
            **REPORTED, '缺失编号': ['Q-MH-B-RD3-C1-D1'],
            '汇总': {'total': 2, 'complete': 1, 'missing': 1, 'extra': 0, 'anomaly': 0,
                   'counts': {'missingRecords': 1}},
        },
    ),
    Case(
        id='IT-12', title='单查 RD3 时仍识别缺失的 RD13 程序目录', kind='错误',
        setup='模拟清单保留两个程序。仅从模拟盘移除整个 RD13 目录，查询仍然完整的 R&D03。',
        args=('--query', 'R&D03'), prepare=omit_second_program,
        expected=blocked(3, '口径校验未通过', '盘上缺', 'Q-MH-B-RD13'),
    ),
]


@pytest.mark.parametrize('case', CASES, ids=lambda case: case.id)
def test_business_error_flow(case, run_flow):
    run_flow(case)


if __name__ == '__main__':
    raise SystemExit(pytest.main(['-vv', '-s', __file__, *sys.argv[1:]]))
