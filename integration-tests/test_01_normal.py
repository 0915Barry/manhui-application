"""正常业务输入从完整命令行入口运行到三种格式的核查报告。"""

import sys

import pytest

from integration_support import Case, PROGRAM


pytestmark = pytest.mark.normal


SUCCESS = {
    '退出码': 0,
    '新报告扩展名': ['.json', '.md', '.xlsx'],
    '标准错误含': [],
    '输入保持原样': True,
    '报告内容一致': True,
}


def add_program_attachment(book, disk, output):
    (disk / PROGRAM / '程序说明.txt').write_text('程序级附件\n', encoding='utf-8')


CASES = [
    Case(
        id='IT-01', title='两个完整程序的全量核查', kind='正常',
        setup='保留模拟清单和 RD3、RD13 的全部 8 份文件，不指定查询条件。',
        expected={
            **SUCCESS,
            '对象编号': ['Q-MH-B-RD3', 'Q-MH-B-RD13'],
            '汇总': {'total': 2, 'complete': 2, 'missing': 0, 'extra': 0, 'anomaly': 0},
        },
    ),
    Case(
        id='IT-02', title='定向查询作业时排除程序级附件', kind='正常',
        setup='在 RD3 程序目录直属层加入「程序说明.txt」，查询 R&D03-C01。',
        args=('--query', 'R&D03-C01'), prepare=add_program_attachment,
        expected={
            **SUCCESS, '对象编号': ['Q-MH-B-RD3-C1'],
            '汇总': {'total': 1, 'complete': 1, 'counts': {'extraFiles': 0}},
            '多余路径': [],
        },
    ),
]


@pytest.mark.parametrize('case', CASES, ids=lambda case: case.id)
def test_normal_flow(case, run_flow):
    run_flow(case)


if __name__ == '__main__':
    raise SystemExit(pytest.main(['-vv', '-s', __file__, *sys.argv[1:]]))
