#!/usr/bin/env python3
"""阶段 06：验证差异归类，以及错误路径不会让记录被误判齐全。"""

from flow_fixtures import (
    DIRECT_RECORD, JOB, JOB_RECORD, PROGRAM, SECOND_PROGRAM, compare_disk, make_disk,
)
from support import run_stage


def summarize(data):
    return {
        '对象状态': {target['canonicalCode']: target['status'] for target in data['perTarget']},
        '缺失': [[item['canonicalCode'], item['row']] for item in data['missingRecords']],
        '多余': [[item['kind'], item['relativePath']] for item in data['extraFiles']],
        '异常': {item['kind']: item.get('paths', [item.get('relativePath')]) for item in data['anomalies']},
        '重复': [item['canonicalCode'] for item in data['duplicates']],
        '汇总数量': [data['summary']['counts'][key] for key in ('missingRecords','extraFiles','anomalies','duplicateCodes')],
    }


def result(rd3='complete', missing=None, extra=None, anomalies=None, duplicates=None, *, targets=None):
    return {
        '对象状态': targets if targets is not None else {'Q-MH-B-RD3': rd3, 'Q-MH-B-RD13': 'complete'},
        '缺失': missing or [], '多余': extra or [], '异常': anomalies or {}, '重复': duplicates or [],
        '汇总数量': [len(items) if items else 0 for items in (missing,extra,anomalies,duplicates)],
    }


def cases(ctx):
    def run(case_id, *, query='', **changes):
        return lambda: summarize(compare_disk(ctx, make_disk(ctx, case_id, **changes), query))

    attachment = f'{JOB}/未登记附件.txt'
    duplicate = f'{JOB}/Q-MH-B-RD3-C1-D1 检查记录 副本.csv'
    misplaced = f'{PROGRAM}/Q-MH-B-RD3-C1-D1 检查记录.csv'
    unregistered = f'{PROGRAM}/Q-MH-B-RD3-C9 未登记作业'
    hidden_record = f'{unregistered}/Q-MH-B-RD3-C1-D1.csv'
    other_program_record = f'{SECOND_PROGRAM}/Q-MH-B-RD3-D1 审批记录.csv'
    nested = f'{JOB}/历史版本/Q-MH-B-RD3-C1-D1 检查记录.csv'
    return [
        ('complete', '正常', '两个程序及所属作业完整',
         '模拟清单；两个程序目录均包含程序正文、作业正文、直属记录和作业记录；全量查询。',
         result(), run('complete')),
        ('job-only', '边界', '只查作业时不汇入程序直属附件',
         {'查询': 'R&D03-C01', '增加的程序直属附件': f'{PROGRAM}/说明.txt'},
         result(targets={'Q-MH-B-RD3-C1': 'complete'}),
         run('job-only', query='R&D03-C01', extra={f'{PROGRAM}/说明.txt': b'fixture'})),
        ('ignored-file', '边界', '锁文件不会增加异常或重复计数',
         {'增加锁文件': f'{JOB}/~$Q-MH-B-RD3-C1 测试作业.docx'},
         result(), run('ignored-file', extra={f'{JOB}/~$Q-MH-B-RD3-C1 测试作业.docx': b'fixture'})),
        ('missing', '错误', '作业记录缺失定位到清单第 6 行',
         {'从正常样本省去': JOB_RECORD},
         result('missing', missing=[['Q-MH-B-RD3-C1-D1', 6]]), run('missing', omit=[JOB_RECORD])),
        ('extra', '错误', '未登记附件定位到作业目录',
         {'增加': attachment},
         result('extra', extra=[['多余附件', attachment]]), run('extra', extra={attachment: b'fixture'})),
        ('duplicate', '错误', '同编号的两个正本均出现在重复路径',
         {'原文件': JOB_RECORD, '增加': duplicate},
         result('anomaly', anomalies={'record_duplicate': [duplicate, JOB_RECORD]},
                duplicates=['Q-MH-B-RD3-C1-D1']), run('duplicate', extra={duplicate: b'fixture'})),
        ('misplaced', '错误', '错放作业记录报层级异常',
         {'从': JOB_RECORD, '移到': misplaced},
         result('anomaly', anomalies={'record_misplaced': [misplaced]}),
         run('misplaced', move={JOB_RECORD: misplaced})),
        ('nested', '边界', '作业内更深一层仍须核对直属层级',
         {'从': JOB_RECORD, '移到': nested},
         result('anomaly', anomalies={'record_misplaced': [nested]}), run('nested', move={JOB_RECORD: nested})),
        ('unregistered-isolation', '错误', '未登记作业里的同编号文件不会掩盖缺失',
         {'从': JOB_RECORD, '移到': hidden_record},
         result('missing|anomaly', missing=[['Q-MH-B-RD3-C1-D1', 6]],
                anomalies={'unregistered_job_dir': [unregistered]}),
         run('unregistered-isolation', move={JOB_RECORD: hidden_record})),
        ('other-program-isolation', '错误', '其他程序目录里的文件不会满足本程序记录',
         {'从': DIRECT_RECORD, '移到': other_program_record},
         result(missing=[['Q-MH-B-RD3-D1', 5]], extra=[['多余记录', other_program_record]],
                targets={'Q-MH-B-RD3': 'missing', 'Q-MH-B-RD13': 'extra'}),
         run('other-program-isolation', move={DIRECT_RECORD: other_program_record})),
    ]


def test_comparison_case(stage_case):
    stage_case()


if __name__ == '__main__':
    raise SystemExit(run_stage('06'))
