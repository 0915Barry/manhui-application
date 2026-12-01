"""阶段 03：验证查询落到正确对象，并阻止含糊或不完整的查询。"""

from support import run_stage


PROGRAM = 'Q-MH-B-RD3'
OTHER_PROGRAM = 'Q-MH-B-RD13'
JOB = f'{PROGRAM}-C1'
OTHER_JOB = f'{OTHER_PROGRAM}-C1'


def cases(ctx):
    checklist = ctx.checker.load_checklist(str(ctx.checklist_path))

    def resolve(query, *, allow_multiple=False):
        outcome = ctx.checker.resolve_targets(checklist, query, {'allowMultiple': allow_multiple})
        return {
            '可继续': outcome['ok'],
            '原因': outcome['reason'],
            '命中编号': [target['canonicalCode'] for target in outcome['targets']],
            '歧义候选': [target['code'] for target in outcome['candidates']],
            '失败词条': [[item['term'], item['reason']] for item in outcome['unresolved']],
            '建议改查': [item['suggestion']['code'] for item in outcome['recordSuggestions'] if item['suggestion']],
        }

    rows = []

    def add(case_id, kind, title, query, *, ok=True, reason='resolved', targets=(),
            candidates=(), unresolved=(), suggestions=(), allow_multiple=False):
        expected = {
            '可继续': ok, '原因': reason, '命中编号': list(targets),
            '歧义候选': list(candidates), '失败词条': list(unresolved), '建议改查': list(suggestions),
        }
        inputs = f'模拟清单，查询={query!r}，allowMultiple={allow_multiple}'
        rows.append((case_id, kind, title, inputs, expected,
                     lambda: resolve(query, allow_multiple=allow_multiple)))

    add('03-full-code', '正常', '完整编号精确定位程序', PROGRAM, targets=[PROGRAM])
    add('03-short-job-code', '正常', '带前导零的简称定位作业', 'R&D03-C01', targets=[JOB])
    add('03-exact-name', '正常', '用程序全名定位对象', '产品设计程序', targets=[PROGRAM])
    add('03-name-keyword', '正常', '口语描述和文件类型定位程序', '帮我查一下研发部的产品设计程序文件是否齐全',
        targets=[PROGRAM])
    add('03-multiple', '正常', '不同分隔符拆分多个条件并按编号排序', 'R&D13、R&D03;R&D03-C01',
        targets=[PROGRAM, JOB, OTHER_PROGRAM])
    add('03-default', '边界', '仅空白时使用默认程序范围', '  ', reason='default_all_programs',
        targets=[PROGRAM, OTHER_PROGRAM])
    add('03-all-jobs', '边界', '显式查询全部作业', '全部作业文件', reason='all_jobs', targets=[JOB, OTHER_JOB])
    add('03-dedupe', '边界', '同一对象的两种编号写法只命中一次', [PROGRAM, 'R&D03'], targets=[PROGRAM])
    add('03-fullwidth', '边界', '全角字符和长横线仍定位同一作业', 'Ｒ＆Ｄ０３—Ｃ０１', targets=[JOB])
    add('03-allow-many', '边界', '启用多选后保留同名作业的两个候选', '测试作业', allow_multiple=True,
        targets=[JOB, OTHER_JOB])
    add('03-ambiguous-name', '错误', '同名作业要求进一步指定范围', '测试作业', ok=False, reason='ambiguous',
        candidates=[JOB, OTHER_JOB])
    add('03-ambiguous-short', '错误', '跨程序重复的作业简称要求选择上级', 'C01', ok=False, reason='ambiguous',
        candidates=[JOB, OTHER_JOB])
    add('03-mixed-miss', '错误', '含无效条件的查询不能采用部分命中结果', 'R&D03,R&D99', ok=False, reason='zero',
        targets=[PROGRAM], unresolved=[['R&D99', 'zero']])
    add('03-malformed-code', '错误', '残缺编号不会退回匹配程序', 'Q-MH-B-RD3-C', ok=False, reason='zero',
        unresolved=[['Q-MH-B-RD3-C', 'zero']])
    add('03-wrong-type', '错误', '程序编号与作业类型冲突', 'R&D03 作业文件', ok=False, reason='zero',
        unresolved=[['R&D03 作业文件', 'type_mismatch']])
    add('03-record-query', '错误', '记录编号只给出所属作业建议', 'R&D03-C01-D01', ok=False, reason='record_not_allowed',
        suggestions=[JOB])
    return rows


def test_query_case(stage_case):
    stage_case()


if __name__ == '__main__':
    raise SystemExit(run_stage('03'))
