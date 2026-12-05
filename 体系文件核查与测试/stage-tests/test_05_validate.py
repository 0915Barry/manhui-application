"""阶段 05：验证清单、范围或扫描有问题时，比对之前即被阻断。"""

from support import run_stage


PROGRAM = 'Q-MH-B-RD3'
OTHER_PROGRAM = 'Q-MH-B-RD13'
UNREGISTERED = 'Q-MH-B-RD9'
DUPLICATE = 'Q-MH-B-RD003 副本'


def cases(ctx):
    checker = ctx.checker
    checklist = checker.load_checklist(str(ctx.checklist_path))
    matched = (PROGRAM, OTHER_PROGRAM)

    def validate(case_id, folders, query, *, allow=False, faults=(), broken_scope=False):
        root = ctx.work / case_id
        root.mkdir(parents=True, exist_ok=True)
        for directory in folders:
            (root / directory).mkdir(parents=True, exist_ok=True)
        disk = checker.scan_disk(str(root))
        case_checklist = checklist
        if '清单结构错误' in faults:
            case_checklist = dict(checklist, warnings=[{
                'severity': 'error', 'type': 'invalid_job_code', 'message': '测试注入 K5 作业编号错误',
            }])
        if '扫描不完整' in faults:
            disk['readErrors'].append({'relativePath': PROGRAM, 'message': '测试注入扫描中断'})
            disk['stats']['readErrors'] = 1
        scope = checker.resolve_targets(case_checklist, query)
        if broken_scope:
            # 模拟调用方传入一个不再属于该清单的目标。
            scope['targets'][0] = dict(scope['targets'][0], canonicalCode=UNREGISTERED, code=UNREGISTERED)
        result = checker.validate_scope(case_checklist, disk, scope, {'allowProgramSetMismatch': allow})
        program_set = result['programSet']
        return {
            '可进入比对': result['ok'],
            '失败的校验': [item['name'] for item in result['checks'] if not item['ok']],
            '阻断原因数': len(result['blocking']),
            '报告放行告警': any('--allow-scope-mismatch' in item for item in result['warnings']),
            '盘上缺少编号': [item['canonicalCode'] for item in program_set['missingOnDisk']],
            '盘上多出编号': [item['canonicalCode'] for item in program_set['extraOnDisk']],
            '重复目录': {item['code']: item['folders'] for item in program_set['duplicateOnDisk']},
        }

    rows = []

    def add(case_id, kind, title, *, folders=matched, query='R&D03', allow=False, faults=(), broken_scope=False,
            ok=True, failed=(), blocking=0, warning=False, missing=(), extra=(), duplicate=None):
        inputs = f'程序目录={list(folders)!r}，查询={query!r}，允许集合不一致={allow}'
        if faults:
            inputs += f'，注入={list(faults)!r}'
        if broken_scope:
            inputs += f'，查询目标替换为清单外编号 {UNREGISTERED}'
        expected = {
            '可进入比对': ok, '失败的校验': list(failed), '阻断原因数': blocking,
            '报告放行告警': warning, '盘上缺少编号': list(missing), '盘上多出编号': list(extra),
            '重复目录': duplicate or {},
        }
        rows.append((case_id, kind, title, inputs, expected,
                     lambda: validate(case_id, folders, query, allow=allow, faults=faults, broken_scope=broken_scope)))

    add('05-matching', '正常', '匹配的清单、目录和查询允许比对')
    add('05-alias', '边界', '带前导零的目录编号可命中清单', folders=('Q-MH-B-RD003', OTHER_PROGRAM))
    add('05-allowed-mismatch', '边界', '显式放行可带着缺少、多出明细继续', folders=(PROGRAM, UNREGISTERED),
        allow=True, warning=True, missing=[OTHER_PROGRAM], extra=[UNREGISTERED])
    add('05-mismatch', '错误', '单对象查询仍校验完整程序集合', folders=(PROGRAM, UNREGISTERED),
        ok=False, failed=['程序编号集合'], blocking=1, missing=[OTHER_PROGRAM], extra=[UNREGISTERED])
    add('05-wrong-level', '错误', '无顶层程序目录时放行参数也不能继续',
        folders=(f'外层/{PROGRAM}', f'外层/{OTHER_PROGRAM}'), allow=True, ok=False,
        failed=['目录层级'], blocking=1, missing=[PROGRAM, OTHER_PROGRAM], warning=True)
    add('05-duplicate', '错误', '规范化后重复的程序目录不允许放行',
        folders=(*matched, DUPLICATE), allow=True, ok=False, failed=['程序编号集合'], blocking=1,
        duplicate={PROGRAM: [DUPLICATE, PROGRAM]})
    add('05-incomplete-scan', '错误', '扫描中断即使目录编号齐全也禁止比对', allow=True,
        faults=['扫描不完整'], ok=False, failed=['实盘读取完整性'], blocking=1)
    add('05-invalid-checklist', '错误', '清单结构错误不会被范围放行参数忽略', allow=True,
        faults=['清单结构错误'], ok=False, failed=['清单读取完整性'], blocking=1)
    add('05-empty-query', '错误', '查询零命中时没有可供比对的目标', query='R&D99', ok=False,
        failed=['查询范围'], blocking=1)
    add('05-rejected-partial-query', '错误', '部分命中但整体失败的查询不得进入正式比对', query='R&D03,R&D99',
        ok=False, failed=['查询范围'], blocking=1)
    add('05-stale-target', '错误', '目标已不在清单时必须阻断比对', broken_scope=True, ok=False,
        failed=['查询范围'], blocking=1)
    return rows


def test_validation_case(stage_case):
    stage_case()


if __name__ == '__main__':
    raise SystemExit(run_stage('05'))
