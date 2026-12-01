"""为比对、报告和命令行测试生成独立的模拟目录。"""

import importlib.util


PROGRAM = 'Q-MH-B-RD3 产品设计程序'
JOB = f'{PROGRAM}/Q-MH-B-RD3-C1 测试作业'
DIRECT_RECORD = f'{PROGRAM}/Q-MH-B-RD3-D1 审批记录.csv'
JOB_RECORD = f'{JOB}/Q-MH-B-RD3-C1-D1 检查记录.csv'
PROGRAM_BODY = f'{PROGRAM}/Q-MH-B-RD3 产品设计程序.docx'
SECOND_PROGRAM = 'Q-MH-B-RD13 样品管理程序'


def make_disk(ctx, case_id, *, omit=(), move=None, extra=None):
    """从现有端到端测试复用正常样本，按用例写入独立的目录。"""
    spec = importlib.util.spec_from_file_location('legacy_scenarios', ctx.root / 'simulation-test' / 'run-tests.py')
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    files = module.baseline()
    for path in omit:
        del files[path]
    for source, destination in (move or {}).items():
        files[destination] = files.pop(source)
    files.update(extra or {})
    disk = ctx.work / case_id / '待检查文件'
    disk.mkdir(parents=True)
    for name, content in files.items():
        path = disk / name
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(content)
    return disk


def compare_disk(ctx, disk, query='', *, checklist_path=None):
    checker = ctx.checker
    checklist = checker.load_checklist(str(checklist_path or ctx.checklist_path))
    scope = checker.resolve_targets(checklist, query)
    scanned = checker.scan_disk(str(disk), scope)
    validation = checker.validate_scope(checklist, scanned, scope)
    if not scope['ok'] or not validation['ok']:
        raise ValueError(f'比对测试夹具未通过前置检查：{scope["reason"]}，{validation["blocking"]}')
    return checker.compare(checklist, scanned, scope, {'validation': validation})
