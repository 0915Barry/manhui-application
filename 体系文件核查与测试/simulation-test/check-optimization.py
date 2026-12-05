"""同输入对比修改前后的结果，并测量内存中 1800 条记录的比对耗时。"""
import copy
import importlib.util
import json
import os
from pathlib import Path
import statistics
import time

HERE = Path(__file__).resolve().parent


def load(name, path):
    spec = importlib.util.spec_from_file_location(name, path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


old = load('old_checker', HERE / 'check-records.before-fix.py')
new = load('new_checker', HERE.parent / 'check-records.py')
run = Path(os.environ.get('CHECK_RECORDS_SCENARIO_DIR') or (HERE / '最新测试目录.txt').read_text().strip())
checklist = new.load_checklist(str(HERE / '模拟清单.xlsx'))
results = json.loads((run / '测试结果.json').read_text())
compared = 0
for result in results:
    if result['actualExitCode'] != 0:
        continue
    report = json.loads(next((run / result['case'] / '报告').glob('*.json')).read_text())
    scope = new.resolve_targets(checklist, report['meta']['query'], {'allowMultiple':True})
    disk = new.scan_disk(str(run / result['case'] / '待检查文件'))
    previous = old.compare(checklist, disk, scope)
    current = new.compare(checklist, disk, scope)
    # 目录缺失时的 expected 数量是本次有意修复的差异；其他结果须完全相同。
    for before, after in zip(previous['perTarget'], current['perTarget']):
        if not after['hasProgramFolder']:
            before['expected'] = after['expected']
    previous['meta'].pop('generatedAt')
    current['meta'].pop('generatedAt')
    if previous != current: raise AssertionError(result['case'])
    compared += 1

disk = new.scan_disk(str(run / '01-complete' / '待检查文件'))
scope = new.resolve_targets(checklist, 'R&D03')
checklist = copy.deepcopy(checklist)
program = 'Q-MH-B-RD3'
folder = disk['programFoldersByCode'][program][0]
direct = next(r for r in checklist['records'] if r['programCode']==program and r['ownerType']=='program')
job_record = next(r for r in checklist['records'] if r['programCode']==program and r['ownerType']=='job')
records = []
files = [f for f in folder['files'] if f['codeInfo']['kind'] != 'record']
for template in (direct, job_record):
    parent = folder['relPath'] if template['ownerType']=='program' else folder['directDirs'][0]['relativePath']
    for number in range(1, 901):
        code = template['ownerCode'] + f'-D{number}'
        record = dict(template,code=code,rawCode=code,row=len(records)+10)
        records.append(record)
        name = code + ' 模拟记录.csv'
        files.append({'name':name,'relativePath':parent+'/'+name,'parentRelativePath':parent,'codeInfo':new.parse_canonical_code(code)})
checklist['records'] = records + [r for r in checklist['records'] if r['programCode']!=program]
checklist['recordByCode'] = {r['code']:r for r in checklist['records']}
checklist['counts']['records'] = len(checklist['records'])
folder['files'] = files
timings = {}
outputs = []
for label, module in [('before',old),('after',new)]:
    elapsed = []
    for _ in range(3):
        start = time.perf_counter()
        result = module.compare(checklist,disk,scope)
        elapsed.append(time.perf_counter()-start)
    result['meta'].pop('generatedAt')
    outputs.append(result)
    timings[label] = statistics.median(elapsed)
if outputs[0] != outputs[1]: raise AssertionError('1800 条记录的比对结果发生变化')
if outputs[1]['summary']['complete']!=1: raise AssertionError('模拟齐全数据没有被判为齐全')
text = (f'{compared} 个成功生成报告的场景：除已修复的缺失目录应有数量外，修改前后比对结果一致。\n'
        f'1800 条记录，纯内存 compare，3 次中位数：修改前 {timings["before"]:.4f} 秒，修改后 {timings["after"]:.4f} 秒。\n'
        f'比对阶段加速约 {timings["before"]/timings["after"]:.1f} 倍；不包含读盘和生成 Excel 的耗时。\n')
(run / '优化验证.txt').write_text(text,encoding='utf-8')
(run / '优化验证.json').write_text(json.dumps({
    'comparedScenarios':compared,'recordCount':1800,'repeats':3,
    'medianSeconds':timings,'speedup':timings['before']/timings['after'],
    'resultsEquivalent':True,'scope':'纯内存 compare，不含目录扫描及报告生成',
},ensure_ascii=False,indent=2),encoding='utf-8')
print(text)
