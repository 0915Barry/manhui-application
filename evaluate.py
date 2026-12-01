#!/usr/bin/env python3
"""统一测试入口：保留日志和原始证据，生成供人工阅读的评估报告。"""
from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import json
import math
import os
from pathlib import Path
import platform
import re
import subprocess
import sys
import tempfile
import time
from xml.etree import ElementTree
from zoneinfo import ZoneInfo

ROOT = Path(__file__).resolve().parent
TESTS = ROOT / 'simulation-test'


def run_suite(name, command, log_path, env=None, timeout=180):
    start = time.perf_counter()
    result = {'name':name,'status':'error','log':str(log_path),'total':None,'passed':None,'failed':None}
    try:
        process = subprocess.run(command,cwd=ROOT,env=env,capture_output=True,text=True,timeout=timeout)
        result.update(exitCode=process.returncode,stdout=process.stdout,
                      status='passed' if process.returncode==0 else 'failed')
        log_path.write_text(process.stdout+process.stderr,encoding='utf-8')
    except (OSError,subprocess.TimeoutExpired) as error:
        result['error'] = str(error)
        result['stdout'] = ''
        log_path.write_text(str(error)+'\n',encoding='utf-8')
    result['seconds'] = round(time.perf_counter()-start,3)
    return result


def read_evidence(result, path, validator):
    """退出码和结构化结果必须同时有效，不能把结果缺失当成零失败。"""
    try:
        data = json.loads(path.read_text(encoding='utf-8'))
        stats = validator(data)
        result.update(stats)
        result['evidence'] = str(path)
        if stats.get('failed',0):
            result['status'] = 'failed'
        return data
    except (OSError,ValueError,TypeError,KeyError) as error:
        result.update(status='error',error=f'结果缺失或格式错误：{error}')
        return None


def scenario_stats(rows):
    if not isinstance(rows,list) or not rows or any(not isinstance(row,dict) or type(row.get('passed')) is not bool for row in rows):
        raise ValueError('场景结果必须为非空列表，每项包含布尔 passed')
    passed = sum(row['passed'] for row in rows)
    return {'total':len(rows),'passed':passed,'failed':len(rows)-passed,
            'failures':[{'title':row['label'],'detail':row['errors']} for row in rows if not row['passed']]}


def staged_stats(data):
    rows, stages = data['cases'], data['stages']
    stats = scenario_stats(rows)
    if [stage['id'] for stage in stages] != [f'{number:02}' for number in range(1, 9)]:
        raise ValueError('阶段证据须包含 01 至 08')
    for stage in stages:
        selected = [row for row in rows if row['stage'] == stage['id']]
        passed = sum(row['passed'] for row in selected)
        if not selected or (stage['total'], stage['passed'], stage['failed']) != (len(selected), passed, len(selected)-passed):
            raise ValueError(f"阶段 {stage['id']} 计数与用例不符")
    if sum(stage['total'] for stage in stages) != len(rows):
        raise ValueError('存在没有对应阶段的用例')
    if data['originalsUnchanged'] is not True:
        raise ValueError('分阶段运行期间原始清单发生变化')
    stats.update(stages=stages, stageSource=data['source'], pytestVersion=data['pytestVersion'])
    return stats


def integration_stats(data, evidence_dir, junit_path):
    """核对 pytest 的逐例记录、用例断言以及实际落盘证据。"""
    rows = data['cases']
    if not isinstance(rows, list) or not rows:
        raise ValueError('没有集成测试用例结果')
    try:
        junit = ElementTree.parse(junit_path)
    except ElementTree.ParseError as error:
        raise ValueError(f'pytest 执行记录不完整：{error}') from error
    executed = {}
    for test in junit.iter('testcase'):
        match = re.search(r'\[(IT-[0-9]+)\]$', test.get('name', ''))
        if not match or match[1] in executed or test.find('skipped') is not None:
            raise ValueError(f"存在未执行或不能唯一识别的集成用例：{test.get('name')}")
        executed[match[1]] = test.find('failure') is None and test.find('error') is None
    ids = [row['id'] for row in rows]
    if len(ids) != len(executed) or set(ids) != set(executed):
        raise ValueError('集成测试汇总未完整对应 pytest 逐例执行记录')
    if {row['kind'] for row in rows} != {'正常', '边界', '错误'}:
        raise ValueError('集成测试缺少正常、边界或业务错误用例')

    failures = []
    for row in rows:
        case_dir = evidence_dir / row['id']
        evidence = json.loads((case_dir / '结果.json').read_text(encoding='utf-8'))
        if evidence != row:
            raise ValueError(f"{row['id']} 单例文件与汇总不一致")
        files = ['清单.xlsx', '标准输出.txt', '标准错误.txt', '输入清单.json', '命令参数.json']
        files.extend(f"报告/{name}" for name in row['new_files'])
        if not (case_dir / '待检查文件').is_dir() or any(not (case_dir / name).is_file() for name in files):
            raise ValueError(f"{row['id']} 缺少实测输入、命令输出或报告")
        if type(row['passed']) is not bool:
            raise ValueError(f"{row['id']} 的通过状态无效")
        if not (executed[row['id']] and row['passed'] and row['actual'] == row['expected']):
            failures.append({'title': f"{row['id']} {row['title']}",
                             'detail': {'expected': row['expected'], 'actual': row['actual']}})
    return {'total': len(rows), 'passed': len(rows) - len(failures),
            'failed': len(failures), 'failures': failures}


def boundary_stats(rows):
    if not isinstance(rows,list) or not rows or any(not isinstance(row,dict) or row.get('status') not in ('通过','失败','观察') for row in rows):
        raise ValueError('边界结果为空或状态无效')
    checked = [row for row in rows if row['status']!='观察']
    if not checked: raise ValueError('没有实际边界检查')
    return {'total':len(checked),'passed':sum(row['status']=='通过' for row in checked),
            'failed':sum(row['status']=='失败' for row in checked),
            'failures':[{'title':row['title'],'detail':{'expected':row['expected'],'actual':row['actual']}} for row in checked if row['status']=='失败'],
            'observations':[{'title':row['title'],'actual':row['actual']} for row in rows if row['status']=='观察']}


def regression_stats(data):
    if type(data['groupsRun']) is not int or data['groupsRun']<=0 or type(data['successful']) is not bool:
        raise ValueError('回归测试未实际运行')
    failures = data['failures'] + data['errors']
    if data['successful'] and (failures or data['skipped']):
        raise ValueError('回归测试状态与明细矛盾，或含有未完成检查')
    return {'total':data['groupsRun'],'passed':data['groupsRun'] if data['successful'] else None,
            'failed':0 if data['successful'] else max(1,len(failures)),'failures':failures}


def performance_stats(data):
    if data['comparedScenarios']<=0 or data['recordCount']<=0:
        raise ValueError('未实际进行一致性验证')
    if type(data['resultsEquivalent']) is not bool:
        raise ValueError('一致性结果不是布尔值')
    if set(data['medianSeconds']) != {'before','after'} or any(not math.isfinite(value) or value<=0 for value in data['medianSeconds'].values()):
        raise ValueError('性能测量数据无效')
    return {'total':1,'passed':int(data['resultsEquivalent']),'failed':int(not data['resultsEquivalent']),
            'benchmark':data,'failures':[] if data['resultsEquivalent'] else [{'title':'优化前后结果不一致'}]}


def output_directory(result):
    for line in result['stdout'].splitlines():
        if line.startswith('RESULT_DIR '):
            return Path(line[len('RESULT_DIR '):]).resolve()
    return None


def link(path, base=ROOT):
    return Path(os.path.relpath(path,base)).as_posix()


def render_report(report, base_dir=ROOT):
    labels = {'passed':'通过','failed':'失败','error':'执行异常','skipped':'未执行'}
    all_passed = report['status']=='passed'
    observations = [item for suite in report['suites'] for item in suite.get('observations',[])]
    lines = ['# 项目评估报告','',
             '自动化验证通过；仍有业务规则需要确认。' if all_passed else '本轮评估未通过，请先查看失败项或执行异常。',
             '',f"生成时间：{report['generatedAt']}",
             f"环境：Python {report['python']}、openpyxl {report['openpyxl']}、pytest {report['pytest']}。{report['platform']}",
             f"被测脚本 SHA256：`{report['scriptSha256']}`",'',
             '## 测试结果','',
             '| 检查内容 | 检查数量 | 通过 | 失败 | 状态 | 日志 |',
             '|---|---:|---:|---:|---|---|']
    for suite in report['suites']:
        cell = lambda key: '未获得' if suite.get(key) is None else str(suite[key])
        log = f"[查看]({link(suite['log'],base_dir)})" if suite.get('log') else '—'
        lines.append(f"| {suite['name']} | {cell('total')} | {cell('passed')} | {cell('failed')} | {labels[suite['status']]} | {log} |")
    lines += ['', '各套件按其用例或检查组计数。分阶段用例和其他套件可能覆盖相同的业务场景。']
    integration = next((suite for suite in report['suites'] if suite['name'] == '整套脚本集成测试'), None)
    if integration and integration.get('evidence'):
        lines += ['', '## 整套脚本集成测试', '',
                  '每条用例均通过独立进程运行核查脚本，保存清单、模拟磁盘、命令输出和实际生成的报告。',
                  f"[查看本轮集成测试的输入、预期与实际输出]({link(integration['evidence'],base_dir)})"]
    staged = next((suite for suite in report['suites'] if 'stages' in suite), None)
    if staged:
        evidence_path = Path(staged['evidence'])
        lines += ['', '## 分阶段核查', '', f"使用 pytest {staged['pytestVersion']} 逐条运行用例。", '',
                  '| 阶段 | 通过 / 总数 | 用例输入与输出 |', '|---|---:|---|']
        for stage in staged['stages']:
            evidence = evidence_path.parent / stage['id'] / '阶段结果.json'
            lines.append(f"| {stage['id']} {stage['name']} | {stage['passed']} / {stage['total']} | [结果]({link(evidence,base_dir)}) |")
        if staged['stageSource']:
            lines += ['', f"阶段 02 从 `{Path(staged['stageSource']).name}` 读取原始清单的结构，并使用独立的测试副本注入错误。"]
        lines += ['', '运行 `./run.sh stage 02` 可在终端查看每条用例的输入、预期和实际输出。']
    lines += ['', '## 失败项与执行异常','']
    problems = False
    for suite in report['suites']:
        if suite['status']=='passed': continue
        problems = True
        lines.append(f"### {suite['name']}")
        lines.append('')
        lines.append(suite.get('error') or f"状态：{labels[suite['status']]}，退出码：{suite.get('exitCode','未获得')}")
        for failure in suite.get('failures',[]):
            lines.append('- '+json.dumps(failure,ensure_ascii=False))
        lines.append('')
    if not problems: lines += ['本轮没有发现失败项或执行异常。','']
    lines += ['## 需要确认的业务规则','']
    if observations:
        for observation in observations:
            title, actual = observation['title'], observation['actual']
            if '0 编号' in title:
                description = '编号起点：目前接受 RD0、C0、D0。需确认公司制度是否要求编号从 1 开始。'
            elif '汇总计数' in title:
                description = (f"重叠查询：同时查询程序及其作业时，同一条缺失记录会计入两个对象。"
                               f"本例按对象累加为 {actual['按对象累加的缺失记录数']} 条，按编号去重为 {actual['去重后的缺失编号数']} 条。需确认汇总采用哪一种口径。")
            elif '.DS_Store' in title:
                description = '系统文件：当前不忽略 Mac 的 .DS_Store，它在程序目录中可能被列为多余附件。需确认是否统一忽略。'
            else:
                description = title+'：'+json.dumps(actual,ensure_ascii=False)
            lines.append('- '+description)
    else:
        lines.append('本轮未获得规则观察结果；若边界测试未执行或失败，不能据此判断不存在业务问题。')
    lines += ['', '## 性能与结果一致性','']
    benchmark = next((suite.get('benchmark') for suite in report['suites'] if suite.get('benchmark')),None)
    if benchmark:
        lines += [f"在相同输入下对照了 {benchmark['comparedScenarios']} 个可生成报告的场景；除先前修正的缺失目录应有数量外，比对结果一致。",
                  f"{benchmark['recordCount']} 条模拟记录、{benchmark['repeats']} 次纯内存比对的中位数：旧版 {benchmark['medianSeconds']['before']:.4f} 秒，当前版 {benchmark['medianSeconds']['after']:.4f} 秒。",
                  '性能数字不含目录扫描和报告生成，不是端到端性能承诺，也没有以速度提升倍数作为通过门槛。']
    else: lines.append('本轮没有有效的性能与一致性数据。')
    lines += ['', '## 如何理解与复测','',
              '测试使用模拟清单和模拟文件，覆盖缺失、重复、错放、查询、编号边界、错误处理及报告保护。权限错误和 1100 层目录使用模拟注入。',
              '分阶段测试验证清单读取、索引与下游阻断。真实业务目录的完整核查、网络共享盘、文件内容及版本核验、并发写报告仍待验收。',
              '', '```bash','./run.sh test','```','',
              '真实数据验收建议：复制一小批真实文件，手工确认应有项，再分别制造一处缺失、重复和错放，核对报告定位及计数。',
              '',f"[本轮完整机器可读结果]({link(report['jsonPath'],base_dir)})",'']
    return '\n'.join(lines)


def main(argv=None):
    parser = argparse.ArgumentParser(description='运行全部测试并生成 EVALUATION.md')
    parser.add_argument('--timeout',type=int,default=180,help='每套测试超时秒数，默认 180')
    args = parser.parse_args(argv)
    if args.timeout<=0: parser.error('--timeout 必须大于 0')
    try:
        import openpyxl
        import pytest
    except ImportError:
        print('缺少测试依赖，请先安装 requirements-test.txt 中的依赖。',file=sys.stderr)
        return 1
    directory = ROOT/'evaluation'
    directory.mkdir(exist_ok=True)
    stamp = dt.datetime.now(ZoneInfo('Asia/Shanghai')).strftime('%Y%m%d-%H%M%S')
    run = Path(tempfile.mkdtemp(prefix=f'run-{stamp}-',dir=directory))
    fingerprint = hashlib.sha256((ROOT/'check-records.py').read_bytes()).hexdigest()
    tracked_files = [ROOT/'check-records.py',ROOT/'evaluate.py',ROOT/'run.sh',ROOT/'requirements.txt',
                     ROOT/'requirements-test.txt',ROOT/'pytest.ini',TESTS/'模拟清单.xlsx',
                     TESTS/'run-tests.py',TESTS/'test-regressions.py',TESTS/'test-boundaries.py',
                     TESTS/'check-optimization.py',TESTS/'test-evaluation.py',TESTS/'check-records.before-fix.py']
    tracked_files.extend(sorted((ROOT/'stage-tests').glob('*.py')))
    tracked_files.extend(sorted((ROOT/'integration-tests').glob('*.py')))
    source = ROOT/'体系文件结构-2026-11-20更新.xlsx'
    if source.is_file():
        tracked_files.append(source)
    hashes = {link(path):hashlib.sha256(path.read_bytes()).hexdigest() for path in tracked_files}
    env = dict(os.environ,PYTHONDONTWRITEBYTECODE='1')
    suites = []

    def execute(name, script, *arguments):
        script = TESTS / script
        print(f'正在运行：{name}',flush=True)
        suite = run_suite(name,[sys.executable,'-B',str(script),*arguments],run/(script.name+'.log'),env,args.timeout)
        suites.append(suite)
        return suite

    scenarios = execute('功能场景','run-tests.py')
    scenario_dir = output_directory(scenarios)
    if scenario_dir:
        read_evidence(scenarios,scenario_dir/'测试结果.json',scenario_stats)
        env['CHECK_RECORDS_SCENARIO_DIR'] = str(scenario_dir)
    else: scenarios.update(status='error',error='功能测试未返回结果目录')

    regressions = execute('修复回归','test-regressions.py','--json',str(run/'regressions.json'))
    read_evidence(regressions,run/'regressions.json',regression_stats)

    if scenario_dir:
        boundary = execute('边界检查','test-boundaries.py')
        boundary_dir = output_directory(boundary)
        if boundary_dir: read_evidence(boundary,boundary_dir/'边界测试结果.json',boundary_stats)
        else: boundary.update(status='error',error='边界测试未返回结果目录')
        performance = execute('优化一致性','check-optimization.py')
        read_evidence(performance,scenario_dir/'优化验证.json',performance_stats)
    else:
        for name in ('边界检查','优化一致性'):
            suites.append({'name':name,'status':'skipped','error':'缺少本轮功能测试数据，未借用旧结果'})

    evaluation = execute('评估工具自检','test-evaluation.py','--json',str(run/'evaluator-tests.json'))
    read_evidence(evaluation,run/'evaluator-tests.json',regression_stats)
    staged = execute('分阶段测试',ROOT/'stage-tests'/'support.py','all','--color','never','--out',str(run))
    staged_dir = output_directory(staged)
    if staged_dir:
        read_evidence(staged,staged_dir/'分阶段结果.json',staged_stats)
    else:
        staged.update(status='error',error='分阶段测试未返回结果目录')
    name = '整套脚本集成测试'
    print(f'正在运行：{name}', flush=True)
    integration_dir = run / '集成测试'
    junit_path = run / 'integration-junit.xml'
    # 全量评估应运行所有集成用例，独立运行时仍可通过 pytest 参数筛选。
    integration_env = env.copy()
    integration_env.pop('PYTEST_ADDOPTS', None)
    command = [sys.executable, '-B', '-m', 'pytest', '-vv', '-s', 'integration-tests',
               '--color=no', '--integration-output', str(integration_dir), '--junitxml', str(junit_path)]
    integration = run_suite(name, command, run / 'integration.log', integration_env, args.timeout)
    suites.append(integration)
    read_evidence(integration, integration_dir / '集成测试结果.json',
                  lambda data: integration_stats(data, integration_dir, junit_path))
    for suite in suites: suite.pop('stdout',None)
    unchanged = all(path.is_file() and hashlib.sha256(path.read_bytes()).hexdigest()==hashes[link(path)] for path in tracked_files)
    report = {'generatedAt':dt.datetime.now(ZoneInfo('Asia/Shanghai')).isoformat(timespec='seconds'),
              'python':platform.python_version(),'openpyxl':openpyxl.__version__,'pytest':pytest.__version__,
              'platform':platform.platform(),
              'scriptSha256':fingerprint,'scriptUnchangedDuringTests':unchanged,
              'inputAndTestHashes':hashes,'pythonExecutable':sys.executable,
              'status':'passed' if unchanged and all(s['status']=='passed' for s in suites) else 'failed',
              'suites':suites,'jsonPath':str(run/'评估结果.json')}
    if not unchanged:
        suites.append({'name':'被测版本一致性','status':'failed','error':'测试过程中源码、测试或清单发生变化，不能把不同版本结果混为一次评估'})
    Path(report['jsonPath']).write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf-8')
    markdown = render_report(report)
    (run/'评估报告.md').write_text(render_report(report,run),encoding='utf-8')
    (ROOT/'EVALUATION.md').write_text(markdown,encoding='utf-8')
    print(f"评估{'通过' if report['status']=='passed' else '未通过'}：{ROOT/'EVALUATION.md'}",flush=True)
    return 0 if report['status']=='passed' else 1


if __name__=='__main__':
    raise SystemExit(main())
