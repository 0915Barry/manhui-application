#!/usr/bin/env python3
"""生成独立模拟目录，通过真实命令行核查结果；每次新建 run-*，不覆盖旧测试。"""
from __future__ import annotations

import hashlib
import io
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import zipfile
from collections import Counter

import openpyxl

HERE = Path(__file__).resolve().parent
SCRIPT = HERE.parent / 'check-records.py'
CHECKLIST = HERE / '模拟清单.xlsx'


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def docx_bytes():
    stream = io.BytesIO()
    with zipfile.ZipFile(stream, 'w') as z:
        z.writestr('[Content_Types].xml', '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
        z.writestr('_rels/.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
        z.writestr('word/document.xml', '<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>模拟测试正文</w:t></w:r></w:p></w:body></w:document>')
    return stream.getvalue()


def baseline():
    files = {}
    for n, name in [(3, '产品设计程序'), (13, '样品管理程序')]:
        p = f'Q-MH-B-RD{n}'
        folder = f'{p} {name}'
        job = f'{folder}/{p}-C1 测试作业'
        files[f'{folder}/{p} {name}.docx'] = docx_bytes()
        files[f'{folder}/{p}-D1 审批记录.csv'] = '编号,测试数据\n1,模拟记录\n'.encode()
        files[f'{job}/{p}-C1 测试作业.docx'] = docx_bytes()
        files[f'{job}/{p}-C1-D1 检查记录.csv'] = '编号,测试数据\n1,模拟检查\n'.encode()
    return files


def main():
    run = Path(tempfile.mkdtemp(prefix='run-', dir=HERE))
    source_hash = digest(SCRIPT)
    checklist_hash = digest(CHECKLIST)
    base = baseline()
    pf = 'Q-MH-B-RD3 产品设计程序'
    jf = f'{pf}/Q-MH-B-RD3-C1 测试作业'
    rec = f'{jf}/Q-MH-B-RD3-C1-D1 检查记录.csv'
    body = f'{pf}/Q-MH-B-RD3 产品设计程序.docx'
    cases = []

    def add(name, label, *, omit=(), move=None, extra=None, dirs=(), args=(), rc=0,
            missing=0, extras=0, anomalies=(), duplicates=0, complete=None, total=2):
        files = {p: data for p, data in base.items() if p not in omit}
        for old, new in (move or {}).items():
            files[new] = files.pop(old)
        files.update(extra or {})
        cases.append(dict(name=name, label=label, files=files, dirs=dirs, args=args, rc=rc,
                          missing=missing, extras=extras, anomalies=list(anomalies), duplicates=duplicates,
                          complete=complete, total=total))

    add('01-complete', '全部齐全', complete=2)
    add('02-missing-record', '缺少一条作业记录', omit=[rec], missing=1, complete=1)
    add('03-missing-body', '缺少一个程序正文', omit=[body], anomalies=['program_doc_missing'], complete=1)
    add('04-duplicate-record', '同编号记录重复', extra={rec.replace('.csv', ' 副本.csv'):base[rec]}, anomalies=['record_duplicate'], duplicates=1, complete=1)
    add('05-misplaced-record', '作业记录放到程序目录', move={rec:f'{pf}/Q-MH-B-RD3-C1-D1 检查记录.csv'}, anomalies=['record_misplaced'], complete=1)
    add('06-extra-file', '多出一个无编号附件', extra={f'{pf}/多余说明.txt':b'extra'}, extras=1, complete=1)
    add('07-unregistered-directory', '出现未登记作业目录', extra={f'{pf}/Q-MH-B-RD3-C9 未登记作业/Q-MH-B-RD3-C9-D1 记录.csv':b'test'}, anomalies=['unregistered_job_dir'], complete=1)
    add('08-missing-job-directory', '作业目录缺失但文件留在程序目录', move={rec:f'{pf}/Q-MH-B-RD3-C1-D1 检查记录.csv',f'{jf}/Q-MH-B-RD3-C1 测试作业.docx':f'{pf}/Q-MH-B-RD3-C1 测试作业.docx'}, anomalies=['job_folder_missing'], complete=1)
    add('09-duplicate-job-directory', '同编号作业目录重复', dirs=[f'{pf}/Q-MH-B-RD3-C1 测试作业副本'], anomalies=['job_folder_duplicate'], complete=1)
    missing_program = [p for p in base if p.startswith('Q-MH-B-RD13 ')]
    add('10-program-set-blocked', '程序目录缺失触发阻断', omit=missing_program, rc=3)
    add('11-program-set-allowed', '显式允许程序目录缺失', omit=missing_program, args=['--allow-scope-mismatch'], missing=2, anomalies=['program_folder_missing'], complete=1)
    add('12-wrong-root-level', '根目录选高了一层', move={p:f'外层目录/{p}' for p in base}, rc=3)
    add('13-single-job-query', '只检查一个作业', args=['--query','R&D03-C01'], total=1, complete=1)
    add('14-record-query-rejected', '用记录编号查询被拒绝', args=['--query','R&D03-C01-D01'], rc=2)
    add('15-ambiguous-name', '同名作业查询返回歧义', args=['--query','测试作业'], rc=2)
    add('16-multiple-name-query', '允许同名作业批量查询', args=['--query','测试作业','--multi'], complete=2)
    add('17-ignored-files', '忽略锁文件和备份等噪声', extra={f'{pf}/{n}':b'ignored' for n in ['~$临时文件.docx','Thumbs.db','desktop.ini','old.bak']}, complete=2)
    add('18-content-not-checked', '正文内容无效但文件名正确', extra={body:b'This is plain text, not a valid DOCX.'}, complete=2)
    add('19-global-scope-validation', '单对象查询仍校验整个程序集合', omit=missing_program, args=['--query','R&D03'], rc=3)
    add('20-unknown-query', '查询不存在的编号', args=['--query','R&D99'], rc=2)
    add('21-duplicate-program-blocked', '重复程序目录不能通过放行参数', dirs=['Q-MH-B-RD3 产品设计程序副本'], args=['--allow-scope-mismatch'], rc=3)
    add('22-missing-job-body', '缺少作业正文', omit=[f'{jf}/Q-MH-B-RD3-C1 测试作业.docx'], anomalies=['job_doc_missing'], complete=1)
    add('23-duplicate-body', '同编号程序正文重复', extra={body.replace('.docx',' 副本.docx'):base[body]}, anomalies=['program_doc_duplicate'], duplicates=1, complete=1)
    add('24-misplaced-body', '程序正文放进作业目录', move={body:f'{jf}/Q-MH-B-RD3 产品设计程序.docx'}, anomalies=['program_doc_misplaced'], complete=1)
    add('25-duplicate-program-default', '默认参数正常阻断重复程序目录', dirs=['Q-MH-B-RD3 产品设计程序副本'], rc=3)
    add('26-missing-program-query', '缺失程序保留应有数量', omit=missing_program, args=['--query','R&D13','--allow-scope-mismatch'], total=1, complete=0, missing=2, anomalies=['program_folder_missing'])
    add('27-missing-program-job-query', '程序目录缺失时查询作业', omit=missing_program, args=['--query','R&D13-C1','--allow-scope-mismatch'], total=1, complete=0, missing=1, anomalies=['program_folder_missing'])

    results = []
    source_ws = openpyxl.load_workbook(CHECKLIST)['研发部']
    for case in cases:
        folder = run / case['name']
        disk = folder / '待检查文件'
        disk.mkdir(parents=True)
        for rel, data in case['files'].items():
            target = disk / rel
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_bytes(data)
        for rel in case['dirs']:
            (disk / rel).mkdir(parents=True, exist_ok=True)
        before = {str(p.relative_to(disk)):digest(p) for p in disk.rglob('*') if p.is_file()}
        report = folder / '报告'
        cmd = [sys.executable,str(SCRIPT),'--xlsx',str(CHECKLIST),'--disk',str(disk),'--out',str(report),*case['args']]
        completed = subprocess.run(cmd,capture_output=True,text=True,timeout=30)
        (folder / '运行日志.txt').write_text(completed.stdout+completed.stderr,encoding='utf-8')
        errors = []
        if completed.returncode != case['rc']:
            errors.append(f"退出码 {completed.returncode}，预期 {case['rc']}")
        if 'Traceback (most recent call last)' in completed.stderr:
            errors.append('出现未处理异常')
        if case['name'] in ('21-duplicate-program-blocked', '25-duplicate-program-default'):
            for text in ['盘上重复', 'Q-MH-B-RD3 产品设计程序副本']:
                if text not in completed.stderr:
                    errors.append(f'缺少重复目录提示：{text}')
        actual = None
        if case['rc'] == 0 and completed.returncode == 0:
            json_files = list(report.glob('*.json'))
            xlsx_files = list(report.glob('*.xlsx'))
            md_files = list(report.glob('*.md'))
            if not (len(json_files)==len(xlsx_files)==len(md_files)==1):
                errors.append('没有生成唯一一套 XLSX/Markdown/JSON 报告')
            else:
                data = json.loads(json_files[0].read_text())
                actual = data['summary']
                expected_counts = {'missingRecords':case['missing'],'extraFiles':case['extras'],'anomalies':len(case['anomalies']),'duplicateCodes':case['duplicates']}
                for key, value in expected_counts.items():
                    if actual['counts'][key] != value:
                        errors.append(f"{key}={actual['counts'][key]}，预期 {value}")
                actual_kinds = Counter(a['kind'] for a in data['anomalies'])
                if actual_kinds != Counter(case['anomalies']):
                    errors.append(f"异常类型 {dict(actual_kinds)}，预期 {case['anomalies']}")
                if actual['total'] != case['total'] or actual['complete'] != case['complete']:
                    errors.append(f"总数/齐全 {actual['total']}/{actual['complete']}，预期 {case['total']}/{case['complete']}")
                for target in data['perTarget']:
                    expected = {'directRecords':1 if target['type']=='program' else 0,'jobRecords':1,'jobs':1}
                    if target['expected'] != expected:
                        errors.append(f"{target['code']} 应有数量 {target['expected']}，预期 {expected}")
                ws = openpyxl.load_workbook(xlsx_files[0])['研发部']
                for row in source_ws.iter_rows(min_row=4,max_row=8,min_col=2,max_col=17):
                    for cell in row:
                        if ws[cell.coordinate].value != cell.value:
                            errors.append(f'报告改变了清单数据 {cell.coordinate}')
                colors = {'red':'FFFFC7CE','yellow':'FFFFEB9C','blue':'FFBDD7EE'}
                for mark in data['rowMarks']:
                    for col in mark['columns']:
                        if ws[f"{col}{mark['row']}"].fill.fgColor.rgb != colors[mark['color']]:
                            errors.append(f"标色不符：{col}{mark['row']}")
                if case['extras'] and not any(c.fill.fgColor.rgb==colors['yellow'] and c.value=='多余附件' for row in ws for c in row):
                    errors.append('补充区未找到黄色多余附件')
                if '研发部体系文件齐全性核查报告' not in md_files[0].read_text():
                    errors.append('Markdown 报告标题缺失')
        elif case['rc'] != 0 and report.exists() and any(report.iterdir()):
            errors.append('被阻断的场景仍生成了报告')
        after = {str(p.relative_to(disk)):digest(p) for p in disk.rglob('*') if p.is_file()}
        if before != after:
            errors.append('脚本修改了待检查文件')
        result = {'case':case['name'],'label':case['label'],'passed':not errors,'expectedExitCode':case['rc'],'actualExitCode':completed.returncode,'errors':errors,'summary':actual}
        results.append(result)
        print(('PASS' if not errors else 'FAIL'),case['name'],case['label'],('; '.join(errors)),flush=True)
    if digest(SCRIPT)!=source_hash: raise AssertionError('被测脚本被修改')
    if digest(CHECKLIST)!=checklist_hash: raise AssertionError('原始模拟清单被修改')
    (run / '测试结果.json').write_text(json.dumps(results,ensure_ascii=False,indent=2),encoding='utf-8')
    lines = ['研发部核查脚本模拟测试',f'通过 {sum(r["passed"] for r in results)} / {len(results)}',f'被测脚本 SHA256: {source_hash}', '每个场景：待检查文件/ 是模拟输入，报告/ 是实际产物，运行日志.txt 是终端输出。','模拟清单：2 个程序、2 个作业、4 条记录。记录使用 CSV，正文使用最小 DOCX。','18 场景故意把 DOCX 内容改成普通文本，以验证脚本只识别文件名、不读取正文。','测试只覆盖这些构造场景，不等于所有真实底表和复杂目录均已验证。','']
    lines += [f'{"通过" if r["passed"] else "失败"}  {r["case"]}  {r["label"]}'+('  '+str(r['errors']) if r['errors'] else '') for r in results]
    (run / '测试结果.txt').write_text('\n'.join(lines)+'\n',encoding='utf-8')
    (HERE / '最新测试目录.txt').write_text(str(run)+'\n',encoding='utf-8')
    print('RESULT_DIR',run,flush=True)
    return 0 if all(r['passed'] for r in results) else 1


if __name__ == '__main__':
    raise SystemExit(main())
