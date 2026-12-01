#!/usr/bin/env python3
"""边界测试：只新增测试资料，不修改被测脚本。结果区分失败和业务现状观察。"""
from __future__ import annotations

import hashlib
import importlib.util
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
from unittest.mock import patch
import xml.etree.ElementTree as ET
import zipfile

HERE = Path(__file__).resolve().parent
SCRIPT = HERE.parent / 'check-records.py'
CHECKLIST = HERE / '模拟清单.xlsx'
spec = importlib.util.spec_from_file_location('boundary_checker', SCRIPT)
checker = importlib.util.module_from_spec(spec)
spec.loader.exec_module(checker)
original_hash = hashlib.sha256(SCRIPT.read_bytes()).hexdigest()
original_checklist_hash = hashlib.sha256(CHECKLIST.read_bytes()).hexdigest()
checklist = checker.load_checklist(str(CHECKLIST))
baseline_run = Path(os.environ.get('CHECK_RECORDS_SCENARIO_DIR') or (HERE / '最新测试目录.txt').read_text().strip())
baseline_disk = baseline_run / '01-complete' / '待检查文件'
out = Path(tempfile.mkdtemp(prefix='boundary-', dir=HERE))
results = []


def check(group, title, function, expected):
    try:
        actual = function()
        passed = actual == expected
    except Exception as error:
        actual = {'exception':type(error).__name__, 'message':str(error)}
        passed = False
    results.append(dict(group=group,title=title,status='通过' if passed else '失败',expected=expected,actual=actual))


def observe(title, function):
    try:
        actual = function()
    except Exception as error:
        actual = {'exception':type(error).__name__, 'message':str(error)}
    results.append(dict(group='业务规则观察',title=title,status='观察',expected=None,actual=actual))


def code(value):
    parsed = checker.extract_code_info(value)
    return parsed['canonical'] if parsed else None


for value in (1, 9, 10, 99, 100, 999):
    for suffix in ('', '-C1', '-C1-D1'):
        canonical = f'Q-MH-B-RD{value}{suffix}'
        check('编号边界',f'合法编号 {canonical}',lambda c=canonical:code(c+' 文件.csv'),canonical)

# 不预设四位编号是否合法，但两个编号解析入口不能把同一输入识别成不同编号。
for canonical in ('Q-MH-B-RD1000','Q-MH-B-RD3-C1000','Q-MH-B-RD3-C1-D1000'):
    check('编号边界',f'四位编号解析一致性 {canonical}',
          lambda c=canonical:code(c),checker.parse_canonical_code(canonical)['canonical'])
for value, expected in [
    ('q-mh-b-r&d003-c01-d001','Q-MH-B-RD3-C1-D1'),
    ('Ｑ－ＭＨ－Ｂ－ＲＤ００３－Ｃ０１－Ｄ００１','Q-MH-B-RD3-C1-D1'),
    ('Q-MH-B-RD3—C1—D1','Q-MH-B-RD3-C1-D1'),
    ('Q—MH—B—RD3','Q-MH-B-RD3'),
]:
    check('编号边界',f'归一化 {value}',lambda v=value:checker.normalize_code(v),expected)
    check('编号边界',f'文件名提取 {value}',lambda v=value:code(v+' 文件.csv'),expected)
for value in ('Q-MH-B-RD3-C','Q-MH-B-RD3-C1-D','Q-MH-B-RD3-C1X'):
    check('编号边界',f'残缺编号不能悄悄选择上级 {value}',lambda v=value:checker.resolve_targets(checklist,v)['ok'],False)
for value in (None, '', '无编号文件.csv'):
    check('编号边界',f'空或无编号输入 {value!r}',lambda v=value:code(v),None)
check('编号边界','Unicode 十进制数字保持原兼容性',lambda:code('Q-MH-B-RD٣-C١-D١.csv'),'Q-MH-B-RD3-C1-D1')
for suffix in ('-C','-D','-C1-D','-C1X','-C1-C2','-D1-C1'):
    check('编号边界',f'残缺或乱序编号文件名 {suffix}',lambda s=suffix:code('Q-MH-B-RD3'+s+'.csv'),None)
for prefix in ('Q-MH-B-RD','R&D','C','R&D3-C1-D'):
    check('编号边界',f'5000 位数字查询安全拒绝 {prefix}',lambda p=prefix:checker.resolve_targets(checklist,p+'9'*5000)['ok'],False)
check('编号边界','5000 位数字文件名不截断、不抛异常',lambda:code('Q-MH-B-RD'+'9'*5000+'.csv'),None)
for length in (127,128,129):
    for prefix in ('Q-MH-B-RD','Q-MH-B-RD3-C','Q-MH-B-RD3-C1-D'):
        canonical = prefix+'9'*length
        check('编号边界',f'技术输入长度边界 {prefix} / {length} 位',lambda c=canonical:code(c),canonical if length<=128 else None)
observe('0 编号当前是否接受，需由业务确认编号是否从 1 开始',lambda:checker.parse_canonical_code('Q-MH-B-RD0-C0-D0'))

for query, ok, count in [
    ('',True,2),('   ',True,2),('全部程序文件',True,2),('全部作业文件',True,2),
    ('R&D03,R&D03',True,1),('R&D03，R&D13',True,2),('R&D03\nR&D13',True,2),
    ('R&D03,R&D99',False,1),(';;;',False,0),('R&D03 作业文件',False,0),
    ('R&D03-C01-D01',False,0),('C1',False,0),
]:
    check('查询边界',f'查询 {query!r}',lambda q=query:(lambda s:[s['ok'],len(s['targets'])])(checker.resolve_targets(checklist,q)),[ok,count])

with tempfile.TemporaryDirectory(dir=out) as work:
    root = Path(work)
    (root/'empty').mkdir()
    (root/'file.txt').write_text('not a directory')
    for label, path in [('不存在的根目录',root/'missing'),('普通文件作为根目录',root/'file.txt'),('空根目录',root/'empty')]:
        check('目录边界',label,lambda p=path:checker.validate_scope(checklist,checker.scan_disk(str(p)),checker.resolve_targets(checklist,''))['ok'],False)
    nested = root/'nested'
    deep = nested/'Q-MH-B-RD3 程序'
    for _ in range(12):
        deep = deep/'子'
    deep.mkdir(parents=True)
    check('目录边界','12 层子目录可完整扫描',lambda:len(checker.scan_disk(str(nested))['allDirs']),12)
    (deep/'循环链接').symlink_to(nested/'Q-MH-B-RD3 程序',target_is_directory=True)
    (deep/'断链').symlink_to(root/'不存在')
    check('目录边界','子目录循环链接和断链均跳过',lambda:len(checker.scan_disk(str(nested))['skippedSymlinks']),2)
    with patch.object(checker.os,'listdir',side_effect=PermissionError('模拟权限拒绝')):
        check('目录边界','根目录权限拒绝返回不可读状态',lambda:checker.scan_disk(str(nested))['rootReadable'],False)
    scandir = checker.os.scandir
    def denied_child(path):
        if Path(path).name=='Q-MH-B-RD3 程序':
            raise PermissionError('模拟子目录权限拒绝')
        return scandir(path)
    with patch.object(checker.os,'scandir',side_effect=denied_child):
        check('目录边界','子目录读取失败被记录',lambda:checker.scan_disk(str(nested))['stats']['readErrors'],1)
    class DeniedEntry:
        name = '不可访问目录'
        def is_dir(self,*args,**kwargs):
            raise PermissionError('模拟读取目录项属性时权限拒绝')
    with patch.object(checker.os,'scandir',return_value=[DeniedEntry()]):
        check('目录边界','目录项属性读取失败也应记录为读取错误',lambda:bool(checker.scan_disk(str(nested))['readErrors']),True)

for name, expected in [('正文.PDF',True),('正文.doc',True),('正文.docx',True),('正文.docx.exe',False),('正文.xlsx',False),('正文.pdf.bak',False)]:
    check('文件边界',f'正文扩展名 {name}',lambda n=name:checker.is_body_file(n),expected)
for name, ignored in [('~$正文.docx',True),('THUMBS.DB',True),('old.BAK',True),('old.bak.docx',True),('backup.docx',False)]:
    check('文件边界',f'忽略规则 {name}',lambda n=name:checker.ignored_reason(n) is not None,ignored)
check('报告边界','表格竖线与换行转义',lambda:checker.md_cell('A|B\r\nC'),'A\\|B<br>C')

# 仅复制并修改测试 XLSX 的 XML 片段；不改原清单，也不新增业务数据。
NS = {'s':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
def workbook_variant(path, edits=None, rename_sheet=False):
    with zipfile.ZipFile(CHECKLIST) as source, zipfile.ZipFile(path,'w') as target:
        for entry in source.infolist():
            data = source.read(entry.filename)
            if edits and entry.filename=='xl/worksheets/sheet1.xml':
                xml = ET.fromstring(data)
                for address,value in edits.items():
                    cell = xml.find(f'.//s:c[@r="{address}"]',NS)
                    for child in list(cell):
                        cell.remove(child)
                    cell.set('t','inlineStr')
                    inline = ET.SubElement(cell,'{'+NS['s']+'}is')
                    ET.SubElement(inline,'{'+NS['s']+'}t').text = value
                data = ET.tostring(xml,encoding='utf-8',xml_declaration=True)
            if rename_sheet and entry.filename=='xl/workbook.xml':
                xml = ET.fromstring(data)
                xml.find('s:sheets/s:sheet',NS).set('name','其他部门')
                data = ET.tostring(xml,encoding='utf-8',xml_declaration=True)
            target.writestr(entry,data)

with tempfile.TemporaryDirectory(dir=out) as work:
    root = Path(work)
    for label, edits, expected in [
        ('程序编号重复',{'F7':'Q-MH-B-RD3'},'duplicate_program_code'),
        ('记录编号重复',{'P8':'Q-MH-B-RD3-C1-D1'},'duplicate_record_code'),
        ('作业缺少上级',{'K5':'Q-MH-B-RD99-C1'},'orphan_job'),
        ('记录缺少上级作业',{'P6':'Q-MH-B-RD3-C99-D1'},'orphan_record_job'),
        ('非法程序编号',{'F5':'invalid'},'invalid_program_code'),
    ]:
        fixture = root/(label+'.xlsx')
        workbook_variant(fixture,edits)
        check('清单边界',label,lambda f=fixture,t=expected:any(w['type']==t and w['severity']=='error' for w in checker.load_checklist(str(f))['warnings']),True)

    renamed = root/'wrong-sheet.xlsx'
    workbook_variant(renamed,rename_sheet=True)
    corrupted = root/'corrupted.xlsx'
    corrupted.write_text('invalid zip')
    empty = root/'empty'
    empty.mkdir()
    not_dir = root/'not-dir.txt'
    not_dir.write_text('not directory')
    output_file = root/'output-is-file'
    output_file.write_text('preserve')
    for label, old, new, query, edits in [
        ('四位程序编号端到端','RD3','RD1000','R&D1000',{'F5':'Q-MH-B-RD1000','K5':'Q-MH-B-RD1000-C1','P5':'Q-MH-B-RD1000-D1','P6':'Q-MH-B-RD1000-C1-D1'}),
        ('四位作业编号端到端','RD3-C1','RD3-C1000','R&D03-C1000',{'K5':'Q-MH-B-RD3-C1000','P6':'Q-MH-B-RD3-C1000-D1'}),
        ('四位记录编号端到端','RD3-C1-D1','RD3-C1-D1000','R&D03',{'P6':'Q-MH-B-RD3-C1-D1000'}),
    ]:
        fixture_root = root/label
        fixture_root.mkdir()
        fixture = fixture_root/'清单.xlsx'
        workbook_variant(fixture,edits)
        disk_root = fixture_root/'files'
        for file in baseline_disk.rglob('*'):
            if file.is_file():
                destination = disk_root/str(file.relative_to(baseline_disk)).replace(old,new)
                destination.parent.mkdir(parents=True,exist_ok=True)
                destination.write_bytes(file.read_bytes())
        def end_to_end(f=fixture,d=disk_root,q=query,r=fixture_root):
            process = subprocess.run([sys.executable,'-B',str(SCRIPT),'--xlsx',str(f),'--disk',str(d),'--query',q,'--out',str(r/'reports')],capture_output=True,text=True,timeout=30)
            if process.returncode: return {'returncode':process.returncode,'error':process.stderr}
            data = json.loads(next((r/'reports').glob('*.json')).read_text())
            return [data['summary']['total'],data['summary']['complete']]
        check('端到端编号边界',label,end_to_end,[1,1])
    for label, args, rc in [
        ('帮助不依赖输入文件',['--help'],0),('缺少实盘参数',[],1),('未知命令行参数',['--not-a-real-option'],2),
        ('清单不存在',['--xlsx',str(root/'missing.xlsx'),'--disk',str(baseline_disk)],1),
        ('损坏清单',['--xlsx',str(corrupted),'--disk',str(baseline_disk)],1),
        ('缺少研发部工作表',['--xlsx',str(renamed),'--disk',str(baseline_disk)],1),
        ('根目录不存在',['--xlsx',str(CHECKLIST),'--disk',str(root/'missing')],3),
        ('根路径是普通文件',['--xlsx',str(CHECKLIST),'--disk',str(not_dir)],3),
        ('空目录',['--xlsx',str(CHECKLIST),'--disk',str(empty)],3),
        ('输出目录是普通文件',['--xlsx',str(CHECKLIST),'--disk',str(baseline_disk),'--out',str(output_file)],1),
        ('输出指向原清单',['--xlsx',str(CHECKLIST),'--disk',str(baseline_disk),'--out',str(CHECKLIST)],1),
    ]:
        def run_cli(arguments=args):
            process = subprocess.run([sys.executable,'-B',str(SCRIPT),*arguments],cwd=root,capture_output=True,text=True,timeout=30)
            return [process.returncode,'Traceback (most recent call last)' in process.stderr]
        check('命令行边界',label,run_cli,[rc,False])

    comparison = {'meta':{'sourceXlsx':str(CHECKLIST)}}
    for suffix in ('', '-1', '-2'):
        (root/f'report{suffix}.json').write_text('keep')
    check('报告边界','连续三组 JSON 重名后选用 -3',lambda:Path(checker._resolve_output_paths(comparison,{'out':str(root/'report.xlsx')})['xlsxPath']).name,'report-3.xlsx')
    (root/'dangling.md').symlink_to(root/'absent-target')
    check('报告边界','同名断链也不能覆盖',lambda:Path(checker._resolve_output_paths(comparison,{'out':str(root/'dangling.xlsx')})['xlsxPath']).name,'dangling-1.xlsx')

def overlapped_query():
    disk = checker.scan_disk(str(baseline_run/'02-missing-record'/'待检查文件'))
    scope = checker.resolve_targets(checklist,'R&D03,R&D03-C01')
    comparison = checker.compare(checklist,disk,scope)
    return {'按对象累加的缺失记录数':comparison['summary']['counts']['missingRecords'],
            '去重后的缺失编号数':len({r['canonicalCode'] for r in comparison['missingRecords']})}
observe('同时查程序和所属作业时的汇总计数',overlapped_query)
observe('Mac .DS_Store 当前是否忽略',lambda:checker.ignored_reason('.DS_Store'))

if hashlib.sha256(SCRIPT.read_bytes()).hexdigest()!=original_hash:
    raise AssertionError('测试修改了被测脚本')
if hashlib.sha256(CHECKLIST.read_bytes()).hexdigest()!=original_checklist_hash:
    raise AssertionError('测试修改了原清单')
counts = {status:sum(r['status']==status for r in results) for status in ('通过','失败','观察')}
lines = ['核查脚本边界测试结果',f"通过 {counts['通过']}；失败 {counts['失败']}；业务规则观察 {counts['观察']}",
         f'被测脚本 SHA256：{original_hash}',
         '失败表示预期的边界处理未成立；观察项不直接判为缺陷，需要确认业务约定。',
         '权限错误使用模拟注入；其余目录、链接及命令行场景在本机实际运行。',
         '未测试网络共享盘、真实业务文件、大于文件系统限制的路径和并发写报告。','']
for result in results:
    lines.append(f"[{result['status']}] {result['group']}：{result['title']}")
    if result['status']!='通过':
        lines.append('  预期：'+json.dumps(result['expected'],ensure_ascii=False))
        lines.append('  实际：'+json.dumps(result['actual'],ensure_ascii=False))
(out/'边界测试结果.txt').write_text('\n'.join(lines)+'\n',encoding='utf-8')
(out/'边界测试结果.json').write_text(json.dumps(results,ensure_ascii=False,indent=2),encoding='utf-8')
(HERE/'最新边界测试目录.txt').write_text(str(out)+'\n',encoding='utf-8')
print('\n'.join(lines))
print('RESULT_DIR',out)
raise SystemExit(1 if counts['失败'] else 0)
