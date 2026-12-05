"""核对实际命令生成的新工作表、三类分组及原清单保护。"""
import hashlib
import importlib.util
import json
from pathlib import Path
import subprocess
import sys

import openpyxl
import pytest


SCRIPT = Path(__file__).resolve().parents[1] / 'scripts' / 'check-records.py'
spec = importlib.util.spec_from_file_location('skill_checker', SCRIPT)
checker = importlib.util.module_from_spec(spec)
spec.loader.exec_module(checker)
PROGRAM = 'Q-MH-B-RD3 产品设计程序'
JOB = PROGRAM + '/Q-MH-B-RD3-C1 测试作业'
SECOND = 'Q-MH-B-RD13 样品管理程序'
SECOND_JOB = SECOND + '/Q-MH-B-RD13-C1 测试作业'


@pytest.fixture
def dataset(tmp_path):
    book = tmp_path / '清单.xlsx'
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '研发部'
    for address, value in {'E4': '程序名称', 'F4': '程序编号', 'J4': '作业名称', 'K4': '作业编号',
                           'O4': '记录名称', 'P4': '记录编号'}.items():
        ws[address] = value
    disk = tmp_path / '实盘'
    for row, number, name in ((5, 3, '产品设计程序'), (7, 13, '样品管理程序')):
        code = f'Q-MH-B-RD{number}'
        values = {'E': name, 'F': code, 'J': '测试作业', 'K': code + '-C1',
                  'O': '审批记录', 'P': code + '-D1'}
        for column, value in values.items():
            ws[f'{column}{row}'] = value
        ws[f'O{row+1}'] = '检查记录'
        ws[f'P{row+1}'] = code + '-C1-D1'
        program = disk / (code + ' ' + name)
        job = program / (code + '-C1 测试作业')
        job.mkdir(parents=True)
        for directory, filename in ((program, code + ' ' + name + '.docx'),
                                    (program, code + '-D1 审批记录.csv'),
                                    (job, code + '-C1 测试作业.docx'),
                                    (job, code + '-C1-D1 检查记录.csv')):
            (directory / filename).write_text('模拟文件', encoding='utf-8')
    wb.save(book)
    wb.close()
    return book, disk, tmp_path / '报告' / '核查.xlsx'


def execute(dataset, *args):
    book, disk, output = dataset
    original = hashlib.sha256(book.read_bytes()).hexdigest()
    proc = subprocess.run([sys.executable, '-B', str(SCRIPT), '--xlsx', str(book), '--disk', str(disk),
                           '--out', str(output), *args], capture_output=True, text=True, timeout=30)
    print('输入', args or '全量查询')
    print('输出', proc.stdout, proc.stderr)
    assert proc.returncode == 0, proc.stderr
    assert hashlib.sha256(book.read_bytes()).hexdigest() == original
    assert not list(output.parent.glob('*.md'))
    result = json.loads(output.with_suffix('.json').read_text())
    for category in checker.REPORT_CATEGORIES:
        count = sum(row['category'] == category for row in result['reportDetails'])
        assert f'{category}：{count} 条' in proc.stdout
    return result, openpyxl.load_workbook(output)


def test_all_nine_groups_and_actual_workbook(dataset):
    book, disk, output = dataset
    (disk / PROGRAM / 'Q-MH-B-RD3 产品设计程序.docx').unlink()
    (disk / JOB / 'Q-MH-B-RD3-C1 测试作业.docx').unlink()
    (disk / PROGRAM / 'Q-MH-B-RD3-D1 审批记录.csv').unlink()
    for filename in ('Q-MH-B-RD99 临时程序.docx', 'Q-MH-B-RD3-C9 临时作业.docx',
                     'Q-MH-B-RD3-D9 额外记录.csv'):
        (disk / PROGRAM / filename).write_text('多余文件')
    for directory, filename in ((SECOND, 'Q-MH-B-RD13 样品管理程序副本.pdf'),
                                (SECOND_JOB, 'Q-MH-B-RD13-C1 测试作业副本.pdf'),
                                (SECOND_JOB, 'Q-MH-B-RD13-C1-D1 检查记录副本.csv')):
        (disk / directory / filename).write_text('重复正本')
    result, wb = execute(dataset)
    try:
        assert wb.sheetnames == ['研发部', '核查问题明细']
        details = result['reportDetails']
        assert len(details) == 9
        assert {(r['category'], r['fileType']) for r in details} == {
            (category, kind) for category in checker.REPORT_CATEGORIES for kind in checker.FILE_TYPES.values()}
        sheet = wb['核查问题明细']
        assert sheet['D15'].value == '产品设计程序'
        assert sheet['E15'].value == 'Q-MH-B-RD3'
        for row in range(9, 12):
            assert [sheet.cell(row, column).value for column in range(3, 7)] == [1, 1, 1, 3]
        for row in range(15, 24):
            category = sheet.cell(row, 2).value
            assert sheet.cell(row, 2).fill.fgColor.rgb == {
                '缺失文件': 'FFFFC7CE', '多余文件': 'FFFFEB9C', '异常文件': 'FFD9B3FF'}[category]
        assert wb['研发部']['E5'].fill.fgColor.rgb == 'FFFFC7CE'
        assert wb['研发部']['J5'].fill.fgColor.rgb == 'FFFFC7CE'
        assert wb['研发部']['P7'].value == 'Q-MH-B-RD13-D1'
        assert sheet.freeze_panes == 'F15'
        assert sheet.auto_filter.ref == 'B14:H23'
    finally:
        wb.close()


def test_no_issues_has_zero_counts_and_no_invented_rows(dataset):
    result, wb = execute(dataset)
    try:
        sheet = wb['核查问题明细']
        assert result['reportDetails'] == []
        assert sheet.max_row == 14
        assert all(sheet.cell(r, c).value == 0 for r in range(9, 12) for c in range(3, 7))
    finally:
        wb.close()


def test_unregistered_directory_lists_its_files_and_unknown_attachment(dataset):
    book, disk, output = dataset
    unregistered = disk / PROGRAM / 'Q-MH-B-RD3-C9 未登记作业'
    unregistered.mkdir()
    for filename in ('Q-MH-B-RD3-C9 作业.docx', 'Q-MH-B-RD3-C9-D1 记录.csv', '说明.txt'):
        (unregistered / filename).write_text('模拟')
    (disk / PROGRAM / '=2+2.txt').write_text('附件')
    result, wb = execute(dataset)
    try:
        rows = result['reportDetails']
        assert len(rows) == 5
        assert sum(r['category'] == '异常文件' for r in rows) == 4
        record = next(r for r in rows if r['name'] == 'Q-MH-B-RD3-C9-D1 记录.csv')
        assert record['fileType'] == '记录文件' and record['code'] == 'Q-MH-B-RD3-C9-D1'
        attachment = next(r for r in rows if r['name'] == '说明.txt')
        assert attachment['fileType'] == '作业文件' and attachment['code'] == '未识别编号'
        sheet = wb['核查问题明细']
        literal = next(cell for row in sheet for cell in row if cell.value == '=2+2.txt')
        assert literal.data_type == 's'
    finally:
        wb.close()


def test_overlapping_targets_deduplicate_same_issue(dataset):
    (dataset[1] / JOB / 'Q-MH-B-RD3-C1-D1 检查记录.csv').unlink()
    result, wb = execute(dataset, '--query', 'R&D03,R&D03-C01')
    wb.close()
    assert len(result['missingRecords']) == 2
    assert len(result['reportDetails']) == 1


def test_missing_job_folder_is_missing_file(dataset):
    job = dataset[1] / JOB
    for file in job.iterdir():
        file.unlink()
    job.rmdir()
    result, wb = execute(dataset)
    wb.close()
    assert [(r['category'], r['fileType']) for r in result['reportDetails']] == [
        ('缺失文件', '作业文件'), ('缺失文件', '记录文件')]


def test_insert_after_source_and_preserve_existing_detail_sheet(dataset):
    wb = openpyxl.load_workbook(dataset[0])
    wb.create_sheet('封面', 0)['A1'] = '保留的封面'
    wb.create_sheet('核查问题明细')['B2'] = '以前的报告'
    wb.save(dataset[0])
    wb.close()
    result, wb = execute(dataset)
    try:
        assert wb.sheetnames == ['封面', '研发部', '核查问题明细1', '核查问题明细']
        assert wb['核查问题明细']['B2'].value == '以前的报告'
    finally:
        wb.close()


@pytest.mark.parametrize('extension', ['.json', '.xlsx'])
def test_existing_outputs_are_preserved(dataset, extension):
    book, disk, output = dataset
    output.parent.mkdir()
    existing = output.with_suffix(extension)
    existing.write_bytes(b'preserve existing file')
    checklist = checker.load_checklist(str(book))
    scope = checker.resolve_targets(checklist, '')
    comparison = checker.compare(checklist, checker.scan_disk(str(disk), scope), scope)
    report = checker.write_report(comparison, {'out': str(output)})
    assert Path(report['xlsxPath']).name == '核查-1.xlsx'
    assert Path(report['jsonPath']).name == '核查-1.json'
    assert existing.read_bytes() == b'preserve existing file'
    assert 'markdownPath' not in report


def test_input_workbook_cannot_be_used_as_output(dataset):
    book, disk, output = dataset
    original = book.read_bytes()
    with pytest.raises(ValueError, match='原始清单'):
        checker._resolve_output_paths({'meta': {'sourceXlsx': str(book)}}, {'out': str(book)})
    assert book.read_bytes() == original
