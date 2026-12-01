"""从命令行实际写出的报告读取断言值，核对三种格式中的业务结论。"""

from collections import Counter
import json
from pathlib import Path
import re

from openpyxl import load_workbook


TOTALS = (
    ('total', '总数', '查询对象总数'),
    ('complete', '齐全', '齐全'),
    ('missing', '缺失', '有缺失'),
    ('extra', '多余', '有多余'),
    ('anomaly', '异常', '有异常'),
)
COUNTS = {
    'missingRecords': '缺失记录', 'extraFiles': '多余文件', 'anomalies': '异常项',
    'duplicateCodes': '重复编号', 'unregisteredDirectories': '未登记作业目录',
    'bodyMissing': '正文缺失', 'jobMissing': '作业目录缺失',
}
COLORS = {'red': 'FFFFC7CE', 'yellow': 'FFFFEB9C', 'blue': 'FFBDD7EE'}


def summary_fields(actual, requested, location='summary'):
    """只投影指定的字段；报告缺字段与报告中字段值为空是两种不同的结果。"""
    result = {}
    for key, child in requested.items():
        if not isinstance(actual, dict) or key not in actual:
            raise ValueError(f'JSON 报告缺少字段 {location}.{key}')
        result[key] = (summary_fields(actual[key], child, f'{location}.{key}')
                       if isinstance(child, dict) else actual[key])
    return result


def cell_color(cell):
    fill = cell.fill
    return fill.fgColor.rgb if fill.patternType == 'solid' and fill.fgColor.type == 'rgb' else None


def markdown_value(value):
    return str(value).replace('\r\n', '<br>').replace('\n', '<br>').replace('|', '\\|')


def cross_format_errors(data, sheet, markdown):
    """逐项对照 JSON、Markdown 与报告新增的 Excel 补充区及底表标色。"""
    summary = data['summary']
    errors = []
    start = data['meta']['lastChecklistRow'] + 1
    rows = list(sheet.iter_rows(min_row=start, min_col=2, max_col=15))
    excel_totals = {row[0].value: str(row[1].value) for row in rows if isinstance(row[0].value, str)}
    for field, xlsx_label, md_label in TOTALS:
        value = summary[field]
        if (excel_totals.get(xlsx_label) != str(value)
                or f'| {md_label} | {value} |' not in markdown.splitlines()):
            errors.append(f'汇总不一致：{xlsx_label}')
    md_counts = next((line for line in markdown.splitlines() if line.startswith('**明细计数**')), '')
    for field, label in COUNTS.items():
        count_pattern = rf'{label}\s+{summary["counts"][field]}(?!\d)'
        if not all(re.search(count_pattern, line) for line in (md_counts, excel_totals.get('明细', ''))):
            errors.append(f'明细计数不一致：{label}')

    # 每个对象的状态必须出现在其自身的小节内，防止交换两个对象的结论仍通过。
    sections = re.split(r'^### ', markdown, flags=re.MULTILINE)[1:]
    if len(sections) != len(data['perTarget']):
        errors.append('Markdown 的对象小节数量有误')
    for target, section in zip(data['perTarget'], sections):
        title = f"{target['code']} {target['name']}（Excel 行 {target['row']}）"
        status = target['statusText']
        if target['status'] != 'complete':
            status += f"（{target['status']}）"
        if title not in section.splitlines()[0] or f'- 状态：{status}' not in section.splitlines():
            errors.append(f"Markdown 的对象或状态有误：{target['code']}")
        for item in target['missingRecords']:
            record_row = f"| {markdown_value(item['code'])} | {markdown_value(item['name'])} | {item['row']} |"
            if record_row not in section:
                errors.append(f"Markdown 漏报缺失：{item['code']}")
        for item in target['extraFiles']:
            if f"| {markdown_value(item['relativePath'])} |" not in section:
                errors.append(f"Markdown 漏报多余路径：{item['relativePath']}")
        for item in target['anomalies']:
            detail = item['relativePath'] if item['kind'] == 'unregistered_job_dir' else item['message']
            if markdown_value(detail) not in section:
                errors.append(f'Markdown 漏报异常：{detail}')
        for item in target['duplicates']:
            paths = ' / '.join(markdown_value(p) for p in item['paths'])
            if f"- {markdown_value(item['code'])}：{paths}" not in section.splitlines():
                errors.append(f"Markdown 漏报重复路径：{item['code']}")

    # Excel 缺失记录标在原清单上。仅找到原本就存在的 P 列编号不构成标色证据。
    for item in data['missingRecords']:
        n = item['row']
        if sheet[f'P{n}'].value != item['code'] or any(
            cell_color(sheet[f'{col}{n}']) != COLORS['red'] for col in 'OPQ'
        ):
            errors.append(f"Excel 未在缺失记录原行标红：{item['code']}")
    for mark in data['rowMarks']:
        for col in mark['columns']:
            address = f"{col}{mark['row']}"
            if cell_color(sheet[address]) != COLORS[mark['color']]:
                errors.append(f'Excel 标色不符：{address}')

    # 补充区的编号数据行才是问题明细。颜色图例和标题即使包含同样的文本也不能命中。
    excel_details = Counter((row[8].value, row[13].value, cell_color(row[0]))
                            for row in rows if isinstance(row[0].value, int))
    expected_details = Counter((item['relativePath'], item['file'], COLORS['yellow'])
                               for item in data['extraFiles'])
    for item in data['anomalies']:
        if item['kind'] == 'unregistered_job_dir':
            files = item.get('files', [])
            content = '；'.join(f['name'] for f in files)
            description = f"内含 {item['fileCount']} 个文件：{content}" if files else '空目录'
            expected_details[item['relativePath'], description, COLORS['blue']] += 1
        else:
            paths = '；'.join(item.get('paths') or []) or '—'
            expected_details[paths, item['message'], COLORS['blue']] += 1
    if excel_details != expected_details:
        errors.append(f'Excel 补充区明细不符，遗漏 {expected_details - excel_details}，多出 {excel_details - expected_details}')
    return errors


def observe_report(output_json: Path, case_home: Path, expected: dict) -> dict:
    data = json.loads(output_json.read_text(encoding='utf-8'))
    observed = {}
    if '汇总' in expected:
        observed['汇总'] = summary_fields(data['summary'], expected['汇总'])
    if '对象编号' in expected:
        observed['对象编号'] = [target['canonicalCode'] for target in data['perTarget']]
    for label, collection, key in (
        ('缺失编号', 'missingRecords', 'canonicalCode'),
        ('多余路径', 'extraFiles', 'relativePath'),
        ('重复编号', 'duplicates', 'canonicalCode'),
        ('异常类型', 'anomalies', 'kind'),
    ):
        if label in expected:
            observed[label] = sorted({item[key] for item in data[collection]})
    if '报告内容一致' in expected:
        markdown = output_json.with_suffix('.md').read_text(encoding='utf-8')
        book = load_workbook(output_json.with_suffix('.xlsx'), data_only=True)
        try:
            errors = cross_format_errors(data, book[data['meta']['sheetName']], markdown)
        finally:
            book.close()
        if errors:
            print(f'  [{case_home.name}] ' + '\n  '.join(errors))
        observed['报告内容一致'] = not errors
    return observed
