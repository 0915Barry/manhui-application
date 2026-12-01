"""阶段 02：检查清单字段、索引、归属关系和错误拦截。"""

from contextlib import ExitStack, redirect_stderr, redirect_stdout
import hashlib
import io
from unittest.mock import patch

import openpyxl

from support import run_stage
from workbook_fixture import make_variant


P3 = 'Q-MH-B-RD3'
P13 = 'Q-MH-B-RD13'
J3 = P3 + '-C1'
J13 = P13 + '-C1'
R3 = J3 + '-D1'
R3_DIRECT = P3 + '-D1'
MOCK_COUNTS = {'programs': 2, 'jobs': 2, 'records': 4}
EXPECTED_ISOLATION = {'有效程序仍可定位': P3, '校验放行': False, '阻断清单错误': True, '命令行退出码': 1,
                      '命令行错误说明': True, '命令行调用的后续阶段': [], '生成报告': False}


def counts_and_header(checklist):
    return {
        '工作表': checklist['sheetName'],
        '读取列': checklist['columnsRead'],
        'E4/F4': [checklist['header'][column] for column in ('E', 'F')],
        '数量': checklist['counts'],
        '末行': checklist['lastDataRow'],
        '警告': warnings(checklist),
    }


def warnings(checklist):
    return [[item['severity'], item['type'], item.get('row')] for item in checklist['warnings']]


def fields(item, names):
    return {name: item[name] for name in names}


def checker_isolation(ctx, path, work, message):
    """证明结构错误在 CLI 入口拦截，直接调用校验函数也会阻断。"""
    disk_root = work / '待检查文件'
    for program in (P3, P13):
        (disk_root / program).mkdir(parents=True, exist_ok=True)
    checker = ctx.checker
    snapshot = checker.load_checklist(path)
    scope = checker.resolve_targets(snapshot, P3)
    disk = checker.scan_disk(str(disk_root), scope)
    validation = checker.validate_scope(snapshot, disk, scope, {'allowProgramSetMismatch': True})

    output_dir = work / '正式报告'
    stderr = io.StringIO()
    with ExitStack() as stack:
        downstream = {name: stack.enter_context(patch.object(checker, name))
                      for name in ('resolve_targets', 'scan_disk', 'validate_scope', 'compare', 'write_report')}
        stack.enter_context(redirect_stdout(io.StringIO()))
        stack.enter_context(redirect_stderr(stderr))
        exit_code = checker.main(['--xlsx', str(path), '--disk', str(disk_root), '--out', str(output_dir),
                                  '--allow-scope-mismatch'])
    return {
        '有效程序仍可定位': scope['targets'][0]['canonicalCode'] if scope['ok'] else None,
        '校验放行': validation['ok'],
        '阻断清单错误': any('清单读取不完整' in reason for reason in validation['blocking']),
        '命令行退出码': exit_code,
        '命令行错误说明': message in stderr.getvalue(),
        '命令行调用的后续阶段': [name for name, spy in downstream.items() if spy.called],
        '生成报告': output_dir.exists(),
    }


def real_source_shape(ctx, source):
    """用类型化单元格读取作独立计数，终端只展示结构证据。"""
    board = openpyxl.load_workbook(source, read_only=False, data_only=True)
    try:
        sheet = board['研发部']
        expected_counts = dict.fromkeys(MOCK_COUNTS, 0)
        expected_last = 4
        for row_number, row in enumerate(sheet.iter_rows(min_row=5, min_col=6, max_col=16, values_only=True), 5):
            for key, offset in [('programs', 0), ('jobs', 5), ('records', 10)]:
                value = row[offset]
                if value is not None and str(value).strip():
                    expected_counts[key] += 1
                    expected_last = row_number
        expected_header = [sheet['E4'].value, sheet['F4'].value]
        available_row = sheet.max_row + 1
    finally:
        board.close()
    checklist = ctx.checker.load_checklist(source)
    return checklist, expected_counts, expected_last, expected_header, available_row


def cases(ctx):
    checker = ctx.checker
    mock = ctx.checklist_path
    tests = []

    def add(case_id, kind, title, inputs, expected, run):
        tests.append((case_id, kind, title, inputs, expected, run))

    def variant(case_id, edits=None, *, sheet_name=None, source=mock):
        return make_variant(source, ctx.work / case_id / '清单样本.xlsx', edits, new_sheet_name=sheet_name)

    def file_error(path, error_type, message):
        try:
            checker.load_checklist(path)
        except error_type as error:
            return {'异常类型': type(error).__name__, '错误说明匹配': message in str(error)}
        return {'异常类型': None, '错误说明匹配': False}

    add('missing-file', '错误', '清单文件不存在', '不存在的.xlsx',
        {'异常类型': 'FileNotFoundError', '错误说明匹配': True},
        lambda: file_error(ctx.work / 'missing-file' / '不存在的.xlsx', FileNotFoundError, '清单文件不存在'))
    add('missing-sheet', '错误', '默认工作表不存在', '将研发部重命名为测试清单，按默认工作表读取',
        {'异常类型': 'ValueError', '错误说明匹配': True},
        lambda: file_error(variant('missing-sheet', sheet_name='测试清单'), ValueError, '未找到「研发部」工作表'))

    baseline_shape = {
        '工作表': '研发部', '读取列': 'B～Q', 'E4/F4': ['程序名称', '程序编号'],
        '数量': MOCK_COUNTS, '末行': 8, '警告': [],
    }
    add('custom-sheet', '边界', '按指定工作表读取', '工作表重命名为测试清单，传入 sheetName=测试清单',
        {**baseline_shape, '工作表': '测试清单'},
        lambda: counts_and_header(checker.load_checklist(variant('custom-sheet', sheet_name='测试清单'), {'sheetName': '测试清单'})))
    add('missing-header', '错误', '第 4 行程序表头缺失', {'E4': None, 'F4': None},
        {**baseline_shape, 'E4/F4': ['', ''], '警告': [['warning', 'header', None]]},
        lambda: counts_and_header(checker.load_checklist(variant('missing-header', {'E4': None, 'F4': None}))))

    expected_fields = {
        '程序': {'type': 'program', 'row': 5, 'rawCode': P3, 'code': P3, 'programNumber': 3, 'name': '产品设计程序',
                 'processCode': 'P3', 'processName': '产品设计程序', 'dept': '研发部', 'version': 'A/0',
                 'directRecordCodes': [R3_DIRECT], 'jobCodes': [J3]},
        '作业': {'type': 'job', 'row': 5, 'rawCode': J3, 'code': J3, 'programNumber': 3, 'programCode': P3, 'jobNumber': 1,
                 'name': '测试作业', 'dept': '研发部', 'version': 'A/0', 'programName': '产品设计程序', 'recordCodes': [R3]},
        '记录': {'type': 'record', 'row': 6, 'rawCode': R3, 'code': R3, 'programNumber': 3, 'programCode': P3,
                 'jobCode': J3, 'ownerType': 'job', 'ownerCode': J3, 'name': '检查记录', 'version': 'A/0',
                 'jobName': '测试作业', 'programName': '产品设计程序'},
        '直属记录': {'row': 5, 'code': R3_DIRECT, 'jobCode': None, 'ownerType': 'program', 'ownerCode': P3, 'name': '审批记录'},
    }

    def read_fields():
        actual = checker.load_checklist(mock)
        by_tier = {'程序': actual['programByCode'][P3], '作业': actual['jobByCode'][J3],
                   '记录': actual['recordByCode'][R3], '直属记录': actual['recordByCode'][R3_DIRECT]}
        return {name: fields(by_tier[name], expected) for name, expected in expected_fields.items()}

    add('field-mapping', '正常', 'B～Q 列字段及三级关联', '模拟清单第 4 行表头和第 5～6 行数据',
        {'结构': baseline_shape, '字段': expected_fields},
        lambda: {'结构': counts_and_header(checker.load_checklist(mock)), '字段': read_fields()})

    def blank_rows():
        last = checker.load_checklist(variant('blank-rows', {'F10': ' ', 'K10': None, 'P10': None,
                                                               'E11': '只有名称，无编号', 'J11': '只有名称，无编号', 'O11': '只有名称，无编号'}))
        return counts_and_header(last)

    add('blank-rows', '边界', '空行、空白编号及只有名称的行', '插入空行、空白编号和只有名称的行', baseline_shape, blank_rows)

    def optional_columns():
        actual = checker.load_checklist(variant('blank-fields', {'E5': None, 'G5': '   ', 'J5': None, 'Q6': None}))
        return {'数量': actual['counts'], '程序名': actual['programByCode'][P3]['name'],
                '部门': actual['programByCode'][P3]['dept'], '作业名': actual['jobByCode'][J3]['name'],
                '记录版本': actual['recordByCode'][R3]['version'], '警告': warnings(actual)}

    add('blank-fields', '边界', '有合法编号但其他字段留空', 'E5、J5、Q6 清空，G5 只有空格',
        {'数量': MOCK_COUNTS, '程序名': '', '部门': '', '作业名': '', '记录版本': '', '警告': []}, optional_columns)

    for tier, cell, wrong_type in [('program', 'F10', 'Q-MH-B-RD90-C1'),
                                   ('job', 'K10', 'Q-MH-B-RD91-D1'),
                                   ('record', 'P10', 'Q-MH-B-RD92')]:
        for fault, value in [('malformed', 'INVALID-' + cell), ('wrong-type', wrong_type)]:
            case_id = f'{tier}-{fault}'
            error = f'invalid_{tier}_code'

            def invalid(case_id=case_id, cell=cell, value=value):
                path = variant(case_id, {cell: value})
                snapshot = checker.load_checklist(path)
                return {'数量': snapshot['counts'], '警告': warnings(snapshot),
                        '错误行进入索引': any(item['row'] == 10 for key in ('programByCode', 'jobByCode', 'recordByCode')
                                               for item in snapshot[key].values()),
                        '下游': checker_isolation(ctx, path, ctx.work / case_id, '编号无法识别')}

            add(case_id, '错误', f'{cell} 编号' + ('格式非法' if fault == 'malformed' else '类型错列'), {cell: value},
                {'数量': MOCK_COUNTS, '警告': [['error', error, 10]], '错误行进入索引': False,
                 '下游': EXPECTED_ISOLATION}, invalid)

    def mixed_row():
        valid_job = P3 + '-C2'
        valid_record = valid_job + '-D1'
        path = variant('mixed-row', {'F10': 'BAD-F10', 'K10': valid_job, 'P10': valid_record})
        snapshot = checker.load_checklist(path)
        return {'警告': warnings(snapshot), '程序索引': list(snapshot['programByCode']),
                '已有程序关联': snapshot['programByCode'][P3]['jobCodes'],
                '新作业关联': snapshot['jobByCode'][valid_job]['recordCodes'],
                '下游': checker_isolation(ctx, path, ctx.work / 'mixed-row', '编号无法识别')}

    add('mixed-row', '错误', '同一行混有错误程序与有效作业、记录',
        {'F10': 'BAD-F10', 'K10': P3 + '-C2', 'P10': P3 + '-C2-D1'},
        {'警告': [['error', 'invalid_program_code', 10]], '程序索引': [P3, P13],
         '已有程序关联': [J3, P3 + '-C2'], '新作业关联': [P3 + '-C2-D1'], '下游': EXPECTED_ISOLATION}, mixed_row)

    for tier, cell, code, new_code, names in [
        ('program', 'F10', P3, 'Ｑ－ＭＨ－Ｂ－Ｒ＆Ｄ００３', 'E10'),
        ('job', 'K10', J3, 'q-mh-b-r&d003-c001', 'J10'),
        ('record', 'P10', R3, 'Q-MH-B-RD003-C01-D001', 'O10'),
    ]:
        case_id = f'{tier}-normalized-duplicate'
        index = f'{tier}ByCode'
        name_index = f'{tier}ByName'

        def duplicate(case_id=case_id, cell=cell, code=code, new_code=new_code, names=names, index=index, name_index=name_index):
            path = variant(case_id, {cell: new_code, names: '重复项独立名称'})
            snapshot = checker.load_checklist(path)
            retained = snapshot[index][code]
            return {'数量': snapshot['counts'], '警告': warnings(snapshot), '保留原行': retained['row'],
                    '保留原编号': retained['rawCode'], '重复名称进入索引': '重复项独立名称' in snapshot[name_index],
                    '下游': checker_isolation(ctx, path, ctx.work / case_id, '编号重复')}

        add(case_id, '错误', f'{cell} 规范化后与原编号重复', {cell: new_code, names: '重复项独立名称'},
            {'数量': MOCK_COUNTS, '警告': [['error', f'duplicate_{tier}_code', 10]],
             '保留原行': 6 if tier == 'record' else 5, '保留原编号': code, '重复名称进入索引': False,
             '下游': EXPECTED_ISOLATION}, duplicate)

    for case_id, cell, code, kinds, tier, message in [
        ('orphan-job', 'K10', 'Q-MH-B-RD999-C1', ['orphan_job'], 'job', '找不到所属程序文件'),
        ('orphan-direct-record', 'P10', 'Q-MH-B-RD999-D1', ['orphan_record_program'], 'record', '找不到所属程序文件'),
        ('orphan-job-record', 'P10', P3 + '-C999-D1', ['orphan_record_job'], 'record', '找不到所属作业文件'),
        ('orphan-both-parents', 'P10', 'Q-MH-B-RD999-C1-D1', ['orphan_record_job', 'orphan_record_program'], 'record', '找不到所属作业文件'),
    ]:
        def orphan(case_id=case_id, cell=cell, code=code, tier=tier, message=message):
            path = variant(case_id, {cell: code})
            snapshot = checker.load_checklist(path)
            attached = [*snapshot['programByCode'][P3]['jobCodes'], *snapshot['programByCode'][P3]['directRecordCodes'],
                        *snapshot['jobByCode'][J3]['recordCodes']]
            return {'警告': warnings(snapshot), '保留错误项供诊断': snapshot[f'{tier}ByCode'][code]['row'] == 10,
                    '污染有效对象关联': code in attached,
                    '下游': checker_isolation(ctx, path, ctx.work / case_id, message)}

        add(case_id, '错误', f'{cell} 上级归属缺失', {cell: code, '放行参数': '--allow-scope-mismatch'},
            {'警告': [['error', kind, 10] for kind in kinds], '保留错误项供诊断': True, '污染有效对象关联': False,
             '下游': EXPECTED_ISOLATION}, orphan)

    def same_names():
        snapshot = checker.load_checklist(variant('same-name-index', {'E5': '《同名程序》', 'E7': '同名程序'}))
        scope = checker.resolve_targets(snapshot, '同名程序')
        return {'程序名称索引': [item['code'] for item in snapshot['programByName']['同名程序']],
                '作业名称索引': [item['code'] for item in snapshot['jobByName']['测试作业']],
                '记录名称索引': [item['code'] for item in snapshot['recordByName']['审批记录']],
                '查询状态': scope['reason'], '候选': [item['code'] for item in scope['candidates']]}

    add('same-name-index', '边界', '同名记录的索引保留所有对象', {'E5': '《同名程序》', 'E7': '同名程序'},
        {'程序名称索引': [P3, P13], '作业名称索引': [J3, J13], '记录名称索引': [R3_DIRECT, P13 + '-D1'],
         '查询状态': 'ambiguous', '候选': [P3, P13]}, same_names)

    def sorting():
        edits = {'F5': P13, 'K5': J13, 'P5': P13 + '-D1', 'P6': J13 + '-D1',
                 'F7': P3, 'K7': J3, 'P7': R3_DIRECT, 'P8': R3,
                 'K9': P3 + '-C10', 'K10': P3 + '-C2'}
        snapshot = checker.load_checklist(variant('sorting-counts', edits))
        return {'程序排序': [item['code'] for item in snapshot['programs']], '作业排序': [item['code'] for item in snapshot['jobs']],
                '记录排序': [item['code'] for item in snapshot['records']], '末行': snapshot['lastDataRow'],
                '数量': snapshot['counts'], '索引数量': [len(snapshot[key]) for key in ('programByCode', 'jobByCode', 'recordByCode')]}

    add('sorting-counts', '边界', '程序和作业按数值排序，记录按源行排序', 'RD13 在 RD3 之前，C10 在 C2 之前，记录故意跨程序排列',
        {'程序排序': [P3, P13], '作业排序': [J3, P3 + '-C2', P3 + '-C10', J13],
         '记录排序': [P13 + '-D1', J13 + '-D1', R3_DIRECT, R3], '末行': 10,
         '数量': {'programs': 2, 'jobs': 4, 'records': 4}, '索引数量': [2, 4, 4]}, sorting)

    def downstream():
        snapshot = checker.load_checklist(mock)
        scope = checker.resolve_targets(snapshot, 'R&D03-C01')
        disk_root = ctx.work / 'downstream-contract' / '待检查文件'
        (disk_root / P3 / J3).mkdir(parents=True)
        (disk_root / P3 / J3 / (J3 + '.docx')).touch()
        (disk_root / P13).mkdir()
        disk = checker.scan_disk(str(disk_root), scope)
        validation = checker.validate_scope(snapshot, disk, scope)
        comparison = checker.compare(snapshot, disk, scope, {'validation': validation})
        return {'查询编码': scope['targets'][0]['canonicalCode'], '校验放行': validation['ok'],
                '预期记录数': comparison['perTarget'][0]['expected']['jobRecords'],
                '缺失记录': [entry['canonicalCode'] for entry in comparison['missingRecords']]}

    add('downstream-contract', '正常', '用清单索引查询、校验和比对', '查询 R&D03-C01，盘中有作业正文，缺少登记的作业记录',
        {'查询编码': J3, '校验放行': True, '预期记录数': 1, '缺失记录': [R3]}, downstream)

    if ctx.source_xlsx is not None:
        source = ctx.source_xlsx

        def real_baseline():
            result, counts, final_row, headers, _ = real_source_shape(ctx, source)
            return {'三层非空编号数与索引一致': result['counts'] == counts,
                    '有效数据末行一致': result['lastDataRow'] == final_row,
                    '第4行表头一致': [result['header'][column] for column in ('E', 'F')] == [str(value or '').strip() for value in headers],
                    '任一程序存在': counts['programs'] > 0, '结构错误': [item['type'] for item in result['warnings'] if item['severity'] == 'error']}

        add('source-baseline', '正常', '真实清单只读基线', f'{source.name} 的研发部工作表，独立核对三层计数、表头与末行',
            {'三层非空编号数与索引一致': True, '有效数据末行一致': True, '第4行表头一致': True,
             '任一程序存在': True, '结构错误': []}, real_baseline)

        def real_injection(case_id, duplicate):
            digest = hashlib.sha256(source.read_bytes()).hexdigest()
            baseline, _, _, _, row = real_source_shape(ctx, source)
            if duplicate:
                first_record = baseline['records'][0]
                path = variant(case_id, {f'P{row}': first_record['code'].lower(), f'O{row}': '注入的重复记录'}, source=source)
            else:
                path = variant(case_id, {f'F{row}': 'INVALID-FOR-LOAD-CHECKLIST', f'E{row}': '注入的非法程序'}, source=source)
            result = checker.load_checklist(path)
            old_codes = set(baseline['recordByCode']) if duplicate else set(baseline['programByCode'])
            new_codes = set(result['recordByCode']) if duplicate else set(result['programByCode'])
            did_retain = (result['recordByCode'][first_record['code']]['row'] == first_record['row'] if duplicate
                          else all(item['row'] != row for item in result['programByCode'].values()))
            disk = ctx.work / case_id / '待检查文件'
            disk.mkdir()
            out = ctx.work / case_id / '正式报告'
            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()) as cli_error:
                exit_code = checker.main(['--xlsx', str(path), '--disk', str(disk), '--out', str(out)])
            return {'警告': [item['type'] for item in result['warnings'] if item.get('row') == row],
                    '索引数量不变': result['counts'] == baseline['counts'], '索引编号不变': old_codes == new_codes,
                    '错误项未覆盖原索引': did_retain, '原件哈希一致': hashlib.sha256(source.read_bytes()).hexdigest() == digest,
                    'CLI 遇到结构错误': '清单存在结构错误' in cli_error.getvalue(), 'CLI 退出码': exit_code,
                    '生成报告': out.exists()}

        for case_id, duplicate, usage, warning in [
            ('source-invalid-program', False, '末尾空行 F 列追加非法程序编号', 'invalid_program_code'),
            ('source-duplicate-record', True, '末尾空行 P 列追加已有记录的规范化重复编号', 'duplicate_record_code'),
        ]:
            add(case_id, '错误', '真实清单副本注入' + ('重复记录' if duplicate else '非法程序'), f'{source.name} 的独立副本，{usage}',
                {'警告': [warning], '索引数量不变': True, '索引编号不变': True, '错误项未覆盖原索引': True,
                 '原件哈希一致': True, 'CLI 遇到结构错误': True, 'CLI 退出码': 1, '生成报告': False},
                lambda case_id=case_id, duplicate=duplicate: real_injection(case_id, duplicate))

    return tests


def test_checklist_case(stage_case):
    stage_case()


if __name__ == '__main__':
    raise SystemExit(run_stage('02'))
