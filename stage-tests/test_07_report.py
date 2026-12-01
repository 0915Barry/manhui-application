#!/usr/bin/env python3
"""阶段 07：打开 XLSX、Markdown 和 JSON，核对报告与比对结论。"""

import hashlib
import json
from pathlib import Path
import shutil

from openpyxl import load_workbook

from flow_fixtures import JOB_RECORD, PROGRAM, PROGRAM_BODY, compare_disk, make_disk
from support import run_stage


def sha256(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def error_result(call):
    try:
        call()
    except (ValueError, OSError) as error:
        return type(error).__name__
    return '未报错'


def cases(ctx):
    def content():
        case = 'three-formats'
        source_digest = sha256(ctx.checklist_path)
        disk = make_disk(ctx, case, omit=[JOB_RECORD, PROGRAM_BODY],
                         extra={f'{PROGRAM}/额外附件.txt': b'fixture'})
        result = compare_disk(ctx, disk)
        outputs = ctx.checker.write_report(result, {'out': str(disk.parent / '核查.xlsx')})
        workbook = load_workbook(outputs['xlsxPath'])
        try:
            sheet = workbook['研发部']
            detail = next(cell for row in sheet.iter_rows() for cell in row if cell.value == '额外附件.txt')
            xlsx = {
                'P6': sheet['P6'].value,
                'O6/P6/Q6': [sheet[address].fill.fgColor.rgb for address in ('O6','P6','Q6')],
                'E5/F5': [sheet[address].fill.fgColor.rgb for address in ('E5','F5')],
                '多余附件所在单元格颜色': detail.fill.fgColor.rgb,
            }
        finally:
            workbook.close()
        markdown = Path(outputs['markdownPath']).read_text(encoding='utf-8')
        stored = json.loads(Path(outputs['jsonPath']).read_text(encoding='utf-8'))
        return {
            '三种文件': sorted(Path(outputs[key]).name for key in ('xlsxPath','markdownPath','jsonPath')),
            'XLSX': xlsx,
            'Markdown明细': [fragment for fragment in ('| 有缺失 | 1 |','额外附件.txt','程序正文缺失')
                              if fragment in markdown],
            'JSON与比对结果完全一致': stored == result,
            '原清单字节未变': sha256(ctx.checklist_path) == source_digest,
        }

    def collisions():
        case = 'sidecar-collision'
        disk = make_disk(ctx, case)
        home = disk.parent
        originals = {'核查.md': '旧的说明', '核查-1.json': '旧的记录'}
        for name, value in originals.items():
            (home / name).write_text(value, encoding='utf-8')
        outputs = ctx.checker.write_report(compare_disk(ctx, disk), {'out': str(home / '核查.xlsx')})
        return {
            '新文件': sorted(Path(outputs[key]).name for key in ('xlsxPath','markdownPath','jsonPath')),
            '保留旧文件': {name:(home / name).read_text(encoding='utf-8') for name in originals},
        }

    def incomplete():
        directory = ctx.work / 'incomplete-input'
        requested = directory / '核查.xlsx'
        error = error_result(lambda: ctx.checker.write_report({'meta':{'sourceXlsx':str(ctx.checklist_path)}},
                                                             {'out':str(requested)}))
        return {'错误类型': error, '生成文件': list_outputs(directory)}

    def output_is_file():
        disk = make_disk(ctx, 'invalid-output')
        output = disk.parent / '被占用位置'
        output.write_text('保持原样', encoding='utf-8')
        result = compare_disk(ctx, disk)
        error = error_result(lambda: ctx.checker.write_report(result, {'out':str(output)}))
        return {'错误类型':error,'旧文件':output.read_text(encoding='utf-8'),
                '生成报告':sorted(path.name for path in disk.parent.glob('*.xlsx'))}

    def source_as_output():
        disk = make_disk(ctx, 'source-as-output')
        source = disk.parent / '模拟清单副本.xlsx'
        shutil.copyfile(ctx.checklist_path, source)
        source_digest = sha256(source)
        result = compare_disk(ctx, disk, checklist_path=source)
        error = error_result(lambda:ctx.checker.write_report(result, {'out':str(source)}))
        return {'错误类型':error,'输入清单字节未变':sha256(source)==source_digest,
                '生成报告':sorted(path.name for path in disk.parent.iterdir() if path.is_file() and path!=source)}

    return [
        ('three-formats','正常','同一组差异生成三份报告并保留正确标色',
         {'缺失记录':JOB_RECORD,'缺失正文':PROGRAM_BODY,'新增':f'{PROGRAM}/额外附件.txt','输出':'核查.xlsx'},
         {'三种文件':['核查.json','核查.md','核查.xlsx'],
          'XLSX':{'P6':'Q-MH-B-RD3-C1-D1','O6/P6/Q6':['FFFFC7CE']*3,
                  'E5/F5':['FFBDD7EE']*2,'多余附件所在单元格颜色':'FFFFEB9C'},
          'Markdown明细':['| 有缺失 | 1 |','额外附件.txt','程序正文缺失'],
          'JSON与比对结果完全一致':True,'原清单字节未变':True}, content),
        ('sidecar-collision','边界','只有同名 Markdown 或 JSON 时整组报告改名',
         {'旧文件':['核查.md','核查-1.json'],'请求输出':'核查.xlsx'},
         {'新文件':['核查-2.json','核查-2.md','核查-2.xlsx'],
          '保留旧文件':{'核查.md':'旧的说明','核查-1.json':'旧的记录'}}, collisions),
        ('incomplete-input','错误','缺少汇总的数据不会开始写报告',
         {'输入比对数据':'仅有 meta，缺少 summary','请求输出':'核查.xlsx'},
         {'错误类型':'ValueError','生成文件':[]}, incomplete),
        ('invalid-output','错误','输出位置被普通文件占用时保留原文件',
         {'请求输出':'已有普通文件“被占用位置”'},
         {'错误类型':'FileExistsError','旧文件':'保持原样','生成报告':[]}, output_is_file),
        ('source-as-output','错误','输出与输入清单同路径时拒绝写入',
         {'输入与输出':'本用例独立的模拟清单副本.xlsx'},
         {'错误类型':'ValueError','输入清单字节未变':True,'生成报告':[]}, source_as_output),
    ]


def list_outputs(directory):
    return sorted(path.name for path in directory.iterdir()) if directory.exists() else []


def test_report_case(stage_case):
    stage_case()


if __name__ == '__main__':
    raise SystemExit(run_stage('07'))
