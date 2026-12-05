"""分阶段测试入口及用例证据记录。"""
from __future__ import annotations

import argparse
from dataclasses import dataclass
import importlib.util
import json
import os
from pathlib import Path
import sys
import traceback
from types import ModuleType

ROOT = Path(__file__).resolve().parent.parent
MOCK_CHECKLIST = ROOT / 'simulation-test' / '模拟清单.xlsx'
DEFAULT_SOURCE = ROOT / '体系文件结构-2026-11-20更新.xlsx'
STAGES = {
    '01': ('基础工具', 'test_01_utilities'),
    '02': ('清单读取', 'test_02_checklist'),
    '03': ('查询范围', 'test_03_query'),
    '04': ('扫描磁盘', 'test_04_scan'),
    '05': ('口径校验', 'test_05_validate'),
    '06': ('差异比对', 'test_06_compare'),
    '07': ('报告生成', 'test_07_report'),
    '08': ('命令行入口', 'test_08_cli'),
}


@dataclass(frozen=True)
class Context:
    root: Path
    work: Path
    source_xlsx: Path | None
    checklist_path: Path
    checker: ModuleType


def load_checker():
    spec = importlib.util.spec_from_file_location('staged_check_records', ROOT / 'check-records.py')
    checker = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(checker)
    return checker


def save_json(path, data):
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')


def compact(data):
    return json.dumps(data, ensure_ascii=False, separators=(', ', ': '))


def console(label, message, tone, checker, color):
    print(f'{checker.terminal_text(label, tone, mode=color)} {message}', flush=True)


def execute_case(definition, context, stage, color):
    case_id, kind, title, inputs, expected, callback = definition
    case_dir = context.work / case_id
    case_dir.mkdir()
    label = f'{stage}/{case_id} {title}'
    console(f'[{kind}用例]', label, 'warning' if kind == '错误' else 'info', context.checker, color)
    console('  输入', inputs if isinstance(inputs, str) else compact(inputs), 'info', context.checker, color)
    error = None
    try:
        actual = callback()
        # 证据以保存后的 JSON 类型比对，避免终端显示与判断采用不同值。
        actual = json.loads(compact(actual))
        expected = json.loads(compact(expected))
        # 序列化后仍严格区分 false 和 0 等类型，字典键顺序无关。
        passed = json.dumps(actual, sort_keys=True) == json.dumps(expected, sort_keys=True)
    except Exception as exception:
        actual = {'exception': type(exception).__name__, 'message': str(exception)}
        error = traceback.format_exc()
        passed = False
    console('  预期', compact(expected), 'info', context.checker, color)
    console('  输出', compact(actual), 'info', context.checker, color)
    files = sorted(str(path.relative_to(case_dir)) for path in case_dir.rglob('*') if path.is_file())
    if files:
        listing = '、'.join(files[:4])
        if len(files) > 4:
            listing += f' 等 {len(files)} 个，完整清单见结果.json'
        console('  文件', listing, 'info', context.checker, color)
    evidence = {'id': case_id, 'stage': stage, 'kind': kind, 'label': label, 'input': inputs,
                'expected': expected, 'actual': actual, 'passed': passed,
                'errors': [] if passed else [error or '输出与预期不一致'], 'files': files}
    save_json(case_dir / '结果.json', evidence)
    console('[通过]' if passed else '[失败]', f'{stage}/{case_id}/结果.json',
            'success' if passed else 'error', context.checker, color)
    return evidence


def parse_args(stage=None):
    parser = argparse.ArgumentParser(description='独立运行各阶段测试，显示每条用例的输入、预期和输出')
    if stage is None:
        parser.add_argument('stage', nargs='?', default='all', choices=['all', 'list', *STAGES])
    parser.add_argument('--case', metavar='ID', help='只运行所选阶段中的一个用例')
    parser.add_argument('--out', type=Path, default=ROOT / 'evaluation', help='保存本轮结果的父目录')
    source = parser.add_mutually_exclusive_group()
    source.add_argument('--source', type=Path, help='阶段 02 使用的原始清单')
    source.add_argument('--no-source', action='store_true', help='仅使用模拟清单')
    parser.add_argument('--color', choices=('auto', 'always', 'never'), default='auto')
    args = parser.parse_args()
    if stage is not None:
        args.stage = stage
    if args.case and args.stage in ('all', 'list'):
        parser.error('--case 需要指定一个阶段，例如 ./run.sh stage 02 --case ID')
    if args.source and not args.source.is_file():
        parser.error(f'原始清单文件不存在：{args.source}')
    return parser, args


def run_selected(args):
    if args.stage == 'list':
        for number, (name, module) in STAGES.items():
            print(f'{number}  {name}  stage-tests/{module}.py')
        return 0

    directory = ROOT / 'stage-tests'
    target = directory if args.stage == 'all' else directory / (STAGES[args.stage][1] + '.py')
    color = {'auto': 'auto', 'always': 'yes', 'never': 'no'}[args.color]
    command = [sys.executable, '-B', '-m', 'pytest', '-vv', '-s', f'--color={color}', str(target),
               '--stage-output', str(args.out)]
    if args.case:
        command.extend(['--stage-case', args.case])
    if args.source:
        command.extend(['--stage-source', str(args.source)])
    if args.no_source:
        command.append('--stage-no-source')
    os.execv(sys.executable, command)


def run_stage(stage):
    _, args = parse_args(stage)
    return run_selected(args)


if __name__ == '__main__':
    _, args = parse_args()
    raise SystemExit(run_selected(args))
