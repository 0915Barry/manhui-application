"""从独立目录调用实际核查脚本，并记录可复核的测试证据。"""
from __future__ import annotations

from dataclasses import dataclass
import hashlib
import importlib.util
import json
import os
from pathlib import Path
import shlex
import shutil
import subprocess
import sys
from typing import Callable
from zipfile import BadZipFile

from report_checks import observe_report


ROOT = Path(__file__).resolve().parents[1]
CHECKLIST = ROOT / 'simulation-test' / '模拟清单.xlsx'
PROGRAM = 'Q-MH-B-RD3 产品设计程序'
JOB = f'{PROGRAM}/Q-MH-B-RD3-C1 测试作业'
DIRECT_RECORD = f'{PROGRAM}/Q-MH-B-RD3-D1 审批记录.csv'
JOB_RECORD = f'{JOB}/Q-MH-B-RD3-C1-D1 检查记录.csv'
SECOND_PROGRAM = 'Q-MH-B-RD13 样品管理程序'


@dataclass(frozen=True)
class Case:
    id: str
    title: str
    kind: str
    setup: str
    expected: dict
    prepare: Callable[[Path, Path, Path], None] | None = None
    args: tuple[str, ...] = ()


def save_json(path, value):
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')


def load_baseline():
    path = ROOT / 'simulation-test' / 'run-tests.py'
    spec = importlib.util.spec_from_file_location('integration_disk_baseline', path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module.baseline()


def inventory(directory):
    """保留目录（含空目录）和文件摘要，精确比较运行前后落盘状态。"""
    items = {}
    for path in sorted(directory.rglob('*')):
        name = path.relative_to(directory).as_posix()
        items[name] = '目录' if path.is_dir() else hashlib.sha256(path.read_bytes()).hexdigest()
    return items


def display(label, value, color):
    if sys.stdout.isatty() and 'NO_COLOR' not in os.environ:
        label = f'\033[{color}m{label}\033[0m'
    print(f'{label} {value}', flush=True)


def run_case(case, home, baseline):
    home.mkdir()
    book = home / '清单.xlsx'
    disk = home / '待检查文件'
    output = home / '报告'
    shutil.copyfile(CHECKLIST, book)
    disk.mkdir()
    output.mkdir()
    for name, content in baseline.items():
        path = disk / name
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(content)
    if case.prepare:
        case.prepare(book, disk, output)

    book_hash = hashlib.sha256(book.read_bytes()).hexdigest()
    inputs = inventory(disk)
    old_outputs = inventory(output)
    save_json(home / '输入清单.json', {'清单.xlsx': book_hash, '待检查文件': inputs, '预置输出': old_outputs})
    cli = ['--xlsx', book.name, '--disk', disk.name, '--out', '报告/核查.xlsx', *case.args]
    command = [sys.executable, '-B', str(ROOT / 'check-records.py'), *cli]
    (home / '命令参数.json').write_text(json.dumps(cli, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    print()
    display(f'[{case.kind}]', f'{case.id} {case.title}', '33' if case.kind == '错误' else '36')
    display('输入', case.setup, '36')
    display('命令', shlex.join(command), '36')
    display('预期', json.dumps(case.expected, ensure_ascii=False), '36')
    proc = subprocess.run(command, cwd=home, capture_output=True, text=True, encoding='utf-8', timeout=60)
    for label, content in [('标准输出', proc.stdout), ('标准错误', proc.stderr)]:
        (home / f'{label}.txt').write_text(content, encoding='utf-8')
        display(label, content.rstrip() or '（空）', '36')

    outputs = inventory(output)
    new_files = sorted(name for name in outputs.keys() - old_outputs.keys() if (output / name).is_file())
    diagnostics = case.expected['标准错误含']
    actual = {
        '退出码': proc.returncode,
        '新报告扩展名': sorted(Path(name).suffix for name in new_files),
        '标准错误含': [fragment for fragment in diagnostics if fragment in proc.stderr],
        '输入保持原样': book.is_file() and book_hash == hashlib.sha256(book.read_bytes()).hexdigest()
                      and disk.is_dir() and inputs == inventory(disk),
    }
    if '原有输出保持原样' in case.expected:
        actual['原有输出保持原样'] = all(outputs.get(name) == value for name, value in old_outputs.items())
    if '新报告文件名' in case.expected:
        actual['新报告文件名'] = new_files
    details = [output / name for name in new_files if Path(name).suffix == '.json']
    if len(details) == 1:
        try:
            actual.update(observe_report(details[0], home, case.expected))
        except (OSError, ValueError, KeyError, BadZipFile) as error:
            actual['报告读取错误'] = f'{type(error).__name__} {error}'
    matches = json.dumps(actual, sort_keys=True) == json.dumps(case.expected, sort_keys=True)
    passed = matches and 'Traceback (most recent call last)' not in proc.stderr
    evidence = dict(id=case.id, title=case.title, kind=case.kind, setup=case.setup, args=cli,
                    expected=case.expected, actual=actual, passed=passed, new_files=new_files)
    save_json(home / '结果.json', evidence)
    display('实际', json.dumps(actual, ensure_ascii=False), '36')
    display('[通过]' if passed else '[失败]', f'{case.id}/结果.json', '32' if passed else '31')
    return evidence
