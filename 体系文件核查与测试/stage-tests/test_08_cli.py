#!/usr/bin/env python3
"""阶段 08：用实际命令核对退出码，并记录 main 调用了哪些阶段。"""

from contextlib import ExitStack, redirect_stderr, redirect_stdout
import io
import json
import os
from pathlib import Path
import re
import shlex
import subprocess
import sys
from unittest.mock import patch

from flow_fixtures import JOB_RECORD, PROGRAM, make_disk
from support import run_stage
from workbook_fixture import make_variant


STEPS = ('load_checklist', 'resolve_targets', 'scan_disk', 'validate_scope', 'compare', 'write_report')


def traced_main(checker, args):
    invoked = []

    def trace(name):
        original = getattr(checker, name)

        def call(*args, **kwargs):
            invoked.append(name)
            return original(*args, **kwargs)

        return call

    with ExitStack() as stack:
        for name in STEPS:
            stack.enter_context(patch.object(checker, name, new=trace(name)))
        stack.enter_context(redirect_stdout(io.StringIO()))
        stack.enter_context(redirect_stderr(io.StringIO()))
        return {'退出码':checker.main(args),'调用步骤':invoked}


def run_command(ctx, home, args):
    command = [sys.executable, '-B', str(ctx.root / 'check-records.py'), *args]
    command_line = shlex.join(command)
    env = os.environ.copy()
    env.pop('NO_COLOR', None)
    proc = subprocess.run(command, cwd=ctx.root, env=env,
                          capture_output=True, text=True, encoding='utf-8', timeout=30)
    (home / '命令.txt').write_text(command_line+'\n', encoding='utf-8')
    (home / '标准输出.txt').write_text(proc.stdout, encoding='utf-8')
    (home / '标准错误.txt').write_text(proc.stderr, encoding='utf-8')
    print(f'  执行命令 {command_line}', flush=True)
    for label, contents in [('标准输出', proc.stdout), ('标准错误', proc.stderr)]:
        plain = re.sub(r'\x1b\[[0-9;]*m', '', contents).rstrip()
        if plain:
            print(f'  {label}\n{plain}', flush=True)
    return proc


def list_outputs(directory):
    return sorted(path.suffix for path in directory.iterdir()) if directory.exists() else []


def cases(ctx):
    def successful(case_id, query='', omit=()):
        disk = make_disk(ctx, case_id, omit=omit)
        output = disk.parent / '报告'
        args = ['--xlsx',str(ctx.checklist_path),'--disk',str(disk),'--out',str(output)]
        if query:
            args += ['--query',query]
        proc = run_command(ctx, disk.parent, args)
        detail = next(output.glob('*.json'), None)
        summary = json.loads(detail.read_text(encoding='utf-8'))['summary'] if detail else {}
        return {
            '退出码':proc.returncode,'报告扩展名':list_outputs(output),
            '查询对象数':summary.get('total'),'齐全对象数':summary.get('complete'),
            '缺失对象数':summary.get('missing'),
            '有终端核查摘要':'研发部体系文件齐全性核查完成' in proc.stdout,
            '有未处理异常':'Traceback' in proc.stderr,
        }

    def help_only():
        home = ctx.work / 'help'
        home.mkdir(parents=True,exist_ok=True)
        proc = run_command(ctx, home, ['--help'])
        return {'退出码':proc.returncode,'有用法提示':'用法' in proc.stdout,
                '调用追踪':traced_main(ctx.checker, ['--help'])}

    def blocked(case_id, diagnostic, *, bad_checklist=False, query='', absent_disk=False, duplicate_dir=False):
        disk = make_disk(ctx, case_id)
        home = disk.parent
        source = ctx.checklist_path
        if bad_checklist:
            source = home / '非法列值.xlsx'
            make_variant(ctx.checklist_path, source, {'F5':'INVALID-F5'})
        if absent_disk:
            disk = home / '不存在的根目录'
        if duplicate_dir:
            (disk / f'{PROGRAM}副本').mkdir()
        output = home / '报告'
        args = ['--xlsx',str(source),'--disk',str(disk),'--out',str(output)]
        if query:
            args += ['--query',query]
        if duplicate_dir:
            args.append('--allow-scope-mismatch')
        proc = run_command(ctx, home, args)
        trace = traced_main(ctx.checker, args)
        markers = [diagnostic] if isinstance(diagnostic, str) else diagnostic
        return {
            '退出码':proc.returncode, '错误定位':diagnostic if all(marker in proc.stderr for marker in markers) else proc.stderr,
            '生成报告':list_outputs(output),'有未处理异常':'Traceback' in proc.stderr,
            '调用追踪':trace,
        }

    def expected_blocked(code, diagnostic, invoked):
        return {'退出码':code,'错误定位':diagnostic,'生成报告':[],'有未处理异常':False,
                '调用追踪':{'退出码':code,'调用步骤':list(invoked)}}

    def terminal_colors():
        home = ctx.work / 'terminal-colors'
        visible = {}
        for mode in ('auto', 'always', 'never'):
            attempt = home / mode
            attempt.mkdir()
            proc = run_command(ctx, attempt, ['--color', mode])
            visible[mode] = {'退出码': proc.returncode, '红色错误标题': '\x1b[1;31m' in proc.stderr,
                             '错误提示': '缺少 --disk' in proc.stderr}
        return visible

    complete = {'退出码':0,'报告扩展名':['.json','.md','.xlsx'],'查询对象数':2,
                '齐全对象数':2,'缺失对象数':0,'有终端核查摘要':True,'有未处理异常':False}
    partial_markers = ['查询条件未全部解析，未开始核查', 'R&D99：']
    return [
        ('complete-flow','正常','从模拟清单和目录完成全流程',
         {'清单':'模拟清单.xlsx','待检查目录':'两个完整程序目录','查询':'默认全量','输出':'报告/'},
         complete, lambda:successful('complete-flow')),
        ('report-with-problems','边界','有实际缺失时仍成功生成核查报告',
         {'查询':'R&D03-C01','省略':JOB_RECORD},
         {**complete,'查询对象数':1,'齐全对象数':0,'缺失对象数':1},
         lambda:successful('report-with-problems','R&D03-C01',[JOB_RECORD])),
        ('help','边界','查看帮助不会打开清单或扫描目录', ['--help'],
         {'退出码':0,'有用法提示':True,'调用追踪':{'退出码':0,'调用步骤':[]}},help_only),
        ('bad-checklist-stops','错误','清单结构错误时不会解析查询或访问目录',
         {'清单':'模拟清单副本，F5=INVALID-F5','待检查目录':'两个完整程序目录'},
         expected_blocked(1,'清单存在结构错误',STEPS[:1]),
         lambda:blocked('bad-checklist-stops','清单存在结构错误',bad_checklist=True)),
        ('unresolved-query-stops','错误','查询一部分命中时也不会进入扫描',
         {'参数':['--query','R&D03,R&D99'],'待检查目录':'两个完整程序目录'},
         expected_blocked(2,partial_markers,STEPS[:2]),
         lambda:blocked('unresolved-query-stops',partial_markers,query='R&D03,R&D99')),
        ('bad-disk-stops','错误','根目录不存在时不会执行差异比对或报告生成',
         {'清单':'模拟清单.xlsx','待检查目录':'不存在的根目录'},
         expected_blocked(3,'口径校验未通过',STEPS[:4]),
         lambda:blocked('bad-disk-stops','口径校验未通过',absent_disk=True)),
        ('duplicate-stops','错误','允许范围差异也不能绕过重复程序目录校验',
         {'新增重复目录':f'{PROGRAM}副本','参数':['--allow-scope-mismatch']},
         expected_blocked(3,'盘上重复',STEPS[:4]),
         lambda:blocked('duplicate-stops','盘上重复',duplicate_dir=True)),
        ('terminal-colors','边界','终端强制上色，重定向默认纯文本',
         {'命令参数':['--color auto','--color always','--color never'],'错误输入':'缺少 --disk','输出':'捕获 stderr'},
         {mode:{'退出码':1,'红色错误标题':mode=='always','错误提示':True} for mode in ('auto','always','never')},
         terminal_colors),
    ]


def test_cli_case(stage_case):
    stage_case()


if __name__ == '__main__':
    raise SystemExit(run_stage('08'))
