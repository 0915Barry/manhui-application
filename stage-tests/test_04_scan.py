"""阶段 04：在独立目录中验证真实文件、层级和扫描异常。"""

import os
from pathlib import Path
from unittest.mock import patch

from support import run_stage


PROGRAM = 'Q-MH-B-RD3'
OTHER_PROGRAM = 'Q-MH-B-RD13'
JOB = f'{PROGRAM}-C1'


def make_tree(root, *, folders=(), files=()):
    root.mkdir(parents=True, exist_ok=True)
    for relative in folders:
        (root / relative).mkdir(parents=True, exist_ok=True)
    for relative in files:
        path = root / relative
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text('合成测试文件\n', encoding='utf-8')
    return root


def cases(ctx):
    def scan(path):
        return ctx.checker.scan_disk(str(path))

    def hierarchy():
        program_dir = f'{PROGRAM} 研发流程'
        job_dir = f'{program_dir}/{JOB} 测试作业'
        reports_config = f'{job_dir}/资料'
        root = make_tree(ctx.work / '04-hierarchy', files=[
            f'{program_dir}/{PROGRAM} 正文.docx', f'{reports_config}/{JOB}-D1 记录.csv', '根目录说明.txt',
        ])
        disk = scan(root)
        program = disk['programFolders'][0]
        return {
            '程序目录': [[folder['code'], folder['relPath']] for folder in disk['programFolders']],
            '程序直属文件': [item['name'] for item in program['directFiles']],
            '程序直属目录': [item['name'] for item in program['directDirs']],
            '子目录': [[item['relativePath'], item['parentRelativePath'], item['depth']]
                       for item in disk['allDirs']],
            '递归识别的文件': [[item['codeInfo']['canonical'], item['parentRelativePath'], item['depth']]
                             for item in disk['allFiles']],
            '根目录散文件': [item['name'] for item in disk['rootFiles']],
        }

    def noise():
        root = make_tree(ctx.work / '04-noise', files=[
            f'{PROGRAM}/~$正文.docx', f'{PROGRAM}/Thumbs.db', f'{PROGRAM}/正文.bak.docx',
            f'{PROGRAM}/{PROGRAM} DOC.PDF', f'{PROGRAM}/{PROGRAM}-D1.csv',
        ])
        disk = scan(root)
        return {
            '纳入文件': sorted(item['name'] for item in disk['allFiles']),
            '忽略文件': sorted(item['name'] for item in disk['ignored']),
            '统计': [disk['stats']['files'], disk['stats']['ignoredFiles']],
        }

    def symbolic_links():
        case = ctx.work / '04-links'
        outside = make_tree(case / '外部', files=[f'{PROGRAM}-D1.csv'])
        root = make_tree(case / '扫描目录', folders=[PROGRAM])
        (root / OTHER_PROGRAM).symlink_to(outside, target_is_directory=True)
        (root / PROGRAM / f'{PROGRAM}-D1.csv').symlink_to(outside / f'{PROGRAM}-D1.csv')
        (root / PROGRAM / '返回根目录').symlink_to(root, target_is_directory=True)
        (root / PROGRAM / '断链').symlink_to(outside / '不存在')
        disk = scan(root)
        return {
            '程序索引': list(disk['programFoldersByCode']),
            '识别为真实文件': [item['name'] for item in disk['allFiles']],
            '跳过链接': sorted(item['relativePath'] for item in disk['skippedSymlinks']),
            '读取错误': disk['stats']['readErrors'],
        }

    def wrong_level():
        root = make_tree(ctx.work / '04-wrapper', folders=[f'外层/{PROGRAM}', f'外层/{OTHER_PROGRAM}'])
        disk = scan(root)
        return {
            '已纳入程序目录': list(disk['programFoldersByCode']),
            '根目录提示': [[item['relativePath'], item['programCount'], item['programNames']]
                         for item in disk['wrapperHints']],
        }

    def empty():
        root = make_tree(ctx.work / '04-empty')
        disk = scan(root)
        return [disk['rootExists'], disk['rootIsDirectory'], disk['rootReadable'], disk['rootEntries']]

    def missing():
        disk = scan(ctx.work / '04-missing' / '不存在')
        return [disk['rootExists'], disk['rootReadable'], disk['stats']['readErrors'], disk['allFiles']]

    def regular_file():
        root = make_tree(ctx.work / '04-file-root', files=['普通文件.txt'])
        disk = scan(root / '普通文件.txt')
        return [disk['rootExists'], disk['rootIsDirectory'], disk['rootReadable'], disk['allFiles']]

    def incomplete_scan():
        root = make_tree(ctx.work / '04-unreadable', folders=[PROGRAM, OTHER_PROGRAM])
        real_scandir = os.scandir
        denied = root / PROGRAM

        def scandir(path):
            if Path(path) == denied:
                raise PermissionError('测试模拟拒绝读取程序目录')
            return real_scandir(path)

        # 保留真实目录集合，同时让其中一个程序目录的扫描失败。
        with patch.object(ctx.checker.os, 'scandir', side_effect=scandir):
            disk = scan(root)
        checklist = ctx.checker.load_checklist(str(ctx.checklist_path))
        scope = ctx.checker.resolve_targets(checklist, 'R&D03')
        validation = ctx.checker.validate_scope(checklist, disk, scope)
        return {
            '程序索引': sorted(disk['programFoldersByCode']),
            '读取错误路径': [item['relativePath'] for item in disk['readErrors']],
            '读取错误数': disk['stats']['readErrors'],
            '校验可继续': validation['ok'],
            '校验失败项': [item['name'] for item in validation['checks'] if not item['ok']],
        }

    program_dir = f'{PROGRAM} 研发流程'
    job_dir = f'{program_dir}/{JOB} 测试作业'
    return [
        ('04-hierarchy', '正常', '真实文件和三级目录进入正确索引',
         f'{program_dir}/{{{PROGRAM} 正文.docx, {JOB} 测试作业/资料/{JOB}-D1 记录.csv}}；根目录说明.txt',
         {'程序目录': [[PROGRAM, program_dir]], '程序直属文件': [f'{PROGRAM} 正文.docx'],
          '程序直属目录': [f'{JOB} 测试作业'], '子目录': [[job_dir, program_dir, 1], [f'{job_dir}/资料', job_dir, 2]],
          '递归识别的文件': [[PROGRAM, program_dir, 1], [f'{JOB}-D1', f'{job_dir}/资料', 3]],
          '根目录散文件': ['根目录说明.txt']}, hierarchy),
        ('04-noise', '边界', '临时文件、缓存和备份不进入正式文件索引',
         f'{PROGRAM}/{{~$正文.docx, Thumbs.db, 正文.bak.docx, {PROGRAM} DOC.PDF, {PROGRAM}-D1.csv}}',
         {'纳入文件': [f'{PROGRAM} DOC.PDF', f'{PROGRAM}-D1.csv'],
          '忽略文件': ['Thumbs.db', '~$正文.docx', '正文.bak.docx'], '统计': [2, 3]}, noise),
        ('04-links', '边界', '链接不会替代真实程序目录或记录文件',
         f'真实目录 {PROGRAM}；根目录 {OTHER_PROGRAM} 指向外部；程序内有记录链接、循环链接和断链',
         {'程序索引': [PROGRAM], '识别为真实文件': [], '跳过链接': [
             OTHER_PROGRAM, f'{PROGRAM}/{PROGRAM}-D1.csv', f'{PROGRAM}/断链', f'{PROGRAM}/返回根目录'],
          '读取错误': 0}, symbolic_links),
        ('04-empty', '边界', '空目录仍能正常扫描', '04-empty/ 无条目', [True, True, True, []], empty),
        ('04-wrapper', '错误', '选错父目录时给出正确层级提示', f'外层/{{{PROGRAM}, {OTHER_PROGRAM}}}',
         {'已纳入程序目录': [], '根目录提示': [['外层', 2, [OTHER_PROGRAM, PROGRAM]]]}, wrong_level),
        ('04-missing', '错误', '根目录不存在时返回读取错误', '04-missing/不存在',
         [False, False, 1, []], missing),
        ('04-file-root', '错误', '普通文件路径不能作为根目录', '04-file-root/普通文件.txt',
         [True, False, False, []], regular_file),
        ('04-unreadable', '错误', '程序目录存在但扫描不完整时禁止进入比对',
         f'根目录有 {PROGRAM}、{OTHER_PROGRAM}，模拟 {PROGRAM} 权限错误',
         {'程序索引': [OTHER_PROGRAM, PROGRAM], '读取错误路径': [PROGRAM], '读取错误数': 1,
          '校验可继续': False, '校验失败项': ['实盘读取完整性']}, incomplete_scan),
    ]


def test_scan_case(stage_case):
    stage_case()


if __name__ == '__main__':
    raise SystemExit(run_stage('04'))
