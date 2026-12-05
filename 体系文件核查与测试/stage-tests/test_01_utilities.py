"""阶段 01：后续阶段共用的编号、类型及路径处理。"""
from support import run_stage


def cases(ctx):
    checker = ctx.checker

    def malformed_directory():
        disk_root = ctx.work / 'bad-code-downstream' / '待检查目录'
        valid_name = 'Q-MH-B-RD13 正常目录'
        bad_name = 'Q-MH-B-RD3-C1-D 残缺编号目录'
        for name in (valid_name, bad_name):
            (disk_root / name).mkdir(parents=True)
        checklist = checker.load_checklist(str(ctx.checklist_path))
        scope = checker.resolve_targets(checklist, 'R&D03')
        disk = checker.scan_disk(str(disk_root), scope)
        validation = checker.validate_scope(checklist, disk, scope)
        return {
            '程序索引': sorted(disk['programFoldersByCode']),
            '其余目录': [item['name'] for item in disk['rootOtherDirs']],
            '盘上缺少编号': [item['canonicalCode'] for item in validation['programSet']['missingOnDisk']],
            '可进入比对': validation['ok'],
        }

    return [
        ('normalize-code', '正常', '全角数字、前导零和横线归一化',
         'Ｑ－ＭＨ－Ｂ－ＲＤ００３—Ｃ０１—Ｄ００１', 'Q-MH-B-RD3-C1-D1',
         lambda: checker.normalize_code('Ｑ－ＭＨ－Ｂ－ＲＤ００３—Ｃ０１—Ｄ００１')),
        ('four-digit-code', '边界', '四位编号保留完整数字',
         'Q-MH-B-RD1000 样本.docx', 'Q-MH-B-RD1000',
         lambda: checker.extract_code_info('Q-MH-B-RD1000 样本.docx')['canonical']),
        ('bad-code', '错误', '残缺文件编号无法污染程序编号索引',
         'Q-MH-B-RD3-C1-D 样本.csv', None,
         lambda: checker.extract_code_info('Q-MH-B-RD3-C1-D 样本.csv')),
        ('bad-code-downstream', '错误', '残缺目录编号不能代替有效程序目录',
         {'查询': 'R&D03', '目录': ['Q-MH-B-RD13 正常目录', 'Q-MH-B-RD3-C1-D 残缺编号目录']},
         {'程序索引': ['Q-MH-B-RD13'], '其余目录': ['Q-MH-B-RD3-C1-D 残缺编号目录'],
          '盘上缺少编号': ['Q-MH-B-RD3'], '可进入比对': False}, malformed_directory),
        ('path-boundary', '边界', '同前缀的作业目录互不包含',
         {'文件': 'RD3/C10/file.csv', '目录': 'RD3/C1'}, False,
         lambda: checker.is_under_relative_path('RD3/C10/file.csv', 'RD3/C1')),
    ]


def test_utility_case(stage_case):
    stage_case()


if __name__ == '__main__':
    raise SystemExit(run_stage('01'))
