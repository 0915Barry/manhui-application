"""针对目录索引、报告防覆盖和缺失目录统计的回归测试。"""
import importlib.util
import argparse
import json
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

HERE = Path(__file__).resolve().parent
spec = importlib.util.spec_from_file_location('check_records', HERE.parent / 'check-records.py')
checker = importlib.util.module_from_spec(spec)
spec.loader.exec_module(checker)


class RegressionTests(unittest.TestCase):
    def test_scanning_beyond_python_recursion_limit(self):
        # 模拟 1100 层目录，不依赖操作系统的路径长度上限。
        class Directory:
            def __init__(self,name): self.name = name
            def is_dir(self,**kwargs): return True
            def is_file(self,**kwargs): return False
            def is_symlink(self): return False
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            def entries(path):
                relative = Path(path).relative_to(root)
                if not relative.parts: return [Directory('Q-MH-B-RD3 程序')]
                return [Directory('子')] if len(relative.parts)<=1100 else []
            with patch.object(checker.os,'scandir',side_effect=entries):
                disk = checker.scan_disk(directory)
            self.assertEqual(len(disk['allDirs']),1100)
            self.assertEqual(disk['readErrors'],[])

    def test_existing_sidecars_are_not_overwritten(self):
        for ext in ('.md', '.json', '.xlsx'):
            with self.subTest(extension=ext), tempfile.TemporaryDirectory() as directory:
                root = Path(directory)
                existing = root / ('report' + ext)
                existing.write_text('keep me')
                comparison = {'meta': {'sourceXlsx': str(HERE / '模拟清单.xlsx')}}
                outputs = checker._resolve_output_paths(comparison, {'out': str(root / 'report.xlsx')})
                self.assertEqual(Path(outputs['xlsxPath']).name, 'report-1.xlsx')
                self.assertEqual(existing.read_text(), 'keep me')

    def test_original_checklist_alias_is_rejected(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / 'source.xlsx'
            source.write_text('original')
            alias = root / 'alias.xlsx'
            alias.symlink_to(source)
            with self.assertRaisesRegex(ValueError, '不能覆盖原始清单'):
                checker._resolve_output_paths({'meta': {'sourceXlsx': str(source)}}, {'out': str(alias)})

    def test_nested_directory_parent_is_immediate_parent(self):
        with tempfile.TemporaryDirectory() as directory:
            (Path(directory) / 'Q-MH-B-RD3 程序/作业/子目录').mkdir(parents=True)
            disk = checker.scan_disk(directory)
            child = next(d for d in disk['allDirs'] if d['name'] == '子目录')
            self.assertEqual(child['parentRelativePath'], 'Q-MH-B-RD3 程序/作业')

    def test_missing_program_preserves_expected_counts(self):
        checklist = checker.load_checklist(str(HERE / '模拟清单.xlsx'))
        scope = checker.resolve_targets(checklist, 'R&D13')
        with tempfile.TemporaryDirectory() as directory:
            comparison = checker.compare(checklist, checker.scan_disk(directory), scope)
        self.assertEqual(comparison['perTarget'][0]['expected'], {'directRecords':1,'jobRecords':1,'jobs':1})

    def test_missing_program_preserves_job_expected_counts(self):
        checklist = checker.load_checklist(str(HERE / '模拟清单.xlsx'))
        scope = checker.resolve_targets(checklist, 'R&D13-C1')
        with tempfile.TemporaryDirectory() as directory:
            comparison = checker.compare(checklist, checker.scan_disk(directory), scope)
        self.assertEqual(comparison['perTarget'][0]['expected'], {'directRecords':0,'jobRecords':1,'jobs':1})


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('--json',type=Path,help='保存机器可读的回归测试结果')
    args = parser.parse_args()
    suite = unittest.defaultTestLoader.loadTestsFromTestCase(RegressionTests)
    result = unittest.TextTestRunner(verbosity=2).run(suite)
    if args.json:
        args.json.write_text(json.dumps({
            'groupsRun':result.testsRun,'successful':result.wasSuccessful(),
            'failures':[{'test':str(test),'traceback':trace} for test,trace in result.failures],
            'errors':[{'test':str(test),'traceback':trace} for test,trace in result.errors],
            'skipped':[{'test':str(test),'reason':reason} for test,reason in result.skipped],
        },ensure_ascii=False,indent=2),encoding='utf-8')
    raise SystemExit(0 if result.wasSuccessful() else 1)
