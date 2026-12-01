"""验证评估工具遇到失败、超时、缺少证据时不会误报通过。"""
import argparse
import importlib.util
import json
from pathlib import Path
import sys
import tempfile
import unittest

spec = importlib.util.spec_from_file_location('evaluation',Path(__file__).resolve().parent.parent/'evaluate.py')
evaluation = importlib.util.module_from_spec(spec)
spec.loader.exec_module(evaluation)


class EvaluationTests(unittest.TestCase):
    def test_nonzero_exit_never_becomes_success(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            result = evaluation.run_suite('failure',[sys.executable,'-c','raise SystemExit(2)'],root/'log.txt')
            path = root/'results.json'
            path.write_text('[{"passed":true}]')
            evaluation.read_evidence(result,path,evaluation.scenario_stats)
            self.assertEqual(result['status'],'failed')

    def test_missing_or_empty_results_are_errors(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory)/'missing.json'
            result = {'status':'passed'}
            evaluation.read_evidence(result,path,evaluation.scenario_stats)
            self.assertEqual(result['status'],'error')
            for text in ('[]','{}','[null]','not json'):
                with self.subTest(text=text):
                    path.write_text(text)
                    result = {'status':'passed'}
                    evaluation.read_evidence(result,path,evaluation.scenario_stats)
                    self.assertEqual(result['status'],'error')

    def test_failed_assertion_overrides_zero_exit(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory)/'results.json'
            path.write_text('[{"passed":false,"label":"broken","errors":["expected 1"]}]')
            result = {'status':'passed'}
            evaluation.read_evidence(result,path,evaluation.scenario_stats)
            self.assertEqual(result['status'],'failed')

    def test_timeout_is_error(self):
        with tempfile.TemporaryDirectory() as directory:
            result = evaluation.run_suite('timeout',[sys.executable,'-c','import time; time.sleep(1)'],Path(directory)/'log.txt',timeout=0.02)
            self.assertEqual(result['status'],'error')

    def test_observations_do_not_hide_failures(self):
        rows = [{'status':'观察','title':'规则','actual':0},
                {'status':'失败','title':'错误','expected':1,'actual':2}]
        stats = evaluation.boundary_stats(rows)
        self.assertEqual((stats['total'],stats['failed'],len(stats['observations'])),(1,1,1))
        with self.assertRaises(ValueError):
            evaluation.boundary_stats(rows[:1])

    def test_missing_performance_measurements_are_rejected(self):
        with self.assertRaises(ValueError):
            evaluation.performance_stats({'comparedScenarios':1,'recordCount':1800,'resultsEquivalent':True,'medianSeconds':{}})


if __name__=='__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('--json',type=Path)
    args = parser.parse_args()
    result = unittest.TextTestRunner(verbosity=2).run(unittest.defaultTestLoader.loadTestsFromTestCase(EvaluationTests))
    if args.json:
        args.json.write_text(json.dumps({
            'groupsRun':result.testsRun,'successful':result.wasSuccessful(),
            'failures':[{'test':str(test),'traceback':trace} for test,trace in result.failures],
            'errors':[{'test':str(test),'traceback':trace} for test,trace in result.errors],
            'skipped':[{'test':str(test),'reason':reason} for test,reason in result.skipped],
        },ensure_ascii=False,indent=2),encoding='utf-8')
    raise SystemExit(0 if result.wasSuccessful() else 1)
