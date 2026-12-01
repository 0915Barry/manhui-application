"""把每条阶段用例收集为独立的 pytest 参数项并保存运行证据。"""
from __future__ import annotations

import hashlib
from pathlib import Path
import re
import tempfile

import pytest

from support import Context, DEFAULT_SOURCE, MOCK_CHECKLIST, ROOT, STAGES, console, execute_case, load_checker, save_json


MARKS = {'正常': 'normal', '边界': 'boundary', '错误': 'input_error'}
RUN_KEY = pytest.StashKey()


def pytest_addoption(parser):
    group = parser.getgroup('check-records', '核查脚本分阶段测试')
    group.addoption('--stage-output', type=Path, default=ROOT / 'evaluation', help='本轮证据保存目录的上级')
    group.addoption('--stage-source', type=Path, help='指定阶段 02 的真实清单')
    group.addoption('--stage-no-source', action='store_true', help='仅使用模拟清单')
    group.addoption('--stage-case', help='在单阶段中选择精确用例 ID')


def pytest_configure(config):
    config.addinivalue_line('markers', 'normal: 合法的常规业务输入')
    config.addinivalue_line('markers', 'boundary: 合法边界或范围限制')
    config.addinivalue_line('markers', 'input_error: 验证错误业务输入对下游数据或流程的影响')


class StageRun:
    def __init__(self, config):
        self.checker = load_checker()
        self.color = {'yes': 'always', 'no': 'never', 'auto': 'auto'}[config.getoption('color')]
        source = config.getoption('--stage-source')
        no_source = config.getoption('--stage-no-source')
        if source and no_source:
            raise pytest.UsageError('--stage-source 与 --stage-no-source 不能同时使用')
        if source and not source.is_file():
            raise pytest.UsageError(f'原始清单文件不存在：{source}')
        self.source = None if no_source else source or (DEFAULT_SOURCE if DEFAULT_SOURCE.is_file() else None)
        if self.source:
            self.source = self.source.resolve()
        self.output = config.getoption('--stage-output').resolve()
        self.collect_only = config.getoption('collectonly')
        self.directory = None
        self.originals = {MOCK_CHECKLIST: self.digest(MOCK_CHECKLIST)}
        self.rows = {}

    @staticmethod
    def digest(path):
        return hashlib.sha256(path.read_bytes()).hexdigest()

    def context(self, stage):
        if self.directory is None and not self.collect_only:
            self.output.mkdir(parents=True, exist_ok=True)
            self.directory = Path(tempfile.mkdtemp(prefix='run-stages-', dir=self.output))
        base = self.directory or self.output / 'collect-only'
        return Context(ROOT, base / stage, self.source, MOCK_CHECKLIST, self.checker)

    def run_case(self, definition, context, stage):
        if stage not in self.rows:
            context.work.mkdir()
            self.rows[stage] = []
            if stage == '02' and self.source and self.source not in self.originals:
                self.originals[self.source] = self.digest(self.source)
            print()
            console(f'[{stage}]', STAGES[stage][0], 'info', self.checker, self.color)
        evidence = execute_case(definition, context, stage, self.color)
        self.rows[stage].append(evidence)
        if not evidence['passed']:
            pytest.fail(f"{evidence['label']}：{evidence['errors'][0]}", pytrace=False)

    def finalize(self, session, exitstatus):
        print()
        unchanged = all(path.is_file() and self.digest(path) == digest
                        for path, digest in self.originals.items())
        if not unchanged:
            session.exitstatus = pytest.ExitCode.TESTS_FAILED
            console('[失败]', '原始清单文件发生变化', 'error', self.checker, self.color)
        summaries, rows = [], []
        for stage, stage_rows in sorted(self.rows.items()):
            name = STAGES[stage][0]
            passed = sum(row['passed'] for row in stage_rows)
            summary = {'id': stage, 'name': name, 'total': len(stage_rows), 'passed': passed,
                       'failed': len(stage_rows) - passed}
            summaries.append(summary)
            rows.extend(stage_rows)
            save_json(self.directory / stage / '阶段结果.json', {**summary, 'cases': stage_rows})
            console('[阶段小结]', f'{name} 通过 {passed}/{len(stage_rows)}',
                    'success' if passed == len(stage_rows) else 'error', self.checker, self.color)

        save_json(self.directory / '分阶段结果.json', {'stages': summaries, 'cases': rows,
                  'originalsUnchanged': unchanged, 'pytestVersion': pytest.__version__,
                  'pytestExitCode': int(session.exitstatus),
                  'source': str(self.source) if self.source and '02' in self.rows else None})
        passed = sum(row['passed'] for row in rows)
        console('[总计]', f'{len(summaries)} 个阶段，{passed}/{len(rows)} 个用例通过',
                'success' if unchanged and exitstatus == pytest.ExitCode.OK else 'error',
                self.checker, self.color)
        print(f'RESULT_DIR {self.directory}', flush=True)


def pytest_generate_tests(metafunc):
    if 'stage_case' not in metafunc.fixturenames:
        return
    config = metafunc.config
    run = config.stash.get(RUN_KEY, None)
    if run is None:
        run = config.stash[RUN_KEY] = StageRun(config)
    module_name = Path(metafunc.module.__file__).stem
    stage = next(stage for stage, (_, name) in STAGES.items() if name == module_name)
    context = run.context(stage)
    definitions = list(metafunc.module.cases(context))
    ids = [definition[0] for definition in definitions]
    if not ids or len(ids) != len(set(ids)) or not all(re.fullmatch(r'[a-z0-9][a-z0-9_-]*', value) for value in ids):
        raise pytest.UsageError(f'阶段 {stage} 的用例 ID 必须非空、唯一，仅含小写字母、数字、中划线和下划线')
    selected = config.getoption('--stage-case')
    if selected and selected not in ids:
        raise pytest.UsageError(f'阶段 {stage} 没有用例 {selected}。可用 ID：{", ".join(ids)}')
    params = []
    for definition in definitions:
        case_id, kind, *_ = definition
        if not selected or selected == case_id:
            params.append(pytest.param((context, stage, definition), id=case_id,
                                       marks=getattr(pytest.mark, MARKS[kind])))
    metafunc.parametrize('stage_case', params, indirect=True)


@pytest.fixture
def stage_case(request):
    context, stage, definition = request.param
    run = request.config.stash[RUN_KEY]

    def execute():
        run.run_case(definition, context, stage)

    return execute


def pytest_sessionfinish(session, exitstatus):
    run = session.config.stash.get(RUN_KEY, None)
    if run and run.directory and run.rows:
        run.finalize(session, exitstatus)
