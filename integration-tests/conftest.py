"""让端到端场景可由 pytest 单独选择，并隔离每一轮实测文件。"""
from datetime import datetime
import hashlib
from pathlib import Path
import platform
import tempfile

import openpyxl
import pytest

from integration_support import ROOT, load_baseline, run_case, save_json


def pytest_addoption(parser):
    parser.addoption('--integration-output', type=Path, metavar='DIR',
                     help='保存实测数据的新目录或空目录，默认在 evaluation 下新建')


@pytest.fixture(scope='session')
def integration_session(request):
    output = request.config.getoption('--integration-output')
    if output is None:
        parent = ROOT / 'evaluation'
        parent.mkdir(exist_ok=True)
        output = Path(tempfile.mkdtemp(prefix='integration-', dir=parent))
    else:
        output = output.resolve()
        output.mkdir(parents=True, exist_ok=True)
        if any(output.iterdir()):
            pytest.fail(f'请为本轮指定空的实测目录，已有文件位于 {output}')
    started = datetime.now().astimezone().isoformat(timespec='seconds')
    results = []
    baseline = load_baseline()
    yield output, baseline, results
    summary = {'started': started, 'finished': datetime.now().astimezone().isoformat(timespec='seconds'),
               'python': platform.python_version(), 'pytest': pytest.__version__, 'openpyxl': openpyxl.__version__,
               'platform': platform.system(), 'scriptSha256': hashlib.sha256((ROOT / 'check-records.py').read_bytes()).hexdigest(),
               'cases': results}
    save_json(output / '集成测试结果.json', summary)
    print(f'\nRESULT_DIR {output}', flush=True)


@pytest.fixture
def run_flow(integration_session):
    output, baseline, results = integration_session

    def execute(case):
        row = run_case(case, output / case.id, baseline)
        results.append(row)
        assert row['actual'] == row['expected']
        assert row['passed'], '请核对实际与预期的字段类型及命令的标准错误'

    return execute
