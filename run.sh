#!/usr/bin/env bash
set -euo pipefail

PROJECT_DIR="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
action="${1:-help}"
if [[ "$action" == "help" || "$action" == "--help" || "$action" == "-h" ]]; then
  echo "用法："
  echo "  ./run.sh test                  运行全部测试并生成 EVALUATION.md"
  echo "  ./run.sh stage list            列出独立测试阶段"
  echo "  ./run.sh stage 02              用 pytest 显示清单读取的输入、预期和输出"
  echo "  ./run.sh stage all             用 pytest 逐条运行全部阶段"
  echo "  ./run.sh integration [-k IT-09]  运行全流程集成测试并显示实际输入输出"
  echo "  ./run.sh check --xlsx 清单.xlsx --disk 待检查目录 --out 报告目录"
  echo "环境：Python 3.10+，核查依赖见 requirements.txt，测试依赖见 requirements-test.txt"
  exit 0
fi
if [[ "$action" != "test" && "$action" != "check" && "$action" != "stage" && "$action" != "integration" ]]; then
  echo "未知操作：$action。运行 ./run.sh help 查看用法。" >&2
  exit 2
fi
shift

check_python() {
  "$1" -c 'import sys; sys.exit(sys.version_info < (3, 10));' >/dev/null 2>&1 || return 1
  "$1" -c "$required_imports" >/dev/null 2>&1
}
dependency_file="requirements.txt"
required_imports="import openpyxl"
if [[ "$action" != "check" ]]; then
  dependency_file="requirements-test.txt"
  required_imports="import openpyxl, pytest"
fi
selected_python=""
if [[ -n "${CHECK_RECORDS_PYTHON:-}" ]]; then
  if ! check_python "$CHECK_RECORDS_PYTHON"; then
    echo "CHECK_RECORDS_PYTHON 指定的环境不可用，需要 Python 3.10+ 并安装 $dependency_file。" >&2
    exit 1
  fi
  selected_python="$CHECK_RECORDS_PYTHON"
else
  for candidate in "$PROJECT_DIR/.venv/bin/python" python3 "$HOME/.cache/codex-runtimes/codex-primary-runtime/dependencies/python/bin/python3"; do
    if check_python "$candidate"; then selected_python="$candidate"; break; fi
  done
fi
if [[ -z "$selected_python" ]]; then
  echo "没有找到可用环境。请在项目目录执行：" >&2
  echo "  python3 -m venv .venv" >&2
  echo "  .venv/bin/python -m pip install -r $dependency_file" >&2
  exit 1
fi
if [[ "$action" == "test" ]]; then
  exec "$selected_python" -B "$PROJECT_DIR/evaluate.py" "$@"
fi
if [[ "$action" == "stage" ]]; then
  exec "$selected_python" -B "$PROJECT_DIR/stage-tests/support.py" "$@"
fi
if [[ "$action" == "integration" ]]; then
  if [[ "$#" -gt 0 && "$1" != -* ]]; then
    exec "$selected_python" -B -m pytest -vv -s "$@"
  fi
  exec "$selected_python" -B -m pytest -vv -s "$PROJECT_DIR/integration-tests" "$@"
fi
exec "$selected_python" -B "$PROJECT_DIR/check-records.py" "$@"
