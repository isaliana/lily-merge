#!/bin/bash
# 思佳财务咨询公司 · 报表合并工具 — launch the GUI (macOS/Linux dev)
cd "$(dirname "$0")" || exit 1
exec .venv/bin/python -m sijia_merge "$@"
