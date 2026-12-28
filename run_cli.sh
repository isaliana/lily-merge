#!/bin/bash
# CLI entry, e.g.:  ./run_cli.sh -p demo/母公司/资产负债表.xls -s demo/子公司/资产负债表.xls
cd "$(dirname "$0")" || exit 1
exec .venv/bin/python -m sijia_merge.cli "$@"
