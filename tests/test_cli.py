"""End-to-end through the CLI."""

from __future__ import annotations

import os

import xlrd

from sijia_merge.cli import main
from sijia_merge.i18n import set_language

from conftest import PAIRS, path


def test_period_gate_blocks_and_writes_nothing(tmp_path, capsys):
    out = tmp_path / "blocked.xls"
    code = main(["-p", path(PAIRS["bs"][0]), "-s", path(PAIRS["bs"][1]), "-o", str(out)])
    captured = capsys.readouterr()
    assert code == 1
    assert not out.exists()
    assert "会计期间不一致" in captured.err
    set_language("zh")


def test_ignore_period_merges(tmp_path, capsys):
    out = tmp_path / "merged.xls"
    code = main(["-p", path(PAIRS["bs"][0]), "-s", path(PAIRS["bs"][1]),
                 "-o", str(out), "--ignore-period"])
    captured = capsys.readouterr()
    assert code == 0
    assert out.exists()
    assert "已生成" in captured.out
    sheet = xlrd.open_workbook(str(out)).sheet_by_index(0)
    assert abs(sheet.cell_value(35, 2) - 1330320.61) < 0.005
    set_language("zh")


def test_english_output(tmp_path, capsys):
    out = tmp_path / "en.xls"
    code = main(["-p", path(PAIRS["is"][0]), "-s", path(PAIRS["is"][1]),
                 "-o", str(out), "--ignore-period", "--lang", "en"])
    captured = capsys.readouterr()
    assert code == 0 and "Written:" in captured.out
    set_language("zh")


def test_custom_entity_and_tax_id(tmp_path):
    out = tmp_path / "custom.xls"
    main(["-p", path(PAIRS["is"][0]), "-s", path(PAIRS["is"][1]), "-o", str(out),
          "--ignore-period", "--entity", "测试合并主体", "--tax-id", "999"])
    sheet = xlrd.open_workbook(str(out)).sheet_by_index(0)
    assert sheet.cell_value(2, 0) == "核算单位：测试合并主体"
    assert sheet.cell_value(1, 0) == "纳税人识别号：999"
    set_language("zh")


def test_bad_file_returns_two(tmp_path, capsys):
    bad = tmp_path / "bad.xls"
    bad.write_bytes(b"PK\x03\x04" + b"\x00" * 32)
    code = main(["-p", str(bad), "-s", path(PAIRS["is"][1]), "-o", str(tmp_path / "o.xls")])
    assert code == 2
    assert ".xlsx" in capsys.readouterr().err
    set_language("zh")


def test_default_output_name(tmp_path):
    import shutil
    parent = tmp_path / os.path.basename(PAIRS["cf"][0])
    shutil.copy(path(PAIRS["cf"][0]), parent)
    code = main(["-p", str(parent), "-s", path(PAIRS["cf"][1]), "--ignore-period"])
    assert code == 0
    assert (tmp_path / "现金流量表_合并_2026-07-31.xls").exists()
    set_language("zh")


def test_survives_a_legacy_windows_console(tmp_path):
    """Windows consoles default to a legacy code page; printing Chinese killed the CLI.

    Reproduced on the CI runner as UnicodeEncodeError from cp1252. Run as a subprocess
    because the encoding is fixed when the interpreter starts.
    """
    import subprocess
    import sys
    from conftest import NEWFMT, XLSX_SUB

    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    # pytest's `pythonpath` setting does not reach a subprocess, and CI does not
    # pip-install the package, so point PYTHONPATH at src/ explicitly.
    env = dict(
        os.environ,
        PYTHONIOENCODING="cp1252",
        QT_QPA_PLATFORM="offscreen",
        PYTHONPATH=os.path.join(root, "src"),
    )
    out = tmp_path / "legacy.xls"
    proc = subprocess.run(
        [sys.executable, "-m", "sijia_merge.cli",
         "-p", path(NEWFMT["cf"][0]), "-s", path(XLSX_SUB), "-o", str(out)],
        capture_output=True, env=env, cwd=root,
    )
    assert proc.returncode == 0, proc.stderr.decode("utf-8", "replace")
    assert out.exists()


def test_missing_stdout_does_not_crash(monkeypatch, tmp_path):
    """A frozen --windowed build has no console: sys.stdout can be None."""
    import sys as _sys
    from sijia_merge.cli import use_utf8_output

    monkeypatch.setattr(_sys, "stdout", None)
    monkeypatch.setattr(_sys, "stderr", None)
    use_utf8_output()
    assert _sys.stdout is not None and _sys.stderr is not None
    print("this must not raise")
