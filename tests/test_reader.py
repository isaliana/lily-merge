from __future__ import annotations

import pytest

from sijia_merge.core.reader import LoadError, load

from conftest import PAIRS, XLSX_SUB, path


def test_format_detected_by_content_not_extension():
    """Lily's exports have arrived as real .xlsx carrying a .xls name."""
    from sijia_merge.core.reader import detect_kind
    assert detect_kind(path(PAIRS["bs"][0])) == "xls"
    assert detect_kind(path(XLSX_SUB)) == "xlsx"


def test_xlsx_loads(tmp_path):
    book = load(path(XLSX_SUB))
    assert book.kind == "xlsx"
    assert book.extension == ".xlsx"
    assert book.report_type == "现金流量表"
    assert book.schemas[0].value_cols == [2, 3]


def test_corrupt_zip_is_rejected(tmp_path):
    fake = tmp_path / "报表.xls"                 # .xls name, truncated zip content
    fake.write_bytes(b"PK\x03\x04" + b"\x00" * 64)
    with pytest.raises(LoadError) as exc:
        load(str(fake))
    assert exc.value.code in ("unreadable", "not_excel")


def test_rejects_garbage(tmp_path):
    fake = tmp_path / "报表.xls"
    fake.write_bytes(b"not an excel file at all")
    with pytest.raises(LoadError) as exc:
        load(str(fake))
    assert exc.value.code == "not_excel"


def test_missing_file():
    with pytest.raises(LoadError) as exc:
        load("/nonexistent/报表.xls")
    assert exc.value.code == "file_missing"


def test_metadata_extracted():
    book = load(path("资产负债表_202606_1.xls"))
    meta = book.metas[0]
    assert meta.entity == "示例市东湖区青松新型碳纤维制品厂"
    assert meta.tax_id == "92990000SAMPLE0001"
    assert meta.period == "2026-06-30"
    assert meta.entity_prefix == "核算单位："
    assert book.report_type == "资产负债表"


def test_report_type_ignores_month_suffix_in_filename():
    """现金流量表月报_*.xls -> sheet name is the clean report key (PLAN §1.3)."""
    assert load(path("现金流量表月报_202607_1.xls")).report_type == "现金流量表"
