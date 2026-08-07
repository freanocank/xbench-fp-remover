import sys
from pathlib import Path
from types import SimpleNamespace

import openpyxl
import pytest
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont

import remove_fp


def _make_xbench_like(path: Path, fp_comment: str = "") -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Xbench QA"
    ws["A1"] = "Exported QA Report"
    ws["A10"] = "Source"
    ws["B10"] = "Target"
    ws["C10"] = "Source Text"
    ws["D10"] = "Target Text"
    ws["E10"] = "Comments"
    ws["A11"] = "Numeric Mismatch"
    ws["A12"] = "Issue (1)"
    ws["C12"] = "HP +10"
    ws["D12"] = "HP +10"
    ws["E12"] = fp_comment
    ws["A13"] = "Issue (2)"
    ws["C13"] = "MP +5"
    ws["D13"] = "MP +5"
    ws["E13"] = ""
    wb.save(path)
    wb.close()


def test_process_files_removes_fp_rows_and_keeps_original(tmp_path: Path):
    ref = tmp_path / "ref.xlsx"
    inp = tmp_path / "input.xlsx"
    out = tmp_path / "input_cleaned.xlsx"
    _make_xbench_like(ref, "误报")
    _make_xbench_like(inp, "")

    stats = remove_fp.process_files(str(ref), str(inp), str(out))

    assert stats["fp_count"] == 1
    assert stats["deleted_rows"] == 1
    assert stats["data_deleted"] == 1
    assert stats["header_deleted"] == 0
    assert Path(stats["output_path"]) == out
    assert out.exists()

    original = openpyxl.load_workbook(inp)
    assert original.active.max_row == 13
    original.close()

    cleaned = openpyxl.load_workbook(out)
    values = [cleaned.active.cell(row=r, column=3).value for r in range(1, cleaned.active.max_row + 1)]
    cleaned.close()
    assert "HP +10" not in values
    assert "MP +5" in values


def test_process_files_preserves_rich_text_color_after_deleting_xlsx_rows(
    tmp_path: Path,
):
    ref = tmp_path / "ref.xlsx"
    inp = tmp_path / "input.xlsx"
    out = tmp_path / "input_cleaned.xlsx"
    _make_xbench_like(ref, "误报")
    _make_xbench_like(inp, "")

    wb = openpyxl.load_workbook(inp)
    ws = wb.active
    ws["D13"] = CellRichText(
        "MP +",
        TextBlock(InlineFont(color="FFFF0000"), "5"),
    )
    wb.save(inp)
    wb.close()

    remove_fp.process_files(str(ref), str(inp), str(out))

    cleaned = openpyxl.load_workbook(out, rich_text=True)
    value = cleaned.active["D12"].value
    cleaned.close()

    assert isinstance(value, CellRichText)
    assert str(value) == "MP +5"
    assert isinstance(value[1], TextBlock)
    assert value[1].font.color.rgb == "FFFF0000"


def test_process_files_removes_partial_output_when_delete_fails(tmp_path: Path, monkeypatch):
    ref = tmp_path / "ref.xlsx"
    inp = tmp_path / "input.xlsx"
    out = tmp_path / "input_cleaned.xlsx"
    _make_xbench_like(ref, "误报")
    _make_xbench_like(inp, "")

    def fail_delete(filepath, delete_set):
        raise PermissionError("locked")

    monkeypatch.setattr(remove_fp, "delete_rows_xlsx", fail_delete)

    try:
        remove_fp.process_files(str(ref), str(inp), str(out))
    except PermissionError:
        pass
    else:
        raise AssertionError("expected PermissionError")

    assert not out.exists()


# Output safety assumptions:
# 1. Output must not resolve to either source file.
# 2. Output extension must match the input workbook format.
# 3. A failed run must leave any existing output untouched.


@pytest.mark.parametrize("conflict", ["ref", "input"])
def test_process_files_rejects_output_path_conflicts_without_mutation(
    tmp_path: Path,
    conflict: str,
):
    ref = tmp_path / "ref.xlsx"
    inp = tmp_path / "input.xlsx"
    _make_xbench_like(ref, "误报")
    _make_xbench_like(inp, "")
    protected = ref if conflict == "ref" else inp
    before = protected.read_bytes()

    with pytest.raises(ValueError, match="输出路径"):
        remove_fp.process_files(str(ref), str(inp), str(protected))

    assert protected.read_bytes() == before


def test_process_files_rejects_output_extension_mismatch(tmp_path: Path):
    ref = tmp_path / "ref.xlsx"
    inp = tmp_path / "input.xlsx"
    out = tmp_path / "output.xls"
    _make_xbench_like(ref, "误报")
    _make_xbench_like(inp, "")

    with pytest.raises(ValueError, match="扩展名"):
        remove_fp.process_files(str(ref), str(inp), str(out))

    assert not out.exists()


def test_process_files_preserves_existing_output_when_delete_fails(
    tmp_path: Path,
    monkeypatch,
):
    ref = tmp_path / "ref.xlsx"
    inp = tmp_path / "input.xlsx"
    out = tmp_path / "input_cleaned.xlsx"
    _make_xbench_like(ref, "误报")
    _make_xbench_like(inp, "")
    existing = b"existing validated output"
    out.write_bytes(existing)

    def fail_delete(filepath, delete_set):
        raise PermissionError("locked")

    monkeypatch.setattr(remove_fp, "delete_rows_xlsx", fail_delete)

    with pytest.raises(PermissionError):
        remove_fp.process_files(str(ref), str(inp), str(out))

    assert out.read_bytes() == existing
    assert not list(tmp_path.glob(".input_cleaned.tmp-*.xlsx"))


def test_process_files_reports_staging_cleanup_failure(tmp_path: Path, monkeypatch):
    ref = tmp_path / "ref.xlsx"
    inp = tmp_path / "input.xlsx"
    out = tmp_path / "input_cleaned.xlsx"
    _make_xbench_like(ref, "误报")
    _make_xbench_like(inp, "")
    monkeypatch.setattr(
        remove_fp,
        "delete_rows_xlsx",
        lambda *args: (_ for _ in ()).throw(RuntimeError("delete failed")),
    )
    monkeypatch.setattr(
        remove_fp,
        "_remove_if_exists",
        lambda path: PermissionError("staging locked"),
    )

    with pytest.raises(RuntimeError, match="临时文件清理失败"):
        remove_fp.process_files(str(ref), str(inp), str(out))


def test_normalize_drag_path_removes_quotes_and_spaces():
    assert remove_fp.normalize_drag_path('  "C:\\Users\\me\\file.xls"  ') == "C:\\Users\\me\\file.xls"


def test_default_output_path_adds_cleaned_before_extension():
    assert remove_fp.default_output_path("C:\\QA\\report.xls").endswith("report_cleaned.xls")


def test_friendly_error_message_uses_plain_chinese():
    assert "文件不存在" in remove_fp.friendly_error_message(FileNotFoundError("missing"))
    assert "Excel/WPS COM" in remove_fp.friendly_error_message(
        remove_fp.ComEngineUnavailableError([])
    )
    assert "关闭文件" in remove_fp.friendly_error_message(PermissionError("denied"))


def test_process_files_removes_xls_output_when_validation_fails(tmp_path, monkeypatch):
    ref = tmp_path / "ref.xls"
    inp = tmp_path / "input.xls"
    out = tmp_path / "input_cleaned.xls"
    ref.write_bytes(b"ref")
    inp.write_bytes(b"input")

    sheets = [SimpleNamespace(nrows=13), SimpleNamespace(nrows=13)]

    class Book:
        def __init__(self, sheet):
            self.sheet = sheet

        def sheet_by_index(self, index):
            return self.sheet

        def release_resources(self):
            pass

    fake_xlrd = SimpleNamespace(open_workbook=lambda path: Book(sheets.pop(0)))
    monkeypatch.setitem(sys.modules, "xlrd", fake_xlrd)
    monkeypatch.setattr(
        remove_fp,
        "get_fp_triples_xlrd",
        lambda ws: {("HP +10", "HP +10", "Numeric Mismatch")},
    )
    monkeypatch.setattr(
        remove_fp,
        "classify_rows_xlrd",
        lambda ws: [
            (10, "header", "", "", "Numeric Mismatch"),
            (11, "data", "HP +10", "HP +10", "Numeric Mismatch"),
            (12, "data", "MP +5", "MP +5", "Numeric Mismatch"),
        ],
    )
    monkeypatch.setattr(
        remove_fp,
        "workbook_content_signature_xlrd",
        lambda wb: (("Xbench QA", tuple()),),
    )
    monkeypatch.setattr(remove_fp, "delete_rows_xls", lambda path, rows: None)

    def fail_validation(*args):
        raise remove_fp.OutputValidationError("mismatch")

    monkeypatch.setattr(remove_fp, "validate_xls_output", fail_validation)

    with pytest.raises(remove_fp.OutputValidationError):
        remove_fp.process_files(str(ref), str(inp), str(out))

    assert not out.exists()
