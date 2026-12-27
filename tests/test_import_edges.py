"""Portable workbook fixtures for irregular Excel and text imports."""
from pathlib import Path
import sys
from xml.etree import ElementTree
from zipfile import ZipFile

import openpyxl
import pytest

import data_tools as data
import make_profiles as profiles
import workbook_checks as checks


def workbook(path, rows):
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.title = "قائمة العاملين 2"
    for row in rows:
        sheet.append(row)
    book.save(path)
    return path


@pytest.mark.parametrize("filename,delimiter,encoding", [
    ("قائمة العاملين.CSV", ",", "utf-8-sig"),
    ("قائمة العاملين.TSV", "\t", "utf-8"),
    ("قائمة العاملين.txt", "|", "utf-8"),
])
def test_text_import_keeps_bom_quoted_delimiters_and_embedded_newlines(tmp_path, filename, delimiter, encoding):
    path = tmp_path / filename
    path.write_text(
        f"الاسم الثلاثي{delimiter}الموبايل{delimiter}ملاحظات\n"
        f'عامل مثال{delimiter}00123{delimiter}"أول{delimiter}سطر\nثاني سطر"\n',
        encoding=encoding,
    )

    info = profiles.inspect_file(path)
    assert info["sheet"] == path.stem
    assert info["headers"] == ["الاسم الثلاثي", "الموبايل", "ملاحظات"]
    assert info["workers"][0]["الموبايل"] == "00123"
    assert info["workers"][0]["ملاحظات"].splitlines() == [f"أول{delimiter}سطر", "ثاني سطر"]


def test_strict_sheet_names_apply_to_a_csv(tmp_path):
    path = tmp_path / "عاملون.csv"
    path.write_text("الاسم الثلاثي,القسم\nعامل مثال,المخبر\n", encoding="utf-8")
    assert profiles.inspect_file(path, {"sheet": "اسم قديم"})["sheet"] == "عاملون"
    with pytest.raises(ValueError, match="الورقة غير موجودة"):
        profiles.inspect_file(path, {"sheet": "اسم قديم", "strict_sheet": True})


@pytest.mark.parametrize("limit,cap,message", [
    ("MAX_FILE_BYTES", 1, "حجم الملف"),
    ("MAX_ARCHIVE_BYTES", 1, "حجم محتويات المصنف"),
    ("MAX_ARCHIVE_MEMBERS", 1, "حجم محتويات المصنف"),
])
def test_real_xlsx_is_rejected_when_a_size_budget_is_too_small(tmp_path, monkeypatch, limit, cap, message):
    path = workbook(tmp_path / "بيانات.xlsx", [["الاسم الثلاثي", "الموبايل"], ["عامل مثال", "0123"]])
    monkeypatch.setattr(checks, limit, cap)
    with pytest.raises(ValueError, match=message):
        data.sheet_names(path)


def test_xlsx_extension_on_an_unrelated_zip_is_rejected(tmp_path):
    path = tmp_path / "renamed.xlsx"
    with ZipFile(path, "w") as archive:
        archive.writestr("readme.txt", "This is an ordinary ZIP archive.")
    with pytest.raises(ValueError, match="محتويات الملف ليست مصنف"):
        data.sheet_names(path)


def test_workbook_handles_are_released_after_reading(tmp_path):
    path = workbook(tmp_path / "المصدر.xlsx", [["الاسم الثلاثي", "الموبايل"], ["عامل مثال", "00001"]])
    info = profiles.inspect_file(path)
    assert info["workers"][0]["الموبايل"] == "00001"
    renamed = path.with_name("بعد القراءة.xlsx")
    path.rename(renamed)
    assert data.sheet_names(renamed) == ["قائمة العاملين 2"]


def test_cached_zero_and_explicit_empty_formula_are_distinct_from_missing_cache(tmp_path):
    source = workbook(
        tmp_path / "base.xlsx",
        [["الاسم الثلاثي", "الصفر", "فارغ", "مجهول"], ["عامل مثال", "=1-1", '=""', "=1+2"]],
    )
    cached = tmp_path / "with_cached_values.xlsx"
    with ZipFile(source) as original, ZipFile(cached, "w") as rebuilt:
        for member in original.infolist():
            contents = original.read(member.filename)
            if member.filename == "xl/worksheets/sheet1.xml":
                tree = ElementTree.fromstring(contents)
                zero = tree.find(f".//{checks.MAIN}c[@r='B2']")
                zero.find(checks.MAIN + "v").text = "0"
                blank = tree.find(f".//{checks.MAIN}c[@r='C2']")
                blank.set("t", "str")
                contents = ElementTree.tostring(tree, encoding="utf-8")
            rebuilt.writestr(member, contents)

    info = profiles.inspect_file(cached)
    assert info["workers"][0]["الصفر"] == "0"
    assert info["workers"][0]["فارغ"] == ""
    assert info["missing_formula_count"] == 1
    issues = [line for lines in info["issues"].values() for line in lines]
    assert len(issues) == 1 and "D2" in issues[0]


def test_sparse_rows_preserve_excel_line_numbers_and_false_as_a_value(tmp_path):
    path = tmp_path / "wide sparse.xlsx"
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.append(["الاسم الثلاثي", "حالة"])
    sheet.cell(8, 1, "عامل مثال")
    sheet.cell(8, 2, False)
    sheet.row_dimensions[8].hidden = True
    sheet.cell(21, 1, "عامل آخر")
    book.save(path)

    info = profiles.inspect_file(path)
    assert [worker["_row"] for worker in info["workers"]] == [8, 21]
    assert info["workers"][0]["حالة"] == "لا"
    assert info["hidden_workers"] == {8}


def test_only_header_can_be_read_but_explicit_header_outside_data_is_rejected(tmp_path):
    path = workbook(tmp_path / "header_only.xlsx", [["الاسم الثلاثي", "الموبايل"]])
    info = profiles.inspect_file(path)
    assert info["headers"] == ["الاسم الثلاثي", "الموبايل"]
    assert info["workers"] == []
    with pytest.raises(ValueError, match="الصف 2"):
        profiles.inspect_file(path, {"header_row": 2})


def test_color_styles_on_headers_resolve_theme_and_indexed_colors(tmp_path):
    from openpyxl.styles import Color, PatternFill

    path = tmp_path / "design headers.xlsx"
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.append(["الاسم الثلاثي", "لون الفهرس", "لون النسق", "تنسيق غير مصمت"])
    sheet.append(["عامل مثال", "أ", "ب", "ج"])
    sheet["B1"].fill = PatternFill(patternType="solid", fgColor=Color(indexed=10))
    sheet["C1"].fill = PatternFill(patternType="solid", fgColor=Color(theme=4))
    sheet["D1"].fill = PatternFill(patternType="darkGrid", fgColor="FFFF0000")
    book.save(path)
    assert profiles.inspect_file(path)["header_colors"] == {
        "لون الفهرس": "#FF0000", "لون النسق": "#4F81BD",
    }


def test_legacy_xls_keeps_arabic_dates_zeroes_hidden_rows_and_header_colors():
    source = Path(__file__).with_name("fixtures") / "synthetic_legacy.xls"
    assert data.sheet_names(source) == ["عينة قديمة"]
    info = profiles.inspect_file(source, {"sheet": "عينة قديمة", "strict_sheet": True})
    assert info["workers"][0]["الموبايل"] == "00123"
    assert info["workers"][0]["تاريخ الولادة"] == "2000-02-29"
    assert [worker["نشط"] for worker in info["workers"]] == ["نعم", "لا"]
    assert info["hidden_workers"] == {3}
    assert info["header_colors"] == {"الموبايل": "#CCFFCC", "تاريخ الولادة": "#CCFFCC"}


def test_missing_xls_dependency_gives_an_actionable_error(monkeypatch):
    source = Path(__file__).with_name("fixtures") / "synthetic_legacy.xls"
    monkeypatch.setitem(sys.modules, "xlrd", None)
    with pytest.raises(RuntimeError, match="pip install xlrd"):
        data.sheet_names(source)
