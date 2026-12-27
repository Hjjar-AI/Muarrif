import datetime as dt

import openpyxl
import pytest

import data_tools as D

KNOWN = ["الاسم الثلاثي", "الرقم الوطني", "الموبايل", "تاريخ الولادة", "مكان العمل (القسم )", "الفئة"]


def make_xlsx(path, rows, sheet="بيانات", extra_sheet=None):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    for r in rows:
        ws.append(r)
    if extra_sheet:
        ws2 = wb.create_sheet(extra_sheet[0])
        for r in extra_sheet[1]:
            ws2.append(r)
    wb.save(path)


def test_norm_unifies_arabic_spelling():
    assert D.norm("الكنيه") == D.norm("الكنية")
    assert D.norm("إسم  الأب") == D.norm("اسم الاب")
    assert D.norm("مكان العمل (القسم)") == D.norm("مكان العمل ( القسم )")


def test_match_headers_spelling_alias_duplicates():
    headers, notes = D.match_headers(
        ["الاسم الثلاثي", "الرقم الوطني", "الجوال", "الموبايل", "الرقم الوطني", "مكان العمل (القسم)"],
        KNOWN, {"الجوال": "الموبايل"}, fuzzy=True)
    assert "الرقم الوطني (2)" in headers
    assert "الموبايل (2)" in headers                    # alias + original -> second one renamed
    assert "مكان العمل (القسم )" in headers             # spelling variant matched
    kinds = {k for k, _, _ in notes}
    assert {"alias", "spelling", "duplicate"} <= kinds


def test_header_row_is_detected_below_title_lines(tmp_path):
    p = tmp_path / "f.xlsx"
    make_xlsx(p, [["قائمة العاملين 2026"], [], ["الاسم الثلاثي", "الرقم الوطني", "الموبايل"],
                  ["سامر", "12345678901", "0933111222"]])
    t = D.load_table(str(p), known=KNOWN)
    assert t["header_row"] == 3 and t["header_auto"]
    assert len(t["workers"]) == 1 and t["workers"][0]["الاسم الثلاثي"] == "سامر"


def test_manual_header_row(tmp_path):
    p = tmp_path / "f.xlsx"
    make_xlsx(p, [["x", "y"], ["الاسم الثلاثي", "الموبايل"], ["سامر", "0933"]])
    t = D.load_table(str(p), header_row=2, known=KNOWN)
    assert t["header_row"] == 2 and t["workers"][0]["الموبايل"] == "0933"


def test_csv_cp1256_semicolon_keeps_leading_zero(tmp_path):
    p = tmp_path / "t.csv"
    p.write_bytes("الاسم الثلاثي;الموبايل\nسامر;0933111222\n".encode("cp1256"))
    t = D.load_table(str(p), known=KNOWN)
    assert t["workers"][0]["الموبايل"] == "0933111222"


def test_dates_are_formatted_and_text_dates_normalized():
    assert D.fmt(dt.datetime(1990, 3, 5)) == "1990-03-05"
    workers = [{"تاريخ الولادة": "5/3/1985", "_row": 2}]
    D.normalize_dates(workers, ["تاريخ الولادة"])
    assert workers[0]["تاريخ الولادة"] == "1985-03-05"


@pytest.mark.parametrize("expr,op", [("الفئة=أولى", "equals"), ("الفئة=أولى|ثانية", "in"),
                                     ("الفئة!=أولى", "not_equals"), ("الفئة~أو", "contains"),
                                     ("الموبايل?", "not_empty"), ("الموبايل!?", "empty")])
def test_parse_filter_expr(expr, op):
    assert D.parse_filter_expr(expr)["op"] == op


def test_filters_and_sort_and_split():
    ws = [{"الفئة": "ثانية", "الاسم": "ب10"}, {"الفئة": "أولى", "الاسم": "ب2"}, {"الفئة": "أولى", "الاسم": ""}]
    kept = D.apply_filters(ws, [D.parse_filter_expr("الفئة=أولى")])
    assert len(kept) == 2
    order = D.sort_workers(ws, ["الاسم"])
    assert [w["الاسم"] for w in order] == ["ب2", "ب10", ""]          # natural order, empty last
    parts = D.split_groups(ws, "الفئة")
    assert set(parts) == {"ثانية", "أولى"}


def test_mask_and_safe_filename():
    assert D.mask_value("12345678901", 4) == "•••••••8901"
    assert D.mask_value("123", 9) == "•23"                       # at least one character is always hidden
    assert "/" not in D.safe_filename("a/b") and ":" not in D.safe_filename('قسم: "A"')


def test_report_finds_problems():
    ws = [{"الاسم الثلاثي": "أ", "الرقم الوطني": "12345678901", "الموبايل": "933111222", "تاريخ الولادة": "؟؟", "_row": 2},
          {"الاسم الثلاثي": "ب", "الرقم الوطني": "12345678901", "الموبايل": "0933111222", "تاريخ الولادة": "1990-01-01", "_row": 3},
          {"الاسم الثلاثي": "", "الاسم الاول": "", "الرقم الوطني": "123", "_row": 4}]
    info = {"sheet": "s", "header_row": 1, "header_auto": True, "notes": []}
    text, counts = D.build_report(info, ws, lambda w: w.get("الاسم الثلاثي", ""),
                                  ["الاسم الثلاثي", "الرقم الوطني", "الموبايل", "تاريخ الولادة"])
    assert counts["الرقم الوطني: قيم مكررة"] == 2
    assert counts["صفوف بلا اسم"] == 1
    assert "تواريخ غير مقروءة" in counts and counts["تواريخ غير مقروءة"] == 1
    assert "12345678901" not in text                         # IDs are masked in the report


def test_completeness_counts_only_required_fields():
    ws = [{"الموبايل": "1", "ملاحظات": ""}, {"الموبايل": "", "ملاحظات": "x"}]
    D.completeness(ws, ["الموبايل"])
    assert ws[0]["_pct"] == 100 and ws[1]["_pct"] == 0 and ws[1]["_missing"] == ["الموبايل"]


def test_option_lists_mapping_and_check(tmp_path):
    p = tmp_path / "f.xlsx"
    make_xlsx(p, [["الاسم الثلاثي", "الفئة", "حالة العامل الوظيفية"], ["أ", "الأولى", "على رأس عمله"],
                  ["ب", "أولى", "ندب"]],
              extra_sheet=("خيارات", [["الفئة", "الحالة"], ["أولى", "على رأس عمله"], ["ثانية", "ندب"]]))
    lists = D.load_option_lists(str(p))
    mapping, info = D.map_lists(lists, ["الاسم الثلاثي", "الفئة", "حالة العامل الوظيفية"],
                                {"الحالة": "حالة العامل الوظيفية"})
    assert mapping == {"الفئة": "الفئة", "الحالة": "حالة العامل الوظيفية"}
    t = D.load_table(str(p), known=KNOWN)
    checks = dict(D.check_option_values(t["workers"], mapping, lists, lambda w: w["الاسم الثلاثي"]))
    bad = [v for k, v in checks.items() if "الفئة" in k][0]
    assert len(bad) == 1 and "الأولى" in bad[0]


def test_missing_lists_sheet_returns_none(tmp_path):
    p = tmp_path / "f.xlsx"
    make_xlsx(p, [["الاسم الثلاثي"], ["أ"]])
    assert D.load_option_lists(str(p)) is None


def test_unsupported_file_type(tmp_path):
    with pytest.raises(ValueError):
        D.file_kind(tmp_path / "x.pdf")


def test_descending_sort_keeps_blank_primary_and_secondary_values_last():
    rows = [{"first": "A", "second": ""}, {"first": "", "second": "5"},
            {"first": "A", "second": "2"}, {"first": "A", "second": "10"},
            {"first": "B", "second": ""}]
    assert D.sort_workers(rows, ["first", "second"], desc=True) == [
        rows[4], rows[3], rows[2], rows[0], rows[1]
    ]


def test_workbook_review_reports_source_columns_and_formula_cells(tmp_path):
    from openpyxl.styles import PatternFill

    path = tmp_path / "review.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "العاملون"
    ws.append(["قائمة العاملين"])
    ws.append(["الاسم الثلاثي", "الموبايل", "المو\u200bبايل", "الرقم الوطني", "القسم"])
    ws["B2"].fill = ws["E2"].fill = PatternFill("solid", fgColor="36A674")
    ws.append(["عامل مثال", 933111222, "0933999888", 123456789, "=A3"])
    ws.append(["عامل مخفي", "0933999666", "", "00000000000", "المخبر"])
    ws.row_dimensions[4].hidden = True
    ws.auto_filter.ref = "A2:E4"
    ws.auto_filter.add_filter_column(4, ["المخبر"])
    wb.save(path)

    info = D.load_table(path, known=KNOWN)
    assert info["header_row"] == 2
    assert info["header_colors"] == {"الموبايل": "#36A674", "القسم": "#36A674"}
    assert info["hidden_workers"] == {4}
    assert info["excel_filter"]
    assert [option["column"] for option in info["header_sources"]["الموبايل"]] == ["B", "C"]
    assert info["workers"][0]["الموبايل (2)"] == "0933999888"
    text, _ = D.build_report(info, info["workers"], lambda worker: "", info["headers"])
    assert "C2" in text and "U+200B" in text
    assert "E3" in text and "معادلات بلا نتائج محفوظة" in text
    assert "B3" in text and "D3" in text and "الأصفار الأولى" in text


def test_invalid_xlsx_extension_and_read_limits(tmp_path, monkeypatch):
    import workbook_checks as checks

    wrong = tmp_path / "renamed.xlsx"
    wrong.write_text("Name,Department\nExample,Lab\n", encoding="utf-8")
    with pytest.raises(ValueError, match="امتداده لا يطابق"):
        D.sheet_names(wrong)

    ordinary = tmp_path / "source.xlsx"
    make_xlsx(ordinary, [["الاسم الثلاثي", "موبايل"], ["عامل مثال", "123"]])
    monkeypatch.setattr(checks, "MAX_ROWS", 1)
    with pytest.raises(ValueError, match="حجم الورقة"):
        D.load_table(ordinary)


def test_cancelled_read_never_returns_partial_table(tmp_path):
    from workbook_checks import LoadCancelled

    path = tmp_path / "source.csv"
    path.write_text("Name,Department\nFirst,Lab\nSecond,Lab\n", encoding="utf-8")
    checks = iter((False, False, False, True))
    with pytest.raises(LoadCancelled):
        D.load_table(path, cancelled=lambda: next(checks))


def test_xlsx_limits_ignore_trailing_excel_formatting(tmp_path):
    from openpyxl.styles import PatternFill

    path = tmp_path / "formatted_sheet.xlsx"
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.append(["الاسم الثلاثي", "الموبايل"])
    sheet.append(["عامل مثال", "0933111222"])
    fill = PatternFill("solid", fgColor="92D050")
    sheet["XFD2"].fill = fill
    sheet["Z500000"].fill = fill
    workbook.save(path)

    table = D.load_table(path, known=KNOWN)
    assert len(table["workers"]) == 1
    assert table["workers"][0]["الموبايل"] == "0933111222"


def test_xlsx_allows_wide_data_without_counting_a_global_rectangle(tmp_path, monkeypatch):
    import workbook_checks

    path = tmp_path / "wide.xlsx"
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.append(["الاسم الثلاثي", "الموبايل"])
    sheet.cell(1, 300, "القسم")
    sheet.append(["عامل مثال", "0933111222"])
    sheet.append(["عامل آخر", "0933111555"])
    workbook.save(path)

    monkeypatch.setattr(workbook_checks, "MAX_CELLS", 304)
    table = D.load_table(path, known=KNOWN)
    assert table["headers"] == ["الاسم الثلاثي", "الموبايل", "القسم"]
    assert len(table["workers"]) == 2

    monkeypatch.setattr(workbook_checks, "MAX_CELLS", 303)
    with pytest.raises(ValueError, match="304.*303"):
        D.load_table(path, known=KNOWN)


@pytest.mark.parametrize("expression,expected", [
    ("القسم=اداره", [2]),
    ("القسم!=إدارة", [3, 4, 5]),
    ("القسم~قسم", [3, 4]),
    ("القسم!~قسم", [2, 5]),
    ("القسم^=قسم ١", [4]),
    ("القسم=إدارة|قسم 2", [2, 3]),
    ("القسم!?", [5]),
    ("القسم?", [2, 3, 4]),
])
def test_filters_match_normalized_text_and_distinguish_blank_values(expression, expected):
    workers = [{"_row": number, "القسم": value} for number, value in
               enumerate(("إدارة", "قسم 2", "قسم ١٠", ""), start=2)]
    filtered = D.apply_filters(workers, [D.parse_filter_expr(expression)])
    assert [worker["_row"] for worker in filtered] == expected


def test_report_limits_printed_examples_without_losing_total_count():
    info = {"sheet": "بيانات", "header_row": 1, "header_auto": True, "notes": []}
    workers = [{"_row": row} for row in range(2, 205)]
    report, counts = D.build_report(info, workers, lambda worker: "", [])
    assert counts["صفوف بلا اسم"] == 203
    assert "صف 201" in report and "صف 202" not in report
    assert "3 أخرى" in report
