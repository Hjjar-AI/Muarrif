"""Portable integration tests for exporting, settings and the command line."""
import json
import os
from pathlib import Path
import subprocess
import sys

import openpyxl
import pytest

pytest.importorskip("fpdf")
pypdf = pytest.importorskip("pypdf")

import make_profiles as mp


def small_workbook(path, count=2):
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.title = "بيانات العاملين"
    sheet.append(["الاسم الثلاثي", "مكان العمل (القسم )", "الموبايل"])
    for row in range(count):
        sheet.append([f"عامل {row + 1}", "المخبر", f"{row + 1:05d}"])
    book.save(path)
    return path


def test_settings_round_trip_excludes_password_and_preview_state(tmp_path):
    path = tmp_path / "خيارات.json"
    settings = dict(mp.DEFAULTS, sheet="قائمة الموظفين", page_size="A4", pdf_password="test-only",
                    limit_rows=1, presets={"تجريبي": {"groups": [], "one_page": True}})
    mp.save_settings(settings, path)

    saved = json.loads(path.read_text(encoding="utf-8"))
    reloaded = mp.load_settings(path)
    assert set(saved).isdisjoint({"pdf_password", "limit_rows"})
    assert reloaded["pdf_password"] == "" and reloaded["limit_rows"] == 0
    assert reloaded["sheet"] == settings["sheet"] and reloaded["presets"] == settings["presets"]
    assert reloaded["page_size"] == "A4"


@pytest.mark.parametrize("contents", ['{"page_size": "A4",', '[["page_size", "A4"], 3]'])
def test_bad_settings_never_partially_override_defaults(tmp_path, contents):
    path = tmp_path / "settings.json"
    path.write_text(contents, encoding="utf-8")
    assert mp.load_settings(path) == mp.DEFAULTS


@pytest.mark.parametrize("contents", ["[]", '{"layout": []}', "null"])
def test_layout_rejects_non_object_payload(tmp_path, contents):
    path = tmp_path / "layout.json"
    path.write_text(contents, encoding="utf-8")
    with pytest.raises(ValueError, match="JSON"):
        mp.read_layout_file(path)


def test_existing_pdf_survives_write_failure_and_temporary_file_is_removed(tmp_path, monkeypatch):
    file = small_workbook(tmp_path / "workers.xlsx")
    target = tmp_path / "existing.pdf"
    target.write_bytes(b"previous output")
    written = []

    def interrupted_write(self, path):
        written.append(Path(path))
        Path(path).write_bytes(b"partial output")
        raise OSError("test interrupted write")

    monkeypatch.setattr(mp.ProfilePDF, "output", interrupted_write)
    with pytest.raises(OSError, match="interrupted write"):
        mp.run(file, target, {"check_report": False}, log=lambda message: None)
    assert len(written) == 1 and written[0] != target
    assert not written[0].exists()
    assert target.read_bytes() == b"previous output"


def test_output_names_remain_distinct_on_case_insensitive_filesystems(tmp_path):
    base = tmp_path / "النتيجة.pdf"
    existing = tmp_path / "النتيجة_Lab.pdf"
    existing.write_bytes(b"prior output")

    planned = mp.output_paths(base, {"Lab": [], "lab": [], "Lab:West": [], "Lab/West": []}, lambda _: "keep")
    names = [Path(path).name.casefold() for path in planned]
    assert len(names) == len(set(names)) == 4
    assert existing.name.casefold() not in names
    assert existing.read_bytes() == b"prior output"


def test_cancelling_export_review_does_not_replace_pdf_or_write_report(tmp_path):
    path = small_workbook(tmp_path / "input.xlsx")
    target = tmp_path / "existing.pdf"
    target.write_bytes(b"previous output")
    result = mp.run(path, target, {"check_report": True},
                    resolve_conflicts=lambda paths: "replace", confirm_export=lambda review: False,
                    log=lambda message: None)
    assert result["cancelled"]
    assert target.read_bytes() == b"previous output"
    assert not (tmp_path / "existing_check.txt").exists()


def test_index_links_reach_worker_pages_even_when_the_index_spans_three_pages(tmp_path):
    path = small_workbook(tmp_path / "workers.xlsx", count=9)
    css = tmp_path / "index.css"
    css.write_text(".index{columns:1; row-height:60mm;}", encoding="utf-8")
    out = tmp_path / "multi_index.pdf"
    mp.run(path, out, {"css": str(css), "page_size": "A5", "check_report": False}, log=lambda message: None)
    pdf = pypdf.PdfReader(out)
    profiles = [pdf.get_destination_page_number(item) for item in pdf.outline]
    assert len(profiles) == 9
    assert profiles[0] >= 3
    targets = [
        pdf.get_page_number(annotation.get_object()["/Dest"][0].get_object())
        for page in pdf.pages[:profiles[0]] for annotation in page.get("/Annots", [])
    ]
    assert targets == profiles
    for index in profiles:
        links = pdf.pages[index]["/Annots"]
        assert links[0].get_object()["/Dest"][0].idnum == pdf.pages[0].indirect_reference.idnum


def run_cli(tmp_path, source, *args):
    return subprocess.run(
        [sys.executable, str(mp.APP_DIR / "make_profiles.py"), str(source),
         "--settings", str(tmp_path / "empty settings.json"), *args],
        cwd=tmp_path, env=dict(os.environ, PYTHONIOENCODING="utf-8"), capture_output=True,
        encoding="utf-8", timeout=30,
    )


def test_cli_accepts_unicode_paths_and_filters_a4_export(tmp_path):
    source = small_workbook(tmp_path / "جدول فيه مسافات.xlsx")
    output = tmp_path / "ملفات العاملين.pdf"
    result = run_cli(tmp_path, source, "--page-size", "A4", "--filter", "الموبايل=00002",
                     "--no-report", "-o", str(output))
    assert result.returncode == 0, result.stderr
    pdf = pypdf.PdfReader(output)
    assert len(pdf.outline) == 1
    assert "عامل" in pdf.outline[0].title and "2" in pdf.outline[0].title
    assert float(pdf.pages[0].mediabox.width) * 25.4 / 72 == pytest.approx(210, abs=0.02)


def test_cli_invalid_filter_fails_cleanly_without_creating_outputs(tmp_path):
    source = small_workbook(tmp_path / "input.xlsx")
    result = run_cli(tmp_path, source, "--filter", "فلتر بلا عامل مقارنة")
    assert result.returncode != 0
    assert "صيغة الفلتر" in result.stderr
    assert "Traceback" not in result.stderr
    assert not list(tmp_path.glob("*.pdf")) and not list(tmp_path.glob("*_check.txt"))


def test_pdf_layout_deduplicates_fields_within_and_between_groups():
    headers = [mp.NAME_COL, "موبايل", "قسم", "حقل جديد", "خاص"]
    config = {"groups": [{"title": "أ", "fields": ["موبايل", "موبايل", "قسم"]},
                         {"title": "ب", "fields": ["موبايل", "محذوف"]}],
              "hidden": ["خاص"]}
    assert mp.resolve_sections(headers, config) == [
        ("أ", ["موبايل", "قسم"]), (mp.OTHER_TITLE, ["حقل جديد"]),
    ]


def test_cli_check_only_reports_header_only_sheet_without_exporting(tmp_path):
    source = tmp_path / "empty workers.csv"
    source.write_text("الاسم الثلاثي,القسم\n", encoding="utf-8")
    target = tmp_path / "check.pdf"
    result = run_cli(tmp_path, source, "--check-only", "-o", str(target))
    assert result.returncode == 0, result.stderr
    assert not target.exists()
    assert "عدد الصفوف: 0" in (tmp_path / "check_check.txt").read_text(encoding="utf-8")


def test_cli_merges_flags_with_saved_settings_without_saving_the_password(tmp_path, monkeypatch):
    settings = tmp_path / "settings.json"
    settings.write_text(json.dumps({"page_size": "A5", "sheet": "قديم", "list": ["keep"]}),
                        encoding="utf-8")
    captured = []
    monkeypatch.setattr(mp, "run", lambda source, output, config: captured.append((source, output, config)))
    monkeypatch.setattr(sys, "argv", [
        "make_profiles.py", "مصدر.xlsx", "--settings", str(settings), "--output", "نتيجة.pdf",
        "--sheet", "العاملون", "--css", "خيار.css", "--page-size", "A4", "--font", "custom.ttf",
        "--bold-font", "bold.ttf", "--fields", "القسم,الموبايل", "--columns", "2",
        "--value-size", "15", "--label-size", "11", "--hide-empty", "--header-row", "3",
        "--alias", "الهاتف=الموبايل", "--sort-by", "القسم", "الموبايل", "--desc",
        "--filter", "القسم=المخبر|الإدارة", "--split-by", "القسم", "--exclude-hidden",
        "--group-by-header-color", "--source-column", "الموبايل=c", "--mask", "الموبايل=3",
        "--mask-char", "#", "--password", "test-only", "--no-copy", "--no-print", "--no-report",
        "--preset", "أ", "--layout", "layout.json", "--label", "القسم=الفريق",
        "--one-page", "--summary", "--summary-fields", "القسم", "--required", "الموبايل",
        "--lists-sheet", "خيارات القسم", "--no-lists-check",
    ])
    monkeypatch.setitem(mp.DEFAULTS, "aliases", {})
    mp.main()

    source, output, config = captured[0]
    assert (source, output) == ("مصدر.xlsx", "نتيجة.pdf")
    assert config["list"] == ["keep"]
    assert {key: config[key] for key in ["sheet", "strict_sheet", "css", "page_size", "font", "bold_font",
                                       "fields", "columns", "value_size", "label_size", "hide_empty", "header_row"]} == {
        "sheet": "العاملون", "strict_sheet": True, "css": "خيار.css", "page_size": "A4",
        "font": "custom.ttf", "bold_font": "bold.ttf", "fields": ["القسم", "الموبايل"],
        "columns": 2, "value_size": 15, "label_size": 11, "hide_empty": True, "header_row": 3,
    }
    assert config["aliases"] == {"الهاتف": "الموبايل"} and config["labels"] == {"القسم": "الفريق"}
    assert config["sort_desc"] and config["sort_by"] == ["القسم", "الموبايل"]
    assert config["filters"] == [{"field": "القسم", "op": "in", "value": "المخبر|الإدارة"}]
    assert config["split_by"] == "القسم" and not config["include_hidden_rows"] and config["group_by_header_color"]
    assert config["source_columns"] == {"الموبايل": "C"} and config["mask"] == {"الموبايل": 3}
    assert config["mask_char"] == "#" and config["pdf_password"] == "test-only"
    assert config["pdf_no_copy"] and config["pdf_no_print"] and not config["check_report"]
    assert config["preset"] == "أ" and config["layout_file"] == "layout.json"
    assert config["one_page"] and config["summary"] and config["summary_fields"] == ["القسم"]
    assert config["required"] == ["الموبايل"] and config["lists_sheet"] == "خيارات القسم"
    assert not config["check_lists"] and "test-only" not in settings.read_text(encoding="utf-8")


def test_cli_list_fields_prints_arabic_headings_without_generating_a_pdf(tmp_path, monkeypatch, capsys):
    source = small_workbook(tmp_path / "العاملون.xlsx")
    monkeypatch.setattr(sys, "argv", ["make_profiles.py", str(source),
                                     "--settings", str(tmp_path / "settings.json"), "--list-fields"])
    mp.main()
    printed = capsys.readouterr().out
    assert "الموبايل" in printed and "مكان العمل" in printed
    assert not list(tmp_path.glob("*.pdf"))


def test_filtered_pdf_has_a_separate_full_sheet_report(tmp_path):
    source = tmp_path / "all_workers.xlsx"
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.append(["الاسم الثلاثي", "مكان العمل (القسم )", "الرقم الوطني"])
    sheet.append(["عامل ظاهر", "المخبر", "00000000001"])
    sheet.append(["عامل مخفي", "مكتب", "00000000001"])
    sheet.row_dimensions[3].hidden = True
    book.save(source)
    result = mp.run(source, tmp_path / "workers.pdf", {
        "include_hidden_rows": False,
        "filters": [{"field": "مكان العمل (القسم )", "op": "equals", "value": "المخبر"}],
    }, log=lambda message: None)
    report = Path(result["report"]).read_text(encoding="utf-8")
    assert "عامل مخفي" in report and "00000000001" not in report
    assert result["counts"]["الرقم الوطني: قيم مكررة"] == 2
    pdf = pypdf.PdfReader(result["files"][0])
    assert len(pdf.outline) == 1
    assert "ظاهر" in pdf.outline[0].title


def test_damascus_editorial_is_default_and_classic_blue_can_still_be_selected():
    default_css = mp.resolve_css({})
    assert Path(default_css).name == "00-damascus-editorial.css"
    assert mp.Style.load(default_css).text("@page", "watermark", "") == "syrian-eagle"
    classic = str(mp.APP_DIR / "styles" / "classic-blue.css")
    assert mp.resolve_css({"css": classic}) == classic
    assert mp.Style.load(classic).color(".header", "background") == (31, 78, 121)
