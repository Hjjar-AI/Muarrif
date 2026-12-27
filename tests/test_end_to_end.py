from pathlib import Path
import unicodedata

import openpyxl
import pytest

pytest.importorskip("fpdf")
pytest.importorskip("uharfbuzz")
pypdf = pytest.importorskip("pypdf")

import make_profiles as mp  # noqa: E402


@pytest.fixture()
def staff(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "حالي"
    ws.append(["الاسم الثلاثي", "الاسم الاول", "اسم الاب", "الكنية", "الرقم الوطني", "الموبايل",
               "مكان العمل (القسم )", "الفئة", "ملاحظات"])
    for i in range(7):
        ws.append([f"عامل {i}", "عامل", "أب", str(i), str(12345678900 + i), f"09331112{i}2",
                   "المخبر" if i % 2 else "الإدارة", "أولى", "ملاحظة " * 30 if i == 0 else ""])
    p = tmp_path / "staff.xlsx"
    wb.save(p)
    return str(p)


def cfg(**kw):
    return dict(mp.DEFAULTS, check_report=False, **kw)


def test_pdf_has_index_bookmarks_and_links(staff, tmp_path):
    out = tmp_path / "o.pdf"
    mp.run(staff, str(out), cfg(), log=lambda m: None)
    r = pypdf.PdfReader(str(out))
    assert len(r.outline) == 7
    assert len(r.pages[0].get("/Annots", [])) >= 7                    # index links
    assert len(r.pages) >= 1 + 7                                      # index + >=1 page/worker
    assert "فهرس" in (r.pages[0].extract_text() or "")                # page 1 is the index itself
                                                                  # (regression: old fpdf2 drew worker 1 over it)


def test_configured_name_is_used_in_profiles_and_index(tmp_path):
    source = tmp_path / "names.csv"
    source.write_text("الاسم الثلاثي,الاسم الاول,اسم الاب,الكنية,Display name,القسم\n"
                      "اسم قديم,,,,Display One,مكتب\n"
                      ",هند,علي,حسن,,مكتب\n"
                      ",,,,Display Three,مكتب\n"
                      ",,,,,مكتب\n", encoding="utf-8")
    output = tmp_path / "names.pdf"
    result = mp.run(source, output, {"profile_name_column": "Display name", "header_row": 1},
                    log=lambda _: None)
    pdf = pypdf.PdfReader(output)
    names = [entry.title for entry in pdf.outline]
    assert names == ["Display One", "هند علي حسن", "Display Three", "(بدون اسم - صف 5)"]
    assert "Display One" in pdf.pages[0].extract_text()
    assert "Display One" in pdf.pages[pdf.get_destination_page_number(pdf.outline[0])].extract_text()
    assert result["counts"]["صفوف بلا اسم"] == 1


@pytest.mark.parametrize("columns, inherited_count", [(None, 4), (3, 3), (6, 6)])
def test_a5_profile_uses_design_general_and_group_column_counts(tmp_path, columns, inherited_count):
    general = [f"G{i}" for i in range(1, 7)]
    override = [f"O{i}" for i in range(1, 7)]
    fields = general + override
    workbook = openpyxl.Workbook()
    workbook.active.append(["الاسم الثلاثي", *fields])
    workbook.active.append(["عامل مثال", *fields])
    source = tmp_path / "staff.xlsx"
    workbook.save(source)
    style = tmp_path / "design.css"
    style.write_text(".profile { columns: 4; }", encoding="utf-8")
    output = tmp_path / "profile.pdf"
    groups = [
        {"title": "عام", "fields": general},
        {"title": "خاص", "fields": override, "columns": 5},
    ]
    mp.run(source, output, cfg(page_size="A5", css=str(style), columns=columns, groups=groups,
                               label_size=9, value_size=11), log=lambda _: None)
    pdf = pypdf.PdfReader(output)
    profile = pdf.pages[pdf.get_destination_page_number(pdf.outline[0])]
    positions = {}

    def collect(text, _cm, tm, _font, size):
        if size == 11 and text.strip() in fields:
            positions[text.strip()] = tm[4:6]

    profile.extract_text(visitor_text=collect)
    assert set(positions) == set(fields)
    for group, count in ((general, inherited_count), (override, 5)):
        first_row_y = positions[group[0]][1]
        first_row = [positions[field] for field in group if positions[field][1] == first_row_y]
        assert len(first_row) == len({x for x, _ in first_row}) == count


@pytest.mark.parametrize("value_size", [15, 10, 7])
def test_a5_narrow_columns_fit_field_titles_and_scale_their_values(tmp_path, value_size):
    source = tmp_path / "staff.csv"
    source.write_text("الاسم الثلاثي,Department,Unit,Long description for a field\n"
                      "عامل مثال,ABC,XYZ,DEF\n", encoding="utf-8")
    output = tmp_path / "profile.pdf"
    mp.run(source, output, cfg(page_size="A5", columns=6, header_row=1, value_size=value_size),
           log=lambda _: None)
    pdf = pypdf.PdfReader(output)
    profile = pdf.pages[pdf.get_destination_page_number(pdf.outline[0])]
    sizes = {}

    def collect(text, _cm, _tm, _font, size):
        sizes[text.strip()] = size

    profile.extract_text(visitor_text=collect)
    assert 8 <= sizes["Department"] < 11
    assert sizes["Unit"] == 11
    expected_size = max(min(9, value_size), value_size * sizes["Department"] / 11)
    assert sizes["ABC"] == pytest.approx(expected_size, abs=0.01)
    assert sizes["XYZ"] == value_size
    assert min(9, value_size) <= sizes["DEF"] <= sizes["ABC"]
    assert "Long description for a field" in " ".join(profile.extract_text().split())


def test_split_filter_sort(staff, tmp_path):
    res = mp.run(staff, str(tmp_path / "o.pdf"),
                 cfg(split_by="مكان العمل (القسم )", sort_by=["الاسم الثلاثي"], sort_desc=True,
                     filters=[{"field": "الفئة", "op": "equals", "value": "أولى"}]),
                 log=lambda m: None)
    assert len(res["files"]) == 2


def test_per_worker_exports_named_profiles_without_an_index(tmp_path):
    source = tmp_path / "staff.csv"
    source.write_text("الاسم الثلاثي,اسم العرض,القسم,ملاحظات\n"
                      "اسم أول,أحمد/علي,القسم أ,First record\n"
                      "اسم ثان,أحمد/علي,القسم أ,Second record\n"
                      "اسم ثالث,,القسم أ,Third record\n"
                      "اسم رابع,خالد,القسم ب,Filtered record\n", encoding="utf-8")
    folder = tmp_path / "profiles"
    folder.mkdir()
    existing = folder / "أحمد_علي - الملف الشخصي.pdf"
    existing.write_bytes(b"existing document")
    res = mp.run(source, folder, cfg(
        header_row=1, export_per_worker=True, profile_name_column="اسم العرض", one_page=True,
        split_by="القسم", summary=True,
        filters=[{"field": "القسم", "op": "equals", "value": "القسم أ"}],
    ), log=lambda _: None)
    assert res["folder"] == str(folder)
    assert existing.read_bytes() == b"existing document"
    assert len(set(res["files"])) == 3
    names = [Path(path).name for path in res["files"]]
    assert all(name.startswith("أحمد_علي - الملف الشخصي_") for name in names[:2])
    assert names[2] == "اسم ثالث - الملف الشخصي.pdf"
    for path, name, note in zip(res["files"], ["أحمد/علي", "أحمد/علي", "اسم ثالث"],
                                ["First record", "Second record", "Third record"]):
        pdf = pypdf.PdfReader(path)
        assert len(pdf.pages) == 1
        assert pdf.outline[0].title == name
        assert not pdf.pages[0].get("/Annots")
        assert note in pdf.pages[0].extract_text()


def test_password_masking_and_summary(staff, tmp_path):
    pytest.importorskip("cryptography")
    out = tmp_path / "o.pdf"
    mp.run(staff, str(out), cfg(pdf_password="pw", mask={"الرقم الوطني": 4}, summary=True,
                                required=["الموبايل"]), log=lambda m: None)
    r = pypdf.PdfReader(str(out))
    assert r.is_encrypted and r.decrypt("pw")
    text = "".join(p.extract_text() for p in r.pages)
    assert "12345678900" not in text and "8900" in text


def test_one_page_mode_and_progress(staff, tmp_path):
    seen = []
    out = tmp_path / "o.pdf"
    mp.run(staff, str(out), cfg(one_page=True), log=lambda m: None, progress=lambda d, t: seen.append((d, t)))
    assert len(pypdf.PdfReader(str(out)).pages) == 1 + 7              # index + one page each
    assert seen[-1] == (7, 7)


@pytest.mark.parametrize("count", [12, 30])
def test_one_page_mode_tightens_spacing_before_shrinking_type(tmp_path, count):
    fields = [f"Field {i:02}" for i in range(count)]
    source = tmp_path / "dense.csv"
    source.write_text("الاسم الثلاثي," + ",".join(fields) + "\n"
                      + "عامل," + ",".join(f"Value {i:02}" for i in range(count)) + "\n",
                      encoding="utf-8")
    out = tmp_path / "dense.pdf"
    mp.run(source, out, cfg(one_page=True, columns=1), log=lambda message: None)
    pdf = pypdf.PdfReader(out)
    assert len(pdf.pages) == 2  # index and exactly one profile page
    values = {}

    def collect(text, _cm, _tm, _font, size):
        if text.strip().startswith("Value "):
            values[text.strip()] = size

    for page in pdf.pages[1:]:
        page.extract_text(visitor_text=collect)
    assert set(values) == {f"Value {i:02}" for i in range(count)}
    if count == 12:
        assert set(values.values()) == {15.0}
    else:
        assert 6.75 <= min(values.values()) < 11.25


def test_one_page_mode_keeps_all_lines_in_a_very_dense_profile(tmp_path):
    source = tmp_path / "long.csv"
    records = [f"Record {i:03d}" for i in range(200)]
    source.write_text('الاسم الثلاثي,ملاحظات\nعامل مثال,"' + "\n".join(records)
                      + '"\n', encoding="utf-8")
    output = tmp_path / "long.pdf"
    mp.run(source, output, cfg(one_page=True), log=lambda _: None)
    pdf = pypdf.PdfReader(output)
    assert len(pdf.pages) == 2
    text = " ".join(pdf.pages[1].extract_text().split())
    assert all(record in text for record in records)


def test_layout_overlay_with_group_options(staff, tmp_path):
    layout = {"groups": [{"title": "أ", "fields": ["الاسم الاول", "الكنية"], "columns": 2, "color": "#7a1f3d"}],
              "hidden": ["ملاحظات"], "labels": {"الاسم الاول": "الاسم"}}
    res = mp.run(staff, str(tmp_path / "o.pdf"), cfg(presets={"p": layout}, preset="p"), log=lambda m: None)
    assert res["files"]
    with pytest.raises(ValueError):
        mp.run(staff, str(tmp_path / "o2.pdf"), cfg(preset="missing"), log=lambda m: None)


def test_check_only_writes_report(staff, tmp_path):
    out = tmp_path / "o.pdf"
    res = mp.run(staff, str(out), dict(mp.DEFAULTS, check_only=True), log=lambda m: None)
    assert res["report"] and not out.exists()


@pytest.mark.parametrize("size,width,height,style", [
    ("A5", 148, 210, None), ("A4", 210, 297, None),
    ("A5", 148, 210, "style.css"), ("A4", 210, 297, "style.css"),
    ("A5", 148, 210, "styles/grayscale.css"), ("A5", 148, 210, "styles/open.css"),
    ("A5", 148, 210, "styles/rounded-border.css"), ("A4", 210, 297, "styles/rounded-border.css"),
    ("A5", 148, 210, "styles/raised-edges.css"), ("A4", 210, 297, "styles/raised-edges.css"),
    ("A5", 148, 210, "styles/old-paper.css"), ("A4", 210, 297, "styles/old-paper.css"),
])
def test_paper_size_and_long_value_pagination(tmp_path, size, width, height, style):
    source = tmp_path / "long.csv"
    source.write_text('الاسم الثلاثي,ملاحظات\n"محمد أحمد عبد الرحمن",'
                      '"'+ "\n".join(f"Record {i:03d}" for i in range(65)) + '"\n', encoding="utf-8")
    out = tmp_path / "pages.pdf"
    css = str(Path(mp.APP_DIR) / style) if style else ""
    mp.run(source, out, cfg(page_size=size, css=css, summary=True), log=lambda message: None)
    result = pypdf.PdfReader(out)
    first_profile = result.get_destination_page_number(result.outline[0])
    assert first_profile == 2
    assert len(result.pages) > first_profile + 1
    assert result.pages[0].get("/Annots")
    for page in result.pages:
        assert float(page.mediabox.width) * 25.4 / 72 == pytest.approx(width, abs=0.02)
        assert float(page.mediabox.height) * 25.4 / 72 == pytest.approx(height, abs=0.02)
        if style is None:
            assert len(page.images) == 1
    credit = "أُنشئ باستخدام تطبيق مُعَرِّف، طوّره د. محمد علي حجار بمساعدة الذكاء الاصطناعي"

    def without_spacing_or_marks(text):
        return "".join(ch for ch in unicodedata.normalize("NFKD", text)
                       if not ch.isspace() and not unicodedata.combining(ch))

    # Layout extraction reverses text within each Arabic line. Reverse the
    # line order as well so a wrapped credit can be checked in visual order.
    logical_credit = without_spacing_or_marks(credit)
    visual_credit = without_spacing_or_marks(credit.replace("لا", "\ufefb")[::-1])
    visual_pages = [page.extract_text(extraction_mode="layout") for page in result.pages]
    found_credit = [
        logical_credit in without_spacing_or_marks(page.extract_text())
        or visual_credit in without_spacing_or_marks(
            " ".join(line.strip(" /0123456789") for line in reversed(visual.splitlines())))
        for page, visual in zip(result.pages, visual_pages)
    ]
    assert not any(found_credit[:first_profile])
    assert all(found_credit[first_profile:])
    body = " ".join(" ".join(visual_pages[first_profile:]).split())
    assert all(f"Record {i:03d}" in body for i in range(65))


def test_missing_filter_column_prevents_export(staff, tmp_path):
    out = tmp_path / "missing.pdf"
    with pytest.raises(ValueError, match="حقل غير موجود"):
        mp.run(staff, out, cfg(filters=[{"field": "حقل غير موجود", "op": "empty"}]),
               log=lambda message: None)
    assert not out.exists()


def test_split_names_and_existing_outputs(tmp_path):
    base = tmp_path / "workers.pdf"
    existing = tmp_path / "workers_الدعم_الإدارة.pdf"
    existing.write_bytes(b"old PDF")
    parts = {"الدعم/الإدارة": [1], "الدعم:الإدارة": [2]}

    def keep(paths):
        assert paths == [existing]
        return "keep"

    paths = mp.output_paths(base, parts, keep)
    assert paths == [str(tmp_path / "workers_الدعم_الإدارة_3.pdf"),
                     str(tmp_path / "workers_الدعم_الإدارة_2.pdf")]
    assert existing.read_bytes() == b"old PDF"
    assert mp.output_paths(base, parts, lambda paths: "cancel") is None
    assert mp.output_paths(base, parts, lambda paths: "replace")[0] == str(existing)


def test_export_review_uses_filtered_count_and_resolves_source_column(tmp_path):
    source = tmp_path / "input.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "العاملون"
    ws.append(["الاسم الثلاثي", "مكان العمل (القسم )", "مكان العمل (القسم )"])
    ws.append(["عامل ظاهر", "قديم", "المخبر"])
    ws.append(["عامل مخفي", "قديم", "المخبر"])
    ws.row_dimensions[3].hidden = True
    wb.save(source)

    output = tmp_path / "export.pdf"
    field = "مكان العمل (القسم )"
    config = cfg(include_hidden_rows=False, split_by=field,
                 filters=[{"field": field, "op": "equals", "value": "المخبر"}])
    with pytest.raises(ValueError, match="--source-column"):
        mp.run(source, output, config, log=lambda message: None)

    reviews = []
    cancelled = mp.run(source, output, config, log=lambda message: None,
                       choose_column=lambda title, columns, action: "C",
                       confirm_export=lambda summary: reviews.append(summary) or False)
    assert cancelled["cancelled"]
    assert not list(tmp_path.glob("*.pdf"))
    assert reviews[0]["total"] == 2 and reviews[0]["count"] == 1
    assert reviews[0]["hidden_included"] == 0
    assert reviews[0]["files"] == [str(tmp_path / "export_المخبر.pdf")]


def test_group_by_fill_overrides_visible_fields_only(tmp_path):
    from openpyxl.styles import PatternFill

    workbook = openpyxl.Workbook()
    ws = workbook.active
    ws.append(["الاسم الثلاثي", "عنوان", "تعليم", "ملاحظات", "خاص"])
    ws.append(["عامل مثال", "معلومات", "دراسة", "سجل", "مخفي"])
    ws["B1"].fill = ws["C1"].fill = ws["E1"].fill = PatternFill("solid", fgColor="700E40")
    ws["D1"].fill = PatternFill("solid", fgColor="639B04")
    source = tmp_path / "colors.xlsx"
    workbook.save(source)
    out = tmp_path / "groups.pdf"
    config = cfg(group_by_header_color=True, groups=[{"title": "مجموعة قديمة",
                                                     "fields": ["عنوان", "تعليم", "ملاحظات"]}],
                 hidden=["خاص"])
    result = mp.run(source, out, config, log=lambda message: None)
    assert result["files"] == [str(out)]
    pages = pypdf.PdfReader(out).pages
    visual = "\n".join(page.extract_text(extraction_mode="layout") for page in pages)
    assert "700E40" in visual and "639B04" in visual
    text = "\n".join(page.extract_text() for page in pages)
    assert "عنوان" in text and "تعليم" in text and "خاص" not in text


def test_source_choice_can_mask_all_ambiguous_columns():
    field = "الموبايل"
    config = cfg(mask={field: 3})
    info = {"header_sources": {field: [
        {"field": field, "heading": field, "column": "B"},
        {"field": f"{field} (2)", "heading": "الجوال", "column": "C"},
    ]}}

    def choose(name, candidates, operations):
        assert name == field and len(candidates) == 2 and operations == ["الإخفاء"]
        return "*"

    resolved = mp.resolve_source_columns(config, info, choose)
    assert resolved["mask"] == {field: 3, f"{field} (2)": 3}
    assert config["mask"] == {field: 3}
