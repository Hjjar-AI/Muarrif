import os
from pathlib import Path
from types import SimpleNamespace
import time

import openpyxl
import pytest

REQUIRE_GUI = os.environ.get("GITHUB_ACTIONS") == "true"
if REQUIRE_GUI:
    import tkinter as tk
else:
    tk = pytest.importorskip("tkinter")

from profiles_gui import App
import make_profiles as mp


def wait_for_idle(app):
    deadline = time.monotonic() + 12
    while app.busy and time.monotonic() < deadline:
        app.update()
        time.sleep(0.01)
    assert not app.busy


@pytest.fixture
def app(tmp_path, monkeypatch):
    monkeypatch.setattr(mp, "RECENT_FILE", tmp_path / "recent.json")
    monkeypatch.setattr(mp, "load_settings", lambda: dict(mp.DEFAULTS))
    try:
        window = App()
    except tk.TclError as error:
        if not REQUIRE_GUI and "display" in str(error):
            pytest.skip("requires a desktop display")
        raise
    window.withdraw()
    monkeypatch.setattr(window, "dialog", lambda *args, **kwargs: None)
    try:
        yield window
    finally:
        window.destroy()


def test_rejected_sheet_change_preserves_original_unicode_and_unsaved_layout(app, tmp_path):
    path = tmp_path / "workers.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "العاملون"
    ws.append(["الاسم الثلاثي", "الحقل الأول", "الحقل الثاني"])
    ws.append(["محمد خالد حمد", "قيمة", "ثانية"])
    another = wb.create_sheet("ورقة أخرى")
    another.append(["الاسم الثلاثي", "الحقل الأول"])
    another.append(["سلمى حسن حمد", "قيمة"])
    wb.create_sheet("ورقة بدون عناوين")
    wb.save(path)

    assert app.open_path(str(path))
    wait_for_idle(app)
    group = app.add_group_node("مجموعة مخصصة")
    item = next(child for parent in app.tree.get_children()
                for child in app.tree.get_children(parent) if app.tree_text[child] == "الحقل الأول")
    app.tree.move(item, group, "end")

    app.sheet.set("ورقة بدون عناوين")
    assert app.load_headers()
    wait_for_idle(app)
    assert app.sheet.get() == "العاملون"
    assert app.tree.parent(item) == group

    app.sheet.set("ورقة أخرى")
    assert app.load_headers()
    wait_for_idle(app)
    assert any(g["title"] == "مجموعة مخصصة" and g["fields"] == ["الحقل الأول"]
               for g in app.collect_layout()["groups"])


def test_filter_removal_and_move_at_boundary(app):
    fields = ["الأول", "الثاني", "الثالث", "الرابع"]
    app.filters = [{"field": field, "op": "empty"} for field in fields]
    app.draw_filters()
    app.filter_tree.selection_set(app.filter_tree.get_children()[:2])
    app.del_filter()
    assert [condition["field"] for condition in app.filters] == fields[2:]

    group = app.add_group_node("مجموعة")
    rows = [app.add_field_node(group, field) for field in fields]
    app.tree.selection_set(rows[:2])
    app.move_step(-1)
    assert list(app.tree.get_children(group)) == rows
    app.move_step(1)
    assert list(app.tree.get_children(group)) == [rows[2], *rows[:2], rows[3]]



def test_window_title_and_sheet_selection_keep_correct_text_order(app, tmp_path):
    path = tmp_path / "worker_sheets.xlsx"
    names = ["العاملون", "عينة PDF 2"]
    wb = openpyxl.Workbook()
    wb.active.title = names[0]
    wb.create_sheet(names[1])
    for sheet in wb:
        sheet.append(["الاسم الثلاثي", "القسم"])
        sheet.append(["محمد خالد حمد", sheet.title])
    wb.save(path)

    assert app.title() == "مولّد ملفات العاملين PDF"
    assert app.open_path(str(path))
    wait_for_idle(app)
    box = app.sheet_box
    assert box.get() == app.display(names[0])
    assert box.current() == 0

    box.current(1)
    assert app.sheet.get() == names[0]
    box.event_generate("<<ComboboxSelected>>")
    wait_for_idle(app)

    assert app.sheet.get() == app.loaded_sheet == names[1]
    assert box.get() == app.display(names[1])
    assert box.current() == 1



def test_cancelling_new_workbook_keeps_current_source(app, tmp_path, monkeypatch):
    current = tmp_path / "current.csv"
    proposed = tmp_path / "proposed.csv"
    current.write_text("الاسم الثلاثي,القسم\nعامل مثال,المخبر\n", encoding="utf-8")
    proposed.write_text("الاسم الثلاثي,القسم\nعامل جديد,الدعم\n", encoding="utf-8")
    app.open_path(str(current))
    wait_for_idle(app)
    old_layout = app.collect_layout()
    inspect = mp.inspect_file

    def delayed(path, config, cancelled=None):
        while not cancelled():
            time.sleep(0.01)
        return inspect(path, config, cancelled=cancelled)

    monkeypatch.setattr(mp, "inspect_file", delayed)
    app.open_path(str(proposed))
    assert app.busy
    app.cancel_load()
    wait_for_idle(app)
    assert app.excel.get() == str(current)
    assert app.collect_layout() == old_layout


def test_open_workbook_with_cover_loads_first_usable_sheet(app, tmp_path):
    file = tmp_path / "cover_then_workers.xlsx"
    book = openpyxl.Workbook()
    book.active.title = "غلاف"
    book.active.append(["قائمة العاملين"])
    sheet = book.create_sheet("بيانات")
    sheet.append(["الاسم الثلاثي", "القسم"])
    sheet.append(["عامل مثال", "المخبر"])
    book.save(file)
    assert app.open_path(str(file))
    wait_for_idle(app)
    assert app.loaded_sheet == "بيانات"
    assert app.sheet_box.originals == ("غلاف", "بيانات")


def test_list_sheet_name_displays_arabic_and_preserves_typed_text(app):
    entry = app.lists_sheet_entry
    assert entry.get() == app.display("خيارات")
    assert app.current_cfg()["lists_sheet"] == "خيارات"

    entry.event_generate("<FocusIn>")
    assert entry.get() == "خيارات"
    entry.delete(0, "end")
    sheet_name = "خيارات العاملين 2026"
    entry.insert(0, sheet_name)
    assert app.current_cfg()["lists_sheet"] == sheet_name

    entry.event_generate("<FocusOut>")
    assert entry.get() == app.display(sheet_name)
    assert app.current_cfg()["lists_sheet"] == sheet_name


def test_gui_starts_when_optional_drag_and_drop_cannot_load(monkeypatch, request):
    import profiles_gui

    def missing_native_library(_root):
        raise RuntimeError("Unable to load tkdnd library.")

    monkeypatch.setattr(profiles_gui, "TkinterDnD", SimpleNamespace(require=missing_native_library))
    window = request.getfixturevalue("app")
    assert "اسحبه" not in window.status.get()


def test_arabic_dialog_wraps_before_reordering(app):
    from tkinter import font as tkfont

    message = ("تعذر تحميل الورقة:\nحجم الورقة يتجاوز حد القراءة.\n"
               "انسخ البيانات المطلوبة إلى ورقة أصغر.")
    font = tkfont.Font(root=app, name="TkDefaultFont", exists=True)
    narrower_than_message = font.measure(app.display("حجم الورقة يتجاوز حد القراءة.")) - 1
    lines = app.wrap_display(message, font, narrower_than_message).splitlines()
    assert lines[0] == app.display("تعذر تحميل الورقة:")
    assert app.display("حجم الورقة") in lines[1]
    assert len(lines) > 3


def test_real_gui_export_recovers_after_failure_and_preserves_old_output(app, tmp_path, monkeypatch):
    import profiles_gui

    source = tmp_path / "قائمة العاملين.csv"
    source.write_text("الاسم الثلاثي,القسم\nعامل مثال,المخبر\n", encoding="utf-8")
    app.open_path(str(source))
    wait_for_idle(app)
    target = tmp_path / "مخرجات.pdf"
    previous = tmp_path / "سابقة.pdf"
    previous.write_bytes(b"existing file")
    app.last_pdf = str(previous)
    app.open_btn.configure(state="normal")
    monkeypatch.setattr(profiles_gui.filedialog, "asksaveasfilename", lambda **options: str(target))

    run = mp.run

    def fail_export(*args, **kwargs):
        raise OSError("test export failure")

    monkeypatch.setattr(mp, "run", fail_export)
    app.generate()
    assert app.busy and app.open_btn.instate(("disabled",))
    wait_for_idle(app)
    assert "test export failure" in app.status.get()
    assert app.last_pdf == str(previous) and app.open_btn.instate(("!disabled",))
    assert not target.exists()

    reviews = []
    monkeypatch.setattr(mp, "run", run)
    monkeypatch.setattr(app, "confirm_export", lambda summary: reviews.append(summary) or True)
    app.generate()
    wait_for_idle(app)
    assert reviews[0]["count"] == 1
    assert target.read_bytes().startswith(b"%PDF-")
    assert app.last_pdf == str(target) and app.open_btn.instate(("!disabled",))


def test_gui_preview_uses_selected_paper_size_without_writing_a_report(app, tmp_path, monkeypatch):
    import profiles_gui

    pypdf = pytest.importorskip("pypdf")
    source = tmp_path / "عاملون.csv"
    source.write_text("الاسم الثلاثي,القسم\nأول عامل,المخبر\nثاني عامل,الإدارة\n", encoding="utf-8")
    app.open_path(str(source))
    wait_for_idle(app)
    app.page_size.set("A4")
    app.password.set("test-only")
    app.split_by.set("القسم")
    app.check_report.set(True)
    opened = []
    monkeypatch.setattr(app, "open_file", opened.append)
    monkeypatch.setattr(profiles_gui, "tempfile", SimpleNamespace(mkdtemp=lambda **options: str(tmp_path)))

    app.preview()
    wait_for_idle(app)
    expected = tmp_path / "preview.pdf"
    assert [Path(path) for path in opened] == [expected]
    assert not list(tmp_path.glob("*_check.txt"))
    pdf = pypdf.PdfReader(expected)
    assert not pdf.is_encrypted
    assert len(pdf.outline) == 1
    assert float(pdf.pages[0].mediabox.width) * 25.4 / 72 == pytest.approx(210, abs=0.02)


def test_gui_drops_a_workbook_path_with_spaces_but_ignores_unsupported_files(app, tmp_path):
    source = tmp_path / "قائمة عاملين.csv"
    source.write_text("الاسم الثلاثي,القسم\nعامل مثال,المخبر\n", encoding="utf-8")
    unsupported = tmp_path / "wrong extension.pdf"
    event = SimpleNamespace(data=f"{{{unsupported.as_posix()}}} {{{source.as_posix()}}}")
    app.on_drop(event)
    wait_for_idle(app)
    assert Path(app.loaded_path) == source


def test_gui_layout_deduplicates_fields_and_keeps_hidden_and_new_fields(app):
    app.headers = [mp.NAME_COL, "الموبايل", "القسم", "حقل جديد", "خاص"]
    app.apply_layout({"groups": [{"title": "مجموعة أ", "fields": ["الموبايل", "الموبايل", "القسم"]},
                                 {"title": "مجموعة ب", "fields": ["الموبايل", "محذوف"]}],
                      "hidden": ["خاص"],
                      "labels": {"الموبايل": "رقم الاتصال", "محذوف": "لا يظهر"}})
    layout = app.collect_layout()
    assert [group["fields"] for group in layout["groups"]] == [["الموبايل", "القسم"], [], ["حقل جديد"]]
    assert layout["hidden"] == ["خاص"]
    assert layout["labels"] == {"الموبايل": "رقم الاتصال"}


def test_gui_passes_the_original_file_path_to_the_native_opener(app, tmp_path, monkeypatch):
    import profiles_gui

    path = str(tmp_path / "ملفات عاملين (نسخة).pdf")
    opened = []
    environments = []
    if profiles_gui.sys.platform.startswith("win"):
        monkeypatch.setattr(profiles_gui.os, "startfile", opened.append)
    else:
        def launch(argv, **kwargs):
            opened.append(argv[-1])
            environments.append(kwargs["env"])
            return SimpleNamespace(communicate=lambda: ("", ""), returncode=0)

        monkeypatch.setattr(profiles_gui.subprocess, "Popen", launch)

    app.open_file(path)
    assert opened == [path]
    if profiles_gui.sys.platform.startswith("linux"):
        monkeypatch.setattr(profiles_gui.sys, "frozen", True, raising=False)
        monkeypatch.setenv("LD_LIBRARY_PATH", "/bundle/_internal")
        monkeypatch.delenv("LD_LIBRARY_PATH_ORIG", raising=False)
        app.open_file(path)
        assert "LD_LIBRARY_PATH" not in environments[-1]
        monkeypatch.setenv("LD_LIBRARY_PATH_ORIG", "/system/custom")
        app.open_file(path)
        assert environments[-1]["LD_LIBRARY_PATH"] == "/system/custom"
        assert profiles_gui.os.environ["LD_LIBRARY_PATH"] == "/bundle/_internal"


def test_gui_profile_columns_can_override_or_use_the_design(app):
    assert app.current_cfg()["columns"] is None
    app.profile_columns_box.current(3)
    app.profile_columns_box.event_generate("<<ComboboxSelected>>")
    assert app.current_cfg()["columns"] == 3
    app.profile_columns_box.current(0)
    app.profile_columns_box.event_generate("<<ComboboxSelected>>")
    assert app.current_cfg()["columns"] is None


def test_gui_settings_can_select_and_clear_profile_name_column(app, tmp_path):
    source = tmp_path / "names.csv"
    source.write_text("الاسم الثلاثي,اسم العرض\nعامل,العامل الأول\n", encoding="utf-8")
    app.open_path(str(source))
    wait_for_idle(app)
    assert app.profile_name_box.originals == ("", "الاسم الثلاثي", "اسم العرض")
    app.profile_name_box.current(2)
    app.profile_name_box.event_generate("<<ComboboxSelected>>")
    assert app.current_cfg()["profile_name_column"] == "اسم العرض"
    app.profile_name_box.current(0)
    app.profile_name_box.event_generate("<<ComboboxSelected>>")
    assert app.current_cfg()["profile_name_column"] == ""


def test_gui_per_worker_mode_asks_for_folder_and_opens_it(app, tmp_path, monkeypatch):
    import profiles_gui

    folder = tmp_path / "profiles"
    folder.mkdir()
    source = tmp_path / "staff.csv"
    source.write_text("الاسم الثلاثي,الموبايل\nليان,00123\n", encoding="utf-8")
    opened = []
    app.open_path(str(source))
    wait_for_idle(app)
    app.export_per_worker.set(True)
    monkeypatch.setattr(profiles_gui.filedialog, "askdirectory", lambda **kwargs: str(folder))
    monkeypatch.setattr(app, "confirm_export", lambda summary: True)
    app.generate()
    wait_for_idle(app)
    assert (folder / "ليان - الملف الشخصي.pdf").is_file()

    monkeypatch.setattr(app, "open_file", opened.append)
    assert app.open_btn.cget("text") == app.display("فتح المجلد")
    app.open_pdf()
    assert opened == [str(folder)]


def test_gui_layout_presets_and_export_roundtrip_keep_group_metadata(app, tmp_path, monkeypatch):
    import profiles_gui

    app.headers = [mp.NAME_COL, "الموبايل", "القسم", "بريد"]
    app.apply_layout({"groups": [{"title": "اتصال", "fields": ["الموبايل", "بريد"]}],
                      "hidden": ["القسم"]})
    group = app.groups_ids()[0]
    phone = app.tree.get_children(group)[0]
    answers = iter(("بيانات التواصل", 3, "رقم الهاتف", "قالب الموظفين", True))
    monkeypatch.setattr(app, "dialog", lambda *args, **kwargs: next(answers))
    monkeypatch.setattr(profiles_gui.colorchooser, "askcolor", lambda **kwargs: (None, "#177E89"))

    app.tree.selection_set(group)
    app.rename_group()
    app.set_columns()
    app.set_color()
    app.tree.selection_set(phone)
    app.set_label()
    app.save_preset()
    original = app.collect_layout()

    assert original["groups"] == [{
        "title": "بيانات التواصل", "fields": ["الموبايل", "بريد"], "columns": 3, "color": "#177E89",
    }]
    assert original["labels"] == {"الموبايل": "رقم الهاتف"}
    assert original["hidden"] == ["القسم"]

    exported = tmp_path / "قالب الموظفين (نسخة).json"
    monkeypatch.setattr(profiles_gui.filedialog, "asksaveasfilename", lambda **options: str(exported))
    app.export_layout()
    app.tree.selection_set(group)
    app.clear_color()
    app.delete_group()
    assert app.collect_layout()["groups"] == []
    app.use_preset()
    assert app.collect_layout() == original

    app.apply_layout({})
    monkeypatch.setattr(profiles_gui.filedialog, "askopenfilename", lambda **options: str(exported))
    app.import_layout()
    assert app.collect_layout() == original
    assert app.presets[exported.stem] == original


def test_gui_filter_dialog_roundtrips_an_arabic_header_and_mixed_text(app):
    from tkinter import ttk
    from tk_display import ChoiceBox

    app.headers = [mp.NAME_COL, "القسم", "ملاحظات"]
    app.add_filter()
    window = next(child for child in app.winfo_children() if isinstance(child, tk.Toplevel))
    children = window.winfo_children()
    field, operation = [widget for widget in children if isinstance(widget, ChoiceBox)]
    entry = next(widget for widget in children if isinstance(widget, ttk.Entry) and not isinstance(widget, ChoiceBox))
    submit = next(widget for widget in children if isinstance(widget, ttk.Button))
    field.current(1)
    field.event_generate("<<ComboboxSelected>>")
    operation.current(list(mp.D.OPS).index("contains"))
    operation.event_generate("<<ComboboxSelected>>")
    entry.insert(0, "مختبر IT 2")
    submit.invoke()

    assert app.filters == [{"field": "القسم", "op": "contains", "value": "مختبر IT 2"}]
    row, = app.filter_tree.get_children()
    assert app.filter_tree.item(row, "text") == app.display("القسم")


def test_gui_defaults_to_damascus_editorial_and_keeps_custom_style_selection(app):
    default_css = mp.resolve_css({})
    assert app.css.get() == default_css
    assert app.current_cfg()["css"] == ""
    classic = str(mp.APP_DIR / "styles" / "classic-blue.css")
    app.css.set(classic)
    assert app.current_cfg()["css"] == classic
