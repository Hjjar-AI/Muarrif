import time

import openpyxl
import pytest

tk = pytest.importorskip("tkinter")

from profiles_gui import App
import make_profiles as mp


def wait_for_load(app):
    deadline = time.monotonic() + 4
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
        if "display" in str(error):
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
    wait_for_load(app)
    group = app.add_group_node("مجموعة مخصصة")
    item = next(child for parent in app.tree.get_children()
                for child in app.tree.get_children(parent) if app.tree_text[child] == "الحقل الأول")
    app.tree.move(item, group, "end")

    app.sheet.set("ورقة بدون عناوين")
    assert app.load_headers()
    wait_for_load(app)
    assert app.sheet.get() == "العاملون"
    assert app.tree.parent(item) == group

    app.sheet.set("ورقة أخرى")
    assert app.load_headers()
    wait_for_load(app)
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
    wait_for_load(app)
    box = app.sheet_box
    assert box.get() == app.display(names[0])
    assert box.current() == 0

    box.current(1)
    assert app.sheet.get() == names[0]
    box.event_generate("<<ComboboxSelected>>")
    wait_for_load(app)

    assert app.sheet.get() == app.loaded_sheet == names[1]
    assert box.get() == app.display(names[1])
    assert box.current() == 1



def test_cancelling_new_workbook_keeps_current_source(app, tmp_path, monkeypatch):
    current = tmp_path / "current.csv"
    proposed = tmp_path / "proposed.csv"
    current.write_text("الاسم الثلاثي,القسم\nعامل مثال,المخبر\n", encoding="utf-8")
    proposed.write_text("الاسم الثلاثي,القسم\nعامل جديد,الدعم\n", encoding="utf-8")
    app.open_path(str(current))
    wait_for_load(app)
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
    wait_for_load(app)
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
    wait_for_load(app)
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
    from types import SimpleNamespace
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
    font = tkfont.nametofont("TkDefaultFont", root=app)
    narrower_than_message = font.measure(app.display("حجم الورقة يتجاوز حد القراءة.")) - 1
    lines = app.wrap_display(message, font, narrower_than_message).splitlines()
    assert lines[0] == app.display("تعذر تحميل الورقة:")
    assert app.display("حجم الورقة") in lines[1]
    assert len(lines) > 3
