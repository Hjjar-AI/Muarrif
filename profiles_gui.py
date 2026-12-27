#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Window for make_profiles.py (keep all the files in the same folder).

  python profiles_gui.py

* Drag an Excel/CSV file onto the window (needs `pip install tkinterdnd2`) or use the buttons / "recent files".
* Tab 1  - groups and fields: drag & drop, columns per group, colour per group, printed labels, layout presets,
           export / import a layout.
* Tab 2  - sort, filter, split.     Tab 3 - privacy.     Tab 4 - required fields, lists check, summary page.
* "معاينة أول ملف" builds only the first profile and opens it, "إنشاء PDF" builds everything (with a progress bar).
"""
import json
import os
import queue
import subprocess
import sys
import tempfile
import threading
import tkinter as tk
from tkinter import font as tkfont
from tkinter import colorchooser, filedialog, messagebox, simpledialog, ttk

import data_tools as D
import make_profiles as mp
from tk_display import ChoiceBox, DisplayEntry, DisplayText
from workbook_checks import LoadCancelled

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except ImportError:
    TkinterDnD = None

_DragAndDrop = TkinterDnD.DnDWrapper if TkinterDnD else object

UNUSED = "unused"
UNUSED_TITLE = "غير مستخدمة (لن تُطبع)"
EXTS = (".xlsx", ".xlsm", ".xls", ".csv", ".tsv", ".txt")


class App(tk.Tk, _DragAndDrop):
    def __init__(self):
        super().__init__()
        has_drag_and_drop = False
        if TkinterDnD:
            load_dnd = getattr(TkinterDnD, "require", None) or TkinterDnD._require
            try:
                load_dnd(self)
            except RuntimeError:
                # The optional native extension can be installed but fail to load.
                pass
            else:
                has_drag_and_drop = True
        self.display = DisplayText(self)
        # The desktop compositor renders window titles with its own bidi support.
        self.title("مولّد ملفات العاملين PDF")
        width = min(1180, self.winfo_screenwidth() - 48)
        height = min(800, self.winfo_screenheight() - 96)
        self.geometry(f"{width}x{height}")
        family = "DejaVu Sans" if sys.platform.startswith("linux") else "Tahoma"
        self.font = (family, 10)
        self.tree_font = (family, 11)
        self.bold_font = (*self.tree_font, "bold")
        if sys.platform.startswith("linux"):
            for name in ("TkDefaultFont", "TkTextFont", "TkHeadingFont", "TkMenuFont", "TkCaptionFont"):
                tkfont.Font(root=self, name=name, exists=True).configure(family=family)
        self.protocol("WM_DELETE_WINDOW", self.close_window)
        self.cfg = mp.load_settings()
        mp.ensure_style_file()
        self.excel = tk.StringVar()
        self.recent = tk.StringVar()
        self.page_size = tk.StringVar(value=self.cfg["page_size"])
        self.profile_columns = tk.StringVar(value=str(self.cfg.get("columns") or "حسب التصميم"))
        self.sheet = tk.StringVar(value=self.cfg["sheet"])
        self.css = tk.StringVar(value=mp.resolve_css(self.cfg))
        self.profile_name_column = tk.StringVar(value=self.cfg["profile_name_column"])
        self.hide_empty = tk.BooleanVar(value=self.cfg["hide_empty"])
        self.header_row = tk.StringVar(value=str(self.cfg.get("header_row") or 0))
        self.loaded_header_row = self.header_row.get()
        self.loaded_sheet = self.sheet.get()
        self.loaded_path = ""
        self.include_hidden_rows = tk.BooleanVar(value=self.cfg["include_hidden_rows"])
        self.group_by_header_color = tk.BooleanVar(value=self.cfg["group_by_header_color"])
        self.check_report = tk.BooleanVar(value=self.cfg.get("check_report", True))
        self.export_per_worker = tk.BooleanVar(value=self.cfg["export_per_worker"])
        self.one_page = tk.BooleanVar(value=self.cfg.get("one_page", False))
        self.summary = tk.BooleanVar(value=self.cfg.get("summary", False))
        self.check_lists = tk.BooleanVar(value=self.cfg.get("check_lists", True))
        self.lists_sheet = tk.StringVar(value=self.cfg.get("lists_sheet", "خيارات"))
        sb = self.cfg.get("sort_by") or []
        self.sort1 = tk.StringVar(value=sb[0] if sb else "")
        self.sort2 = tk.StringVar(value=sb[1] if len(sb) > 1 else "")
        self.sort_desc = tk.BooleanVar(value=self.cfg.get("sort_desc", False))
        self.split_by = tk.StringVar(value=self.cfg.get("split_by", ""))
        self.password = tk.StringVar()
        self.no_copy = tk.BooleanVar(value=self.cfg.get("pdf_no_copy", False))
        self.no_print = tk.BooleanVar(value=self.cfg.get("pdf_no_print", False))
        self.mask_char = tk.StringVar(value=self.cfg.get("mask_char", "•"))
        self.preset_var = tk.StringVar()
        self.presets = dict(self.cfg.get("presets") or {})
        self.headers = []
        self.tree_text = {}
        self.list_headers = []
        self.close_when_done = False
        self.load_cancel = None
        self.source_info = None
        self.report_path = None
        self.last_pdf = None
        self.last_export_folder = None
        self.drag = None
        self.gmeta = {}                 # group iid -> {"columns": int|None, "color": "#hex"|None}
        self.labels = dict(self.cfg.get("labels") or {})
        self.masks = dict(self.cfg.get("mask") or {})
        self.filters = list(self.cfg.get("filters") or [])
        self.q = queue.Queue()
        self.busy = False
        self._n = 0
        self.status = tk.StringVar(value="اختر ملف Excel أو CSV للبدء"
                                   + (" — أو اسحبه وأفلته هنا" if has_drag_and_drop else ""))
        self._build()
        self.decorate(self)
        self.draw_status()
        if has_drag_and_drop:
            self.drop_target_register(DND_FILES)
            self.dnd_bind("<<Drop>>", self.on_drop)
        self.after(100, self.poll)

    def choice(self, parent, **options):
        return ChoiceBox(parent, self.display, **options)

    def dialog(self, method, title, text, **options):
        options.setdefault("parent", self)
        if self.display.legacy_linux:
            font_name = "TkCaptionFont" if method.__module__ == messagebox.__name__ else "TkDefaultFont"
            font = tkfont.Font(root=self, name=font_name, exists=True)
            text = self.wrap_display(text, font, self.winfo_fpixels("2.7i"))
        return method(title, text, **options)

    def decorate(self, parent):
        for widget in parent.winfo_children():
            if isinstance(widget, (ttk.Label, ttk.LabelFrame, ttk.Button, ttk.Checkbutton)):
                widget.configure(text=self.display(widget.cget("text")))
            elif isinstance(widget, ttk.Treeview):
                for column in ("#0", *widget["columns"]):
                    widget.heading(column, text=self.display(widget.heading(column, "text")))
            self.decorate(widget)

    def draw_status(self, *_):
        width = max(250, self.status_label.winfo_width() - 8)
        self.status_label.configure(text=self.wrap_display(self.status.get(), self.status_font, width))

    def wrap_display(self, text, font, width):
        lines = []
        for paragraph in text.splitlines():
            line = ""
            for word in paragraph.split():
                proposal = f"{line} {word}".strip()
                if line and font.measure(self.display(proposal)) > width:
                    lines.append(line)
                    line = word
                else:
                    line = proposal
            lines.append(line)
        return self.display("\n".join(lines))

    def scroll_tab(self, notebook, title):
        page = ttk.Frame(notebook)
        notebook.add(page, text=self.display(title))
        canvas = tk.Canvas(page, highlightthickness=0, borderwidth=0,
                           background=ttk.Style(self).lookup("TFrame", "background"))
        vertical = ttk.Scrollbar(page, command=canvas.yview)
        horizontal = ttk.Scrollbar(page, orient="horizontal", command=canvas.xview)
        canvas.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
        vertical.pack(side="left", fill="y")
        horizontal.pack(side="bottom", fill="x")
        canvas.pack(fill="both", expand=True)
        content = ttk.Frame(canvas)
        window = canvas.create_window(0, 0, window=content, anchor="nw")

        def resize(_event):
            canvas.itemconfigure(window, width=max(canvas.winfo_width(), content.winfo_reqwidth()),
                                 height=max(canvas.winfo_height(), content.winfo_reqheight()))
            canvas.configure(scrollregion=canvas.bbox(window))

        canvas.bind("<Configure>", resize)
        content.bind("<Configure>", resize)
        return content

    # ------------------------------------------------------------------ UI
    def _build(self):
        pad = {"padx": 8, "pady": 4}
        style = ttk.Style(self)
        style.configure("Treeview", rowheight=26, font=self.tree_font)

        top = ttk.Frame(self)
        self.file_bar = top
        top.pack(fill="x", **pad)
        ttk.Button(top, text="استعراض...", command=self.pick_excel).pack(side="right")
        ttk.Entry(top, textvariable=self.excel, justify="right").pack(
            side="right", fill="x", expand=True, padx=6)
        ttk.Label(top, text="الملف:", font=self.font).pack(side="right")

        row2 = ttk.Frame(self)
        self.sheet_bar = row2
        row2.pack(fill="x", **pad)
        self.sheet_box = self.choice(row2, textvariable=self.sheet, state="readonly", width=22, justify="right")
        self.sheet_box.pack(side="right", padx=6)
        self.sheet_box.bind("<<ComboboxSelected>>", lambda e: self.load_headers(), add=True)
        ttk.Label(row2, text="الورقة:", font=self.font).pack(side="right")
        self.recent_box = self.choice(row2, textvariable=self.recent, state="readonly", width=40, justify="right")
        self.recent_box.pack(side="left", padx=6)
        self.recent_box.bind("<<ComboboxSelected>>", lambda e: self.open_path(self.recent.get()), add=True)
        ttk.Label(row2, text="الملفات الأخيرة:", font=self.font).pack(side="left")
        self.refresh_recent()

        body = ttk.Frame(self)
        body.pack(fill="both", expand=True, **pad)

        actions = ttk.LabelFrame(body, text="التصدير")
        self.actions_panel = actions
        actions.pack(side="right", fill="y", padx=(8, 0))
        ttk.Checkbutton(actions, text="ملف PDF لكل عامل",
                        variable=self.export_per_worker).pack(anchor="e", padx=8, pady=(6, 3))
        ttk.Button(actions, text="معاينة أول ملف", command=self.preview).pack(fill="x", padx=8, pady=3)
        ttk.Button(actions, text="إنشاء PDF", command=self.generate).pack(fill="x", padx=8, pady=3)
        self.open_btn = ttk.Button(actions, text="فتح الملف", command=self.open_pdf, state="disabled")
        self.open_btn.pack(fill="x", padx=8, pady=3)
        self.report_btn = ttk.Button(actions, text="فتح تقرير الفحص", command=self.open_report, state="disabled")
        self.report_btn.pack(fill="x", padx=8, pady=3)

        nb = ttk.Notebook(body)
        self.notebook = nb
        nb.pack(side="left", fill="both", expand=True)
        self.build_groups_tab(nb)
        self.build_sort_tab(nb)
        self.build_privacy_tab(nb)
        self.build_check_tab(nb)
        self.build_settings_tab(nb)

        self.progress = ttk.Progressbar(self, mode="determinate")
        self.progress.pack(fill="x", padx=8, pady=(4, 0))
        self.cancel_load_btn = ttk.Button(self, text="إلغاء تحميل الورقة", command=self.cancel_load)
        self.review_btn = ttk.Button(actions, text="مراجعة الورقة", command=self.show_source_review, state="disabled")
        self.review_btn.pack(fill="x", padx=8, pady=3)
        self.status_label = ttk.Label(self, anchor="e", justify="right", font=self.font)
        self.status_label.pack(fill="x", padx=8, pady=6)
        self.status_font = tkfont.Font(root=self, font=self.font)
        self.status.trace_add("write", self.draw_status)
        self.status_label.bind("<Configure>", self.draw_status)
        self.draw_status()

    # ------------------------------------------------------------- tab 1
    def build_groups_tab(self, nb):
        tab = self.scroll_tab(nb, "المجموعات والحقول")
        pb = ttk.Frame(tab)
        pb.pack(fill="x", padx=4, pady=(6, 2))
        preset_buttons = ttk.Frame(tab)
        preset_buttons.pack(fill="x", padx=4, pady=2)
        for text, cmd in (("استيراد…", self.import_layout), ("تصدير…", self.export_layout),
                          ("حذف القالب", self.delete_preset), ("حفظ كقالب…", self.save_preset)):
            ttk.Button(preset_buttons, text=text, command=cmd, width=12).pack(side="right", padx=2)
        self.preset_box = self.choice(pb, textvariable=self.preset_var, values=sorted(self.presets),
                                       state="readonly", width=28, justify="right")
        self.preset_box.pack(side="right", padx=4)
        self.preset_box.bind("<<ComboboxSelected>>", lambda e: self.use_preset(), add=True)
        ttk.Label(pb, text="قالب التخطيط:", font=self.font).pack(side="right")

        rows = (
            (("▲ أعلى", lambda: self.move_step(-1)), ("▼ أسفل", lambda: self.move_step(1)),
             ("نقل إلى مجموعة…", self.move_to_group), ("إخفاء الحقل", self.hide_selected)),
            (("مجموعة جديدة", self.new_group), ("إعادة تسمية", self.rename_group),
             ("حذف المجموعة", self.delete_group), ("الترتيب الافتراضي", self.reset_layout)),
            (("أعمدة المجموعة…", self.set_columns), ("لون المجموعة…", self.set_color),
             ("إزالة اللون", self.clear_color), ("تسمية للطباعة…", self.set_label)),
        )
        for row in rows:
            bar = ttk.Frame(tab)
            bar.pack(fill="x", padx=4, pady=1)
            for text, cmd in row:
                ttk.Button(bar, text=text, command=cmd, width=17).pack(side="right", padx=2, pady=1)

        wrap = ttk.Frame(tab)
        wrap.pack(fill="both", expand=True, padx=4, pady=(4, 4))
        self.tree = ttk.Treeview(wrap, columns=("cols", "color", "label"), show="tree headings",
                                 selectmode="extended", height=12)
        sb = ttk.Scrollbar(wrap, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        sb.pack(side="left", fill="y")
        self.tree.pack(side="right", fill="both", expand=True)
        self.tree.heading("#0", text="المجموعة / الحقل")
        self.tree.heading("cols", text="أعمدة")
        self.tree.heading("color", text="اللون")
        self.tree.heading("label", text="التسمية المطبوعة (اختياري)")
        self.tree.column("#0", anchor="e", stretch=True, width=330)
        self.tree.column("cols", anchor="center", width=60, stretch=False)
        self.tree.column("color", anchor="center", width=80, stretch=False)
        self.tree.column("label", anchor="e", width=210)
        self.tree.tag_configure("group", background="#eaf1f8", font=self.bold_font)
        self.tree.tag_configure("unused", background="#f1f1f1", foreground="#777777",
                                font=self.bold_font)
        self.tree.bind("<ButtonPress-1>", self.on_press)
        self.tree.bind("<ButtonRelease-1>", self.on_release)
        self.tree.bind("<Double-1>", lambda e: None if self.busy else self.rename_group())

    # ------------------------------------------------------------- tab 2
    def build_sort_tab(self, nb):
        tab = self.scroll_tab(nb, "الفرز والتصفية والتقسيم")
        f = ttk.LabelFrame(tab, text="الفرز")
        f.pack(fill="x", padx=8, pady=8)
        for label, var, attr in (("ترتيب حسب:", self.sort1, "sort1_box"), ("ثم حسب:", self.sort2, "sort2_box")):
            r = ttk.Frame(f)
            r.pack(fill="x", padx=8, pady=3)
            ttk.Label(r, text=label, font=self.font, anchor="e").pack(side="right")
            box = self.choice(r, textvariable=var, width=37, justify="right")
            box.pack(side="right", padx=6)
            setattr(self, attr, box)
        ttk.Checkbutton(f, text="تنازلي", variable=self.sort_desc).pack(anchor="e", padx=8, pady=4)

        f = ttk.LabelFrame(tab, text="التصفية (تُطبَّق كل الشروط معاً)")
        f.pack(fill="both", expand=True, padx=8, pady=4)
        b = ttk.Frame(f)
        b.pack(fill="x", padx=4, pady=4)
        ttk.Button(b, text="إضافة شرط", command=self.add_filter).pack(side="right", padx=3)
        ttk.Button(b, text="حذف الشرط", command=self.del_filter).pack(side="right", padx=3)
        self.filter_tree = ttk.Treeview(f, columns=("op", "value"), show="tree headings", height=6)
        self.filter_tree.heading("#0", text="الحقل")
        self.filter_tree.heading("op", text="الشرط")
        self.filter_tree.heading("value", text="القيمة")
        self.filter_tree.column("#0", width=260, anchor="e")
        self.filter_tree.column("op", width=160, anchor="e")
        self.filter_tree.column("value", width=200, anchor="e")
        self.filter_tree.pack(fill="both", expand=True, padx=4, pady=(0, 4))
        self.draw_filters()

        f = ttk.LabelFrame(tab, text="التقسيم")
        f.pack(fill="x", padx=8, pady=8)
        r = ttk.Frame(f)
        r.pack(fill="x", padx=8, pady=6)
        ttk.Label(r, text="ملف PDF منفصل لكل قيمة في الحقل:", font=self.font).pack(side="right")
        self.split_box = self.choice(r, textvariable=self.split_by, width=40, justify="right")
        self.split_box.pack(side="right", padx=6)
        ttk.Label(f, text="(اتركه فارغاً لملف واحد. كل ملف له فهرسه الخاص)", font=self.font).pack(
            anchor="e", padx=8, pady=(0, 6))

    # ------------------------------------------------------------- tab 3
    def build_privacy_tab(self, nb):
        tab = self.scroll_tab(nb, "الخصوصية")
        f = ttk.LabelFrame(tab, text="حماية ملف PDF")
        f.pack(fill="x", padx=8, pady=8)
        r = ttk.Frame(f)
        r.pack(fill="x", padx=8, pady=6)
        ttk.Label(r, text="كلمة السر (فارغة = بدون حماية):", font=self.font).pack(side="right")
        ttk.Entry(r, textvariable=self.password, show="•", width=26).pack(side="right", padx=6)
        ttk.Checkbutton(f, text="منع نسخ النص", variable=self.no_copy).pack(anchor="e", padx=8)
        ttk.Checkbutton(f, text="منع الطباعة", variable=self.no_print).pack(anchor="e", padx=8, pady=(0, 4))
        ttk.Label(f, text="كلمة السر لا تُحفظ في settings.json — أدخلها في كل مرة. إن نسيتها لا يمكن استرجاعها.",
                  font=self.font, wraplength=520, justify="right").pack(anchor="e", padx=8, pady=(0, 6))

        f = ttk.LabelFrame(tab, text="إخفاء جزئي للقيم (قناع) — يُحفظ مع قالب التخطيط")
        f.pack(fill="both", expand=True, padx=8, pady=4)
        b = ttk.Frame(f)
        b.pack(fill="x", padx=4, pady=4)
        ttk.Button(b, text="إضافة حقل", command=self.add_mask).pack(side="right", padx=3)
        ttk.Button(b, text="حذف", command=self.del_mask).pack(side="right", padx=3)
        ttk.Label(b, text="رمز الإخفاء:", font=self.font).pack(side="right", padx=(12, 2))
        ttk.Entry(b, textvariable=self.mask_char, width=3, justify="center").pack(side="right")
        self.mask_tree = ttk.Treeview(f, columns=("keep",), show="tree headings", height=6)
        self.mask_tree.heading("#0", text="الحقل")
        self.mask_tree.heading("keep", text="عدد الخانات الأخيرة الظاهرة (0 = إخفاء كامل)")
        self.mask_tree.column("#0", width=280, anchor="e")
        self.mask_tree.column("keep", width=320, anchor="e")
        self.mask_tree.pack(fill="both", expand=True, padx=4, pady=(0, 4))
        self.draw_masks()

    # ------------------------------------------------------------- tab 4
    def build_check_tab(self, nb):
        tab = self.scroll_tab(nb, "الفحص والملخص")
        f = ttk.LabelFrame(tab, text="الحقول المطلوبة (يُقاس الاكتمال عليها فقط — اتركها فارغة لتعطيل ذلك)")
        f.pack(fill="both", expand=True, padx=8, pady=6)
        self.req_list = self.make_listbox(f, 7)

        f = ttk.LabelFrame(tab, text="مقارنة القيم بورقة القوائم")
        f.pack(fill="x", padx=8, pady=6)
        r = ttk.Frame(f)
        r.pack(fill="x", padx=8, pady=6)
        ttk.Checkbutton(r, text="فحص القيم", variable=self.check_lists).pack(side="right", padx=(0, 12))
        entry_options = {"textvariable": self.lists_sheet, "width": 20, "justify": "right"}
        if self.display.legacy_linux:
            self.lists_sheet_entry = DisplayEntry(r, self.display, **entry_options)
        else:
            self.lists_sheet_entry = ttk.Entry(r, **entry_options)
        self.lists_sheet_entry.pack(side="right", padx=6)
        ttk.Label(r, text="اسم ورقة القوائم:", font=self.font).pack(side="right")
        ttk.Label(f, text="يربط البرنامج عمود كل قائمة بالحقل المطابق تلقائياً، وما لا يُربط تضيفه في lists_map "
                          "(settings.json). الروابط المعتمدة تُذكر في تقرير الفحص.",
                  font=self.font, wraplength=620, justify="right").pack(anchor="e", padx=8, pady=(0, 6))

        f = ttk.LabelFrame(tab, text="حقول صفحة الملخص (اتركها فارغة = القسم والفئة والجنس ومثبت/عقد)")
        f.pack(fill="both", expand=True, padx=8, pady=6)
        self.sum_list = self.make_listbox(f, 6)

    def build_settings_tab(self, nb):
        tab = self.scroll_tab(nb, "الإعدادات")

        def section(title):
            frame = ttk.LabelFrame(tab, text=title)
            frame.pack(fill="x", padx=8, pady=4)
            return frame

        sheet = section("ورقة البيانات")
        row = ttk.Frame(sheet)
        row.pack(fill="x", padx=8, pady=6)
        ttk.Label(row, text="صف العناوين (0 = تلقائي)", font=self.font).pack(side="right")
        self.header_box = ttk.Spinbox(row, from_=0, to=100, textvariable=self.header_row,
                                      width=4, command=self.reload_if_loaded)
        self.header_box.pack(side="right", padx=8)
        self.header_box.bind("<Return>", lambda event: self.reload_if_loaded())
        ttk.Checkbutton(sheet, text="تضمين الصفوف المخفية في Excel",
                        variable=self.include_hidden_rows).pack(anchor="e", padx=8, pady=3)
        ttk.Checkbutton(sheet, text="التجميع حسب لون عناوين Excel",
                        variable=self.group_by_header_color).pack(anchor="e", padx=8, pady=(3, 6))

        naming = section("اسم العامل في PDF")
        row = ttk.Frame(naming)
        row.pack(fill="x", padx=8, pady=6)
        ttk.Label(row, text="عمود الاسم (فارغ = تلقائي)", font=self.font).pack(side="right")
        self.profile_name_box = self.choice(row, textvariable=self.profile_name_column,
                                            values=("",), state="readonly", width=25, justify="right")
        self.profile_name_box.pack(side="right", padx=8)
        ttk.Label(naming, text="عند غياب القيمة، يُستخدم الاسم الثلاثي أو أجزاء الاسم.",
                  font=self.font).pack(anchor="e", padx=8, pady=(0, 6))

        design = section("تصميم صفحات PDF")
        row = ttk.Frame(design)
        row.pack(fill="x", padx=8, pady=6)
        ttk.Label(row, text="ملف التصميم (CSS)", font=self.font).pack(side="right")
        ttk.Entry(row, textvariable=self.css, justify="left", width=32).pack(
            side="right", fill="x", expand=True, padx=8)
        ttk.Button(row, text="استعراض", command=self.pick_css).pack(side="right", padx=3)
        ttk.Button(row, text="تعديل", command=self.edit_css).pack(side="right", padx=3)
        row = ttk.Frame(design)
        row.pack(fill="x", padx=8, pady=3)
        ttk.Label(row, text="حجم الصفحة", font=self.font).pack(side="right")
        self.choice(row, textvariable=self.page_size, values=("A5", "A4"),
                    state="readonly", width=5).pack(side="right", padx=(15, 8))
        ttk.Label(row, text="أعمدة الملف", font=self.font).pack(side="right")
        self.profile_columns_box = self.choice(
            row, textvariable=self.profile_columns, state="readonly", width=12,
            values=("حسب التصميم", "1", "2", "3", "4", "5", "6"))
        self.profile_columns_box.pack(side="right", padx=8)
        ttk.Checkbutton(design, text="إخفاء الحقول الفارغة",
                        variable=self.hide_empty).pack(anchor="e", padx=8, pady=3)
        ttk.Checkbutton(design, text="صفحة واحدة لكل عامل",
                        variable=self.one_page).pack(anchor="e", padx=8, pady=(3, 6))

        output = section("الملخص والتقرير")
        ttk.Checkbutton(output, text="إضافة صفحة ملخص",
                        variable=self.summary).pack(anchor="e", padx=8, pady=3)
        ttk.Checkbutton(output, text="إنشاء تقرير الفحص",
                        variable=self.check_report).pack(anchor="e", padx=8, pady=(3, 6))
        ttk.Button(tab, text="حفظ كافتراضي", command=self.save_defaults).pack(
            anchor="e", padx=8, pady=4)

    def make_listbox(self, parent, height):
        wrap = ttk.Frame(parent)
        wrap.pack(fill="both", expand=True, padx=6, pady=6)
        lb = tk.Listbox(wrap, selectmode="multiple", exportselection=False, height=height,
                        font=self.tree_font, justify="right")
        sb = ttk.Scrollbar(wrap, orient="vertical", command=lb.yview)
        lb.configure(yscrollcommand=sb.set)
        sb.pack(side="left", fill="y")
        lb.pack(side="right", fill="both", expand=True)
        return lb

    # ---------------------------------------------------------- file loading
    def refresh_recent(self):
        self.recent_box.set_options(mp.load_recent())

    def on_drop(self, event):
        for p in self.tk.splitlist(event.data):
            if os.path.splitext(p)[1].lower() in EXTS:
                self.open_path(p)
                return
        self.dialog(messagebox.showinfo, "تنبيه", "النوع غير مدعوم. المدعوم: " + " ".join(EXTS))

    def pick_excel(self):
        path = filedialog.askopenfilename(
            filetypes=[("Excel / CSV", "*.xlsx *.xlsm *.xls *.csv *.tsv *.txt"), ("All", "*.*")])
        if path:
            self.open_path(path)

    def open_path(self, path, on_loaded=None):
        return self.start_load(path, on_loaded=on_loaded)

    def header_number(self):
        value = self.header_row.get().strip()
        if not value.isdecimal():
            raise ValueError("أدخل رقم صف صالحاً، أو 0 للاختيار التلقائي")
        return int(value)

    def reload_if_loaded(self):
        if not self.busy and self.loaded_path and self.header_row.get() != self.loaded_header_row:
            self.load_headers()

    def load_headers(self, use_default=False, on_loaded=None):
        if not self.loaded_path or self.busy:
            return False
        return self.start_load(self.loaded_path, self.sheet.get(), use_default, on_loaded)

    def start_load(self, path, sheet=None, use_default=False, on_loaded=None):
        if self.busy:
            return False
        try:
            header_row = self.header_number()
        except ValueError as error:
            self.restore_source_selection()
            self.dialog(messagebox.showerror, "خطأ", str(error))
            return False

        cfg = dict(self.cfg, header_row=header_row, strict_sheet=True)
        previous_sheet = self.loaded_sheet
        cancel = self.load_cancel = threading.Event()
        self.set_busy(True)
        self.progress.configure(mode="indeterminate")
        self.progress.start()
        self.cancel_load_btn.pack(before=self.status_label, anchor="e", padx=8, pady=3)
        self.status.set("جارٍ تحميل الورقة وفحصها...")

        def read():
            try:
                names = D.sheet_names(path, cancel.is_set)
                if not names:
                    raise ValueError("المصنف لا يحتوي على أوراق بيانات.")
                preferred = sheet or (previous_sheet if previous_sheet in names else names[0])
                candidates = [preferred] if sheet else [preferred, *(name for name in names if name != preferred)]
                reason = ""
                for selected in candidates:
                    info = mp.inspect_file(path, dict(cfg, sheet=selected), cancelled=cancel.is_set)
                    if not info["headers"]:
                        reason = reason or f"لا توجد عناوين في الصف {info['header_row']} من الورقة «{selected}»."
                    elif not info["workers"] and not any(info["issues"].values()):
                        reason = reason or f"لا توجد بيانات عاملين بعد صف العناوين في الورقة «{selected}»."
                    else:
                        self.q.put(("loaded", (path, selected, header_row, names, info, use_default, on_loaded)))
                        return
                raise ValueError(reason)
            except LoadCancelled:
                self.q.put(("load_failed", None))
            except Exception as error:
                self.q.put(("load_failed", str(error)))

        threading.Thread(target=read, daemon=True).start()
        return True

    def cancel_load(self):
        if self.load_cancel:
            self.load_cancel.set()
            self.status.set("جارٍ إلغاء تحميل الورقة...")

    def restore_source_selection(self):
        self.excel.set(self.loaded_path)
        self.sheet.set(self.loaded_sheet)
        self.header_row.set(self.loaded_header_row)

    def finish_load(self, outcome=None, error=None):
        cancelled = self.load_cancel.is_set()
        self.load_cancel = None
        self.cancel_load_btn.pack_forget()
        self.progress.stop()
        self.progress.configure(mode="determinate", value=0)
        self.set_busy(False)
        if cancelled or outcome is None:
            self.restore_source_selection()
            if error and not cancelled:
                self.status.set(f"تعذر تحميل الورقة: {error}")
                self.dialog(messagebox.showerror, "خطأ", f"تعذر تحميل الورقة:\n{error}")
            else:
                self.status.set("تم إلغاء تحميل الورقة")
            return
        path, sheet, header_row, names, info, use_default, on_loaded = outcome
        self.sheet_box.set_options(names)
        self.accept_source(path, sheet, header_row, info, use_default)
        mp.add_recent(path)
        self.refresh_recent()
        if on_loaded:
            on_loaded()

    def accept_source(self, path, sheet, header_row, info, use_default=False):
        same_workbook = path == self.loaded_path
        lay = {k: self.cfg.get(k) for k in mp.LAYOUT_KEYS}
        selections = [self.cfg.get("required") or [], self.cfg.get("summary_fields") or []]
        if same_workbook:
            lay = self.collect_layout()
            selections = [[self.list_headers[i] for i in lb.curselection()]
                          for lb in (self.req_list, self.sum_list)]
        if use_default:
            lay = {}
        lay.pop("one_page", None)
        self.headers = list(info["headers"])
        self.source_info = info
        self.apply_layout(lay)
        self.refresh_header_lists(selections)
        self.loaded_path, self.loaded_sheet, self.loaded_header_row = path, sheet, str(header_row)
        self.excel.set(path)
        self.sheet.set(sheet)
        self.header_row.set(str(header_row))
        count = sum(h != mp.NAME_COL for h in self.headers)
        issues = sum(map(len, info["issues"].values()))
        self.review_btn.configure(state="normal")
        self.status.set(f"الورقة «{info['sheet']}» — {count} حقل، {len(info['workers'])} عامل "
                        f"— صف العناوين {info['header_row']} "
                        f"({'تلقائي' if info['header_auto'] else 'يدوي'})"
                        + (f" — {issues} ملاحظة في مراجعة الورقة" if issues else ""))

    def source_details(self, info):
        lines = []
        if info["excel_filter"]:
            lines.append("تصفية Excel محفوظة. يعتمد الاستبعاد على الصفوف المخفية المحفوظة.")
        for issue, rows in info["issues"].items():
            if rows:
                lines.extend([f"{issue} ({len(rows)})", *rows[:100]])
                if len(rows) > 100:
                    lines.append(f"… {len(rows) - 100} ملاحظة أخرى في تقرير الفحص")
        if info["header_colors"]:
            lines.append(f"عناوين ذات لون تعبئة: {len(info['header_colors'])}")
        return lines

    def show_source_review(self):
        info = self.source_info
        workers = len(info["workers"])
        hidden = len(info["hidden_workers"])
        self.ask_choice("مراجعة الورقة",
                        f"الورقة «{info['sheet']}» — صف العناوين {info['header_row']}\n"
                        f"العاملون: {workers} — صفوف مخفية في Excel: {hidden}",
                        (("إغلاق", None),), fallback=None, details=self.source_details(info))

    def refresh_header_lists(self, selections):
        vals = [""] + self.headers
        for box in (self.sort1_box, self.sort2_box, self.split_box, self.profile_name_box):
            box.set_options(vals)
        self.list_headers = [h for h in self.headers if h != mp.NAME_COL]
        for lb, saved in zip((self.req_list, self.sum_list), selections):
            lb.delete(0, "end")
            lb.insert("end", *(self.display(header) for header in self.list_headers))
            for index, header in enumerate(self.list_headers):
                if header in saved:
                    lb.selection_set(index)

    # ---------------------------------------------------------------- tree
    def nid(self, kind):
        self._n += 1
        return f"{kind}{self._n}"

    def kind(self, iid):
        if iid == UNUSED:
            return "unused"
        return "group" if iid.startswith("g") else "field"

    def groups_ids(self):
        return [i for i in self.tree.get_children("") if i != UNUSED]

    def unused_index(self):
        return self.tree.index(UNUSED) if self.tree.exists(UNUSED) else "end"

    def add_group_node(self, title, columns=None, color=None, index=None):
        idx = index if index is not None else self.unused_index()
        iid = self.tree.insert("", idx, iid=self.nid("g"), text=self.display(title), open=True)
        self.tree_text[iid] = title
        self.gmeta[iid] = {"columns": columns, "color": color}
        self.refresh_row(iid)
        return iid

    def add_field_node(self, parent, header):
        iid = self.tree.insert(parent, "end", iid=self.nid("f"), text=self.display(header), tags=("field",))
        self.tree_text[iid] = header
        self.refresh_row(iid)
        return iid

    def refresh_row(self, iid):
        k = self.kind(iid)
        if k == "group":
            m = self.gmeta.get(iid, {})
            tags = ["group"]
            if m.get("color"):
                tag = "c" + m["color"].lstrip("#")
                tint = "#%02x%02x%02x" % mp.tint(tuple(int(m["color"].lstrip("#")[i:i + 2], 16) for i in (0, 2, 4)))
                self.tree.tag_configure(tag, background=tint, foreground=m["color"])
                tags = ["group", tag]
            self.tree.item(iid, values=(m.get("columns") or "—", m.get("color") or "", ""), tags=tags)
        elif k == "field":
            self.tree.item(iid, values=("", "", self.display(self.labels.get(self.tree_text[iid], ""))))

    def fill_tree(self, groups, unused):
        self.tree.delete(*self.tree.get_children(""))
        self.gmeta.clear()
        self.tree_text.clear()
        for g in groups:
            gid = self.add_group_node(g["title"], g.get("columns"), g.get("color"))
            for c in g["fields"]:
                self.add_field_node(gid, c)
        u = self.tree.insert("", "end", iid=UNUSED, text=self.display(UNUSED_TITLE), tags=("unused",), open=True)
        for c in unused:
            self.add_field_node(u, c)

    def normalize_layout(self, lay):
        """layout dict -> ([{"title","fields","columns","color"}], unused) matched to the loaded headers"""
        hs = [h for h in self.headers if h != mp.NAME_COL]
        if not lay.get("groups"):
            groups, unused = mp.layout_for_editor(self.headers, {})
            return [{"title": t, "fields": c} for t, c in groups], unused
        hset, used, out = set(hs), set(), []
        for g in lay["groups"]:
            cols = [c for c in dict.fromkeys(g.get("fields", [])) if c in hset and c not in used]
            used.update(cols)
            out.append({"title": g.get("title", ""), "fields": cols,
                        "columns": g.get("columns"), "color": g.get("color")})
        hidden = [h for h in hs if h in set(lay.get("hidden") or []) and h not in used]
        new = [h for h in hs if h not in used and h not in hidden]
        if new:
            for g in out:
                if g["title"] == mp.OTHER_TITLE:
                    g["fields"] += new
                    break
            else:
                out.append({"title": mp.OTHER_TITLE, "fields": new, "columns": None, "color": None})
        return out, hidden

    def apply_layout(self, lay):
        groups, unused = self.normalize_layout(lay or {})
        self.labels = {k: v for k, v in (lay.get("labels") or {}).items() if v} if lay else {}
        self.masks = dict(lay.get("mask") or {}) if lay else {}
        if lay and "one_page" in lay:
            self.one_page.set(bool(lay["one_page"]))
        self.fill_tree(groups, unused)
        self.draw_masks()

    def collect_layout(self):
        groups, hidden = [], []
        for g in self.tree.get_children(""):
            fields = [self.tree_text[c] for c in self.tree.get_children(g)]
            if g == UNUSED:
                hidden = fields
            else:
                m = self.gmeta.get(g, {})
                groups.append({"title": self.tree_text[g], "fields": fields,
                               "columns": m.get("columns"), "color": m.get("color")})
        return {"groups": groups, "hidden": hidden,
                "labels": {k: v for k, v in self.labels.items() if v and k in self.headers},
                "mask": dict(self.masks), "one_page": bool(self.one_page.get())}

    # ------------------------------------------------------------ editing
    def move_step(self, d):
        sel = [i for i in self.tree.selection() if self.kind(i) != "unused"]
        if not sel:
            return
        if any(self.kind(i) == "group" for i in sel):
            sel = [i for i in sel if self.kind(i) == "group"]
        selected = set(sel)
        for parent in dict.fromkeys(self.tree.parent(iid) for iid in sel):
            siblings = [iid for iid in self.tree.get_children(parent) if iid != UNUSED]
            for index in (range(1, len(siblings)) if d < 0 else range(len(siblings) - 2, -1, -1)):
                neighbor = index + d
                if siblings[index] in selected and siblings[neighbor] not in selected:
                    self.tree.move(siblings[index], parent, neighbor)
                    siblings[index], siblings[neighbor] = siblings[neighbor], siblings[index]
        self.tree.see(sel[0])

    def ask_group(self):
        groups = [(i, self.tree_text[i]) for i in self.groups_ids()]
        if not groups:
            self.dialog(messagebox.showinfo, "تنبيه", "أنشئ مجموعة أولاً")
            return None
        win = tk.Toplevel(self)
        win.title("اختر المجموعة")
        win.transient(self)
        lb = tk.Listbox(win, font=self.tree_font, height=min(14, len(groups)), justify="right",
                        exportselection=False)
        for _, t in groups:
            lb.insert("end", self.display(t))
        lb.pack(padx=10, pady=10, fill="both", expand=True)
        res = {}

        def ok(_=None):
            if lb.curselection():
                res["id"] = groups[lb.curselection()[0]][0]
            win.destroy()
        lb.bind("<Double-1>", ok)
        ttk.Button(win, text="موافق", command=ok).pack(pady=(0, 10))
        self.decorate(win)
        win.grab_set()
        self.wait_window(win)
        return res.get("id")

    def move_to_group(self):
        fields = [i for i in self.tree.selection() if self.kind(i) == "field"]
        if not fields:
            self.dialog(messagebox.showinfo, "تنبيه", "اختر حقلاً أو أكثر أولاً")
            return
        gid = self.ask_group()
        if gid:
            for f in fields:
                self.tree.move(f, gid, "end")

    def hide_selected(self):
        for f in [i for i in self.tree.selection() if self.kind(i) == "field"]:
            self.tree.move(f, UNUSED, "end")

    def new_group(self):
        fields = [i for i in self.tree.selection() if self.kind(i) == "field"]
        name = self.dialog(simpledialog.askstring, "مجموعة جديدة", "اسم المجموعة:", parent=self)
        if name and name.strip():
            g = self.add_group_node(name.strip())
            for f in fields:
                self.tree.move(f, g, "end")
            self.tree.selection_set(g)
            self.tree.see(g)

    def selected_groups(self):
        return [i for i in self.tree.selection() if self.kind(i) == "group"]

    def rename_group(self):
        sel = self.selected_groups()
        if not sel:
            return
        old = self.tree_text[sel[0]]
        name = self.dialog(simpledialog.askstring, "إعادة تسمية", "الاسم الجديد:", initialvalue=old, parent=self)
        if name and name.strip():
            self.tree_text[sel[0]] = name.strip()
            self.tree.item(sel[0], text=self.display(name.strip()))

    def delete_group(self):
        for g in self.selected_groups():
            for f in list(self.tree.get_children(g)):
                self.tree.move(f, UNUSED, "end")
            self.tree.delete(g)
            self.gmeta.pop(g, None)
            self.tree_text.pop(g, None)

    def reset_layout(self):
        if self.excel.get() and self.dialog(messagebox.askyesno, "تأكيد", "العودة إلى المجموعات الافتراضية؟"):
            self.load_headers(use_default=True)

    def set_columns(self):
        sel = self.selected_groups()
        if not sel:
            self.dialog(messagebox.showinfo, "تنبيه", "اختر مجموعة أولاً")
            return
        cur = self.gmeta[sel[0]].get("columns") or 0
        n = self.dialog(simpledialog.askinteger, "أعمدة المجموعة", "عدد الأعمدة (0 = حسب الإعداد العام):",
                                    initialvalue=cur, minvalue=0, maxvalue=6, parent=self)
        if n is not None:
            for g in sel:
                self.gmeta[g]["columns"] = n or None
                self.refresh_row(g)

    def set_color(self):
        sel = self.selected_groups()
        if not sel:
            self.dialog(messagebox.showinfo, "تنبيه", "اختر مجموعة أولاً")
            return
        _, hexcolor = colorchooser.askcolor(parent=self, title="لون المجموعة")
        if hexcolor:
            for g in sel:
                self.gmeta[g]["color"] = hexcolor
                self.refresh_row(g)

    def clear_color(self):
        for g in self.selected_groups():
            self.gmeta[g]["color"] = None
            self.refresh_row(g)

    def set_label(self):
        fields = [i for i in self.tree.selection() if self.kind(i) == "field"]
        if not fields:
            self.dialog(messagebox.showinfo, "تنبيه", "اختر حقلاً أولاً")
            return
        header = self.tree_text[fields[0]]
        new = self.dialog(simpledialog.askstring, "التسمية المطبوعة",
                                     f"الاسم الذي يظهر في الـ PDF بدل «{header}»\n(اتركه فارغاً لاستخدام الاسم الأصلي):",
                                     initialvalue=self.labels.get(header, ""), parent=self)
        if new is not None:
            if new.strip():
                self.labels[header] = new.strip()
            else:
                self.labels.pop(header, None)
            self.refresh_row(fields[0])

    # ------------------------------------------------------- drag & drop
    def on_press(self, e):
        iid = self.tree.identify_row(e.y)
        self.drag = (iid, e.x, e.y) if iid else None

    def on_release(self, e):
        if self.busy or not self.drag:
            return
        src, x0, y0 = self.drag
        self.drag = None
        if abs(e.x - x0) + abs(e.y - y0) < 6:
            return
        tgt = self.tree.identify_row(e.y)
        if not tgt or tgt == src or self.kind(src) == "unused":
            return
        selected = set(self.tree.selection())
        if src not in selected:
            selected = {src}
        if self.kind(src) == "group":
            items = [group for group in self.groups_ids() if group in selected]
            if self.kind(tgt) == "field":
                tgt = self.tree.parent(tgt)
            if tgt in items:
                return
            parent, before = "", tgt
        else:
            items = [field for group in self.tree.get_children()
                     for field in self.tree.get_children(group) if field in selected]
            if tgt in items:
                return
            parent, before = ((self.tree.parent(tgt), tgt) if self.kind(tgt) == "field"
                              else (tgt, None))
        self.tree.detach(*items)
        index = self.tree.index(before) if before else len(self.tree.get_children(parent))
        for offset, item in enumerate(items):
            self.tree.move(item, parent, index + offset)
        self.tree.selection_set(items)

    # ------------------------------------------------------------- presets
    def save_preset(self):
        name = self.dialog(simpledialog.askstring, "حفظ قالب", "اسم القالب:", initialvalue=self.preset_var.get(), parent=self)
        if name and name.strip():
            self.presets[name.strip()] = self.collect_layout()
            self.preset_box.set_options(sorted(self.presets))
            self.preset_var.set(name.strip())
            self.status.set(f"تم حفظ القالب «{name.strip()}» — اضغط «حفظ كافتراضي» ليبقى بعد إغلاق البرنامج")

    def use_preset(self):
        lay = self.presets.get(self.preset_var.get())
        if lay and self.headers:
            self.apply_layout(lay)
            self.status.set(f"تم تطبيق القالب «{self.preset_var.get()}»")

    def delete_preset(self):
        name = self.preset_var.get()
        if name in self.presets and self.dialog(messagebox.askyesno, "تأكيد", f"حذف القالب «{name}»؟"):
            self.presets.pop(name)
            self.preset_box.set_options(sorted(self.presets))
            self.preset_var.set("")

    def export_layout(self):
        if not self.tree.get_children(""):
            return
        path = filedialog.asksaveasfilename(defaultextension=".json", filetypes=[("Layout", "*.json")],
                                            initialfile=(self.preset_var.get() or "layout") + ".json")
        if path:
            data = {"version": 1, "name": self.preset_var.get(), "layout": self.collect_layout()}
            try:
                with open(path, "w", encoding="utf-8") as f:
                    json.dump(data, f, ensure_ascii=False, indent=2)
            except OSError as error:
                self.dialog(messagebox.showerror, "خطأ", str(error))
                return
            self.status.set(f"تم تصدير التخطيط إلى {path}")

    def import_layout(self):
        if not self.headers:
            self.dialog(messagebox.showinfo, "تنبيه", "اختر ملف Excel أولاً")
            return
        path = filedialog.askopenfilename(filetypes=[("Layout", "*.json"), ("All", "*.*")])
        if not path:
            return
        try:
            lay = mp.read_layout_file(path)
        except Exception as e:
            self.dialog(messagebox.showerror, "خطأ", f"ملف التخطيط غير صالح:\n{e}")
            return
        self.apply_layout(lay)
        name = os.path.splitext(os.path.basename(path))[0]
        if self.dialog(messagebox.askyesno, "قالب", f"حفظ هذا التخطيط ضمن القوالب باسم «{name}»؟"):
            self.presets[name] = self.collect_layout()
            self.preset_box.set_options(sorted(self.presets))
            self.preset_var.set(name)
        self.status.set(f"تم استيراد التخطيط من {path}")

    # ------------------------------------------------------ sort / filter
    def draw_filters(self):
        self.filter_tree.delete(*self.filter_tree.get_children(""))
        for fl in self.filters:
            self.filter_tree.insert("", "end", text=self.display(fl["field"]),
                                    values=(self.display(D.OPS.get(fl["op"], fl["op"])),
                                            self.display(fl.get("value", ""))))

    def add_filter(self):
        if not self.headers:
            self.dialog(messagebox.showinfo, "تنبيه", "اختر ملف Excel أولاً")
            return
        win = tk.Toplevel(self)
        win.title("شرط جديد")
        win.transient(self)
        field, op, val = tk.StringVar(), tk.StringVar(value=D.OPS["equals"]), tk.StringVar()
        for label, widget in (
            ("الحقل", self.choice(win, textvariable=field, values=self.headers, width=40, justify="right")),
            ("الشرط", self.choice(win, textvariable=op, values=list(D.OPS.values()), width=40,
                                   state="readonly", justify="right")),
            ("القيمة (للقائمة افصل بـ |)", ttk.Entry(win, textvariable=val, width=43, justify="right")),
        ):
            ttk.Label(win, text=label, font=self.font).pack(anchor="e", padx=10, pady=(8, 0))
            widget.pack(padx=10, pady=2)

        def ok():
            if field.get():
                key = next(k for k, v in D.OPS.items() if v == op.get())
                self.filters.append({"field": field.get(), "op": key, "value": val.get()})
                self.draw_filters()
            win.destroy()
        ttk.Button(win, text="موافق", command=ok).pack(pady=10)
        self.decorate(win)
        win.grab_set()

    def del_filter(self):
        indices = sorted((self.filter_tree.index(iid) for iid in self.filter_tree.selection()), reverse=True)
        for index in indices:
            self.filters.pop(index)
        self.draw_filters()

    # ------------------------------------------------------------ masks
    def draw_masks(self):
        self.mask_tree.delete(*self.mask_tree.get_children(""))
        self.mask_keys = list(self.masks)
        for key in self.mask_keys:
            self.mask_tree.insert("", "end", text=self.display(key), values=(self.masks[key],))

    def add_mask(self):
        if not self.headers:
            self.dialog(messagebox.showinfo, "تنبيه", "اختر ملف Excel أولاً")
            return
        win = tk.Toplevel(self)
        win.title("قناع جديد")
        win.transient(self)
        field, keep = tk.StringVar(), tk.IntVar(value=4)
        ttk.Label(win, text="الحقل", font=self.font).pack(anchor="e", padx=10, pady=(8, 0))
        self.choice(win, textvariable=field, values=self.headers, width=40, justify="right").pack(padx=10, pady=2)
        ttk.Label(win, text="عدد الخانات الأخيرة الظاهرة", font=self.font).pack(anchor="e", padx=10, pady=(8, 0))
        ttk.Spinbox(win, from_=0, to=20, textvariable=keep, width=6).pack(anchor="e", padx=10, pady=2)

        def ok():
            if field.get():
                self.masks[field.get()] = int(keep.get())
                self.draw_masks()
            win.destroy()
        ttk.Button(win, text="موافق", command=ok).pack(pady=10)
        self.decorate(win)
        win.grab_set()

    def del_mask(self):
        for iid in self.mask_tree.selection():
            self.masks.pop(self.mask_keys[self.mask_tree.index(iid)], None)
        self.draw_masks()

    # ----------------------------------------------------------- settings
    def current_cfg(self):
        cfg = dict(self.cfg)
        lay = self.collect_layout() if self.tree.get_children("") else {}
        cfg.update(lay)
        cfg.update(
            css="" if os.path.abspath(self.css.get()) == mp.resolve_css({}) else self.css.get(),
            hide_empty=bool(self.hide_empty.get()),
            sheet=self.sheet.get(),
            fields=[],
            page_size=self.page_size.get(),
            columns=int(self.profile_columns.get()) if self.profile_columns_box.current() > 0 else None,
            profile_name_column=self.profile_name_column.get(),
            header_row=self.header_number(),
            check_report=bool(self.check_report.get()),
            export_per_worker=bool(self.export_per_worker.get()),
            include_hidden_rows=bool(self.include_hidden_rows.get()),
            group_by_header_color=bool(self.group_by_header_color.get()),
            one_page=bool(self.one_page.get()),
            summary=bool(self.summary.get()),
            summary_fields=[self.list_headers[i] for i in self.sum_list.curselection()],
            required=[self.list_headers[i] for i in self.req_list.curselection()],
            check_lists=bool(self.check_lists.get()),
            lists_sheet=self.lists_sheet.get() or "خيارات",
            sort_by=[k for k in (self.sort1.get(), self.sort2.get()) if k],
            sort_desc=bool(self.sort_desc.get()),
            filters=list(self.filters),
            split_by=self.split_by.get(),
            mask=dict(self.masks),
            mask_char=self.mask_char.get() or "•",
            pdf_password=self.password.get(),
            pdf_no_copy=bool(self.no_copy.get()),
            pdf_no_print=bool(self.no_print.get()),
            presets=dict(self.presets),
            preset="",
            layout_file="",
        )
        return cfg

    def save_defaults(self):
        try:
            cfg = self.current_cfg()
            mp.save_settings(cfg)
        except (OSError, ValueError) as error:
            self.dialog(messagebox.showerror, "خطأ", str(error))
            return
        self.cfg = cfg
        self.status.set(f"تم حفظ الإعدادات والمجموعات والقوالب في {mp.SETTINGS_FILE}")

    def pick_css(self):
        path = filedialog.askopenfilename(initialdir=mp.APP_DIR / "styles",
                                           filetypes=[("CSS", "*.css"), ("All", "*.*")])
        if path:
            self.css.set(path)

    def edit_css(self):
        path = self.css.get()
        if not os.path.exists(path):
            self.dialog(messagebox.showwarning, "تنبيه", "ملف التصميم غير موجود")
            return
        self.open_file(path)
        self.status.set("عدّل الملف واحفظه ثم اضغط «إنشاء PDF» — يُقرأ التصميم عند كل إنشاء")

    def open_file(self, path):
        try:
            if sys.platform.startswith("win"):
                os.startfile(path)
                return
            command = "open" if sys.platform == "darwin" else "xdg-open"
            env = None
            if sys.platform.startswith("linux") and getattr(sys, "frozen", False):
                # The desktop viewer needs its own libraries, not the bundle's.
                env = os.environ.copy()
                original = env.get("LD_LIBRARY_PATH_ORIG")
                if original is None:
                    env.pop("LD_LIBRARY_PATH", None)
                else:
                    env["LD_LIBRARY_PATH"] = original
            process = subprocess.Popen([command, os.path.abspath(path)], env=env,
                                       stderr=subprocess.PIPE, text=True, errors="replace")
        except OSError as error:
            self.dialog(messagebox.showerror, "خطأ", f"تعذر فتح الملف:\n{error}")
            return

        def watch():
            _, error = process.communicate()
            if process.returncode:
                self.q.put(("open_error", error.strip() or path))

        threading.Thread(target=watch, daemon=True).start()

    def set_busy(self, active):
        self.busy = active
        self.config(cursor="watch" if active else "")
        if not active:
            for widget in self.busy_widgets:
                if isinstance(widget, ttk.Widget):
                    widget.state(("!disabled",))
                else:
                    widget.configure(state="normal")
            return

        self.busy_widgets = []

        def disable(parent):
            for widget in parent.winfo_children():
                if isinstance(widget, (ttk.Entry, ttk.Button, ttk.Checkbutton, ttk.Treeview)):
                    if not widget.instate(("disabled",)):
                        widget.state(("disabled",))
                        self.busy_widgets.append(widget)
                elif isinstance(widget, tk.Listbox) and widget.cget("state") == "normal":
                    widget.configure(state="disabled")
                    self.busy_widgets.append(widget)
                disable(widget)

        self.focus_set()
        for parent in (self.file_bar, self.sheet_bar, self.actions_panel, self.notebook):
            disable(parent)

    def export_choice(self, paths):
        return self.ask_choice("ملفات موجودة", f"يوجد {len(paths)} ملف PDF بالأسماء المطلوبة.", (
            ("الاحتفاظ بها وترقيم الملفات الجديدة", "keep"), ("استبدال الملفات", "replace"),
            ("إلغاء", "cancel")), fallback="cancel",
            details=[os.path.basename(path) for path in paths])

    def confirm_export(self, preview):
        info = preview["info"]
        hidden = len(info["hidden_workers"])
        message = (f"الورقة «{info['sheet']}» — صف العناوين {info['header_row']}\n"
                   f"سيتم تصدير {preview['count']} من {preview['total']} عامل — {len(preview['files'])} ملف PDF\n"
                   f"صفوف Excel المخفية: {hidden} — المضمّنة في التصدير: {preview['hidden_included']}")
        lines = self.source_details(info)
        if preview["color_enabled"]:
            lines.append(f"مجموعات حسب لون العناوين: {preview['color_groups']}")
        lines.extend(["ملفات PDF الناتجة", *(os.path.basename(path) for path in preview["files"])])
        return self.ask_choice("مراجعة التصدير", message, (("إنشاء PDF", True), ("إلغاء", False)),
                               fallback=False, details=lines)

    def choose_source_column(self, field, candidates, actions):
        titles = "، ".join(actions)
        win = tk.Toplevel(self)
        win.title("اختيار عمود Excel")
        win.transient(self)
        ttk.Label(win, text=self.display(f"اختر عمود الحقل «{field}» للعملية: {titles}")).pack(padx=14, pady=10)
        values = [f"{item['column']} — {item['heading']}" for item in candidates]
        columns = [item["column"] for item in candidates]
        if actions == ["الإخفاء"]:
            values.insert(0, "إخفاء جميع الأعمدة المطابقة")
            columns.insert(0, "*")
        choice = self.choice(win, values=values, state="readonly", width=48, justify="right")
        choice.pack(padx=14, pady=6)
        result = None

        def select():
            nonlocal result
            index = choice.current()
            if index >= 0:
                result = columns[index]
                win.destroy()

        controls = ttk.Frame(win)
        controls.pack(pady=(0, 10))
        ttk.Button(controls, text=self.display("استخدام العمود"), command=select).pack(side="right", padx=4)
        ttk.Button(controls, text=self.display("إلغاء"), command=win.destroy).pack(side="right", padx=4)
        win.bind("<Return>", lambda event: select())
        win.bind("<Escape>", lambda event: win.destroy())
        win.wait_visibility()
        win.grab_set()
        choice.focus_set()
        self.wait_window(win)
        return result

    def ask_choice(self, title, message, choices, fallback, details=()):
        win = tk.Toplevel(self)
        win.title(title)
        win.transient(self)
        result = fallback

        def choose(value):
            nonlocal result
            result = value
            win.destroy()

        ttk.Label(win, text=self.display(message), justify="right").pack(padx=16, pady=12)
        if details:
            frame = ttk.Frame(win)
            frame.pack(fill="both", expand=True, padx=12, pady=(0, 8))
            text = tk.Text(frame, width=78, height=min(14, len(details)), wrap="none", font=self.font)
            vertical = ttk.Scrollbar(frame, command=text.yview)
            horizontal = ttk.Scrollbar(frame, orient="horizontal", command=text.xview)
            text.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
            vertical.pack(side="left", fill="y")
            horizontal.pack(side="bottom", fill="x")
            text.pack(fill="both", expand=True)
            text.tag_configure("right", justify="right")
            text.insert("end", self.display("\n".join(details)), "right")
            text.configure(state="disabled")
        buttons = ttk.Frame(win)
        buttons.pack(padx=12, pady=(0, 12))
        first = None
        for label, value in choices:
            button = ttk.Button(buttons, text=self.display(label), command=lambda v=value: choose(v))
            button.pack(side="right", padx=3)
            if first is None:
                first = button
        win.bind("<Return>", lambda event: choose(choices[0][1]))
        win.bind("<Escape>", lambda event: choose(fallback))
        win.wait_visibility()
        win.grab_set()
        first.focus_set()
        self.wait_window(win)
        return result

    def close_window(self):
        if not self.busy:
            self.destroy()
            return
        if self.load_cancel:
            self.cancel_load()
            self.close_when_done = True
            return
        self.close_when_done = self.ask_choice("جارٍ إنشاء PDF", "ما زال إنشاء الملف جارياً.", (
            ("البقاء مفتوحاً", False), ("الإغلاق بعد انتهاء الإنشاء", True)), fallback=False)

    def start_job(self, out, cfg, preview=False):
        if self.busy:
            return
        self.set_busy(True)
        self.progress["value"] = 0
        self.status.set("جارٍ إنشاء المعاينة..." if preview else "جارٍ إنشاء الملف...")
        excel = self.loaded_path
        cfg = dict(cfg, strict_sheet=True)

        def ask_gui(message, *args):
            response = queue.Queue(maxsize=1)
            self.q.put((message, args, response))
            return response.get()

        def work():
            try:
                result = mp.run(excel, out, cfg, log=lambda message: None,
                                progress=lambda count, total: self.q.put(("p", count, total)),
                                resolve_conflicts=None if preview else lambda paths: ask_gui("conflict", paths),
                                confirm_export=None if preview else lambda view: ask_gui("export_review", view),
                                choose_column=lambda *args: ask_gui("source_column", *args))
                self.q.put(("done", result, preview))
            except Exception as error:
                self.q.put(("fail", str(error)))

        threading.Thread(target=work, daemon=True).start()

    def poll(self):
        try:
            while True:
                msg = self.q.get_nowait()
                if msg[0] == "p":
                    self.progress["maximum"] = max(1, msg[2])
                    self.progress["value"] = msg[1]
                elif msg[0] == "done":
                    self.done(msg[1], msg[2])
                elif msg[0] == "fail":
                    self.fail(msg[1])
                elif msg[0] == "loaded":
                    self.finish_load(outcome=msg[1])
                elif msg[0] == "load_failed":
                    self.finish_load(error=msg[1])
                elif msg[0] == "conflict":
                    msg[2].put(self.export_choice(*msg[1]))
                elif msg[0] == "export_review":
                    msg[2].put(self.confirm_export(*msg[1]))
                elif msg[0] == "source_column":
                    msg[2].put(self.choose_source_column(*msg[1]))
                elif msg[0] == "open_error":
                    self.dialog(messagebox.showerror, "خطأ", f"تعذر فتح الملف:\n{msg[1]}")
        except queue.Empty:
            pass
        if not self.busy and self.close_when_done:
            self.destroy()
            return
        self.after(100, self.poll)

    def need_file(self, action):
        if self.busy:
            return False
        path = self.excel.get().strip()
        if not path:
            self.dialog(messagebox.showwarning, "تنبيه", "اختر ملف Excel أولاً")
            return False
        if path != self.loaded_path:
            self.open_path(path, on_loaded=action)
            return False
        if self.header_row.get() != self.loaded_header_row:
            self.load_headers(on_loaded=action)
            return False
        groups = self.collect_layout()["groups"] if self.tree.get_children("") else []
        if not any(group["fields"] for group in groups):
            self.dialog(messagebox.showwarning, "تنبيه", "لا توجد حقول في أي مجموعة")
            return False
        return True

    def generate(self):
        if not self.need_file(self.generate):
            return
        cfg = self.current_cfg()
        initialdir = os.path.dirname(self.loaded_path)
        if cfg["export_per_worker"]:
            out = filedialog.askdirectory(initialdir=initialdir, title="اختر مجلد ملفات العاملين")
        else:
            out = filedialog.asksaveasfilename(
                defaultextension=".pdf", filetypes=[("PDF", "*.pdf")], confirmoverwrite=False,
                initialfile=os.path.splitext(os.path.basename(self.loaded_path))[0] + "_profiles.pdf",
                initialdir=initialdir)
        if out:
            self.start_job(out, cfg)

    def preview(self):
        if not self.need_file(self.preview):
            return
        cfg = self.current_cfg()
        cfg.update(limit_rows=1, check_report=False, pdf_password="", split_by="")
        folder = tempfile.mkdtemp(prefix="muarrif-")
        out = folder if cfg["export_per_worker"] else os.path.join(folder, "preview.pdf")
        self.start_job(out, cfg, preview=True)

    def done(self, res, preview):
        self.set_busy(False)
        if res.get("cancelled"):
            self.status.set("تم إلغاء إنشاء الملف")
            return
        self.progress["value"] = self.progress["maximum"]
        files = res["files"]
        if preview:
            self.status.set("تم إنشاء المعاينة (أول عامل بعد الفرز والتصفية) — جارٍ فتحها")
            if files:
                self.open_file(files[0])
            return
        self.last_pdf = files[0] if files else None
        self.last_export_folder = res.get("folder")
        opener = "فتح المجلد" if self.last_export_folder else "فتح الملف"
        self.open_btn.config(state="normal" if files else "disabled", text=self.display(opener))
        self.report_path = res.get("report")
        self.report_btn.config(state="normal" if self.report_path else "disabled")
        n = sum(res["counts"].values()) if res.get("counts") else 0
        parts = []
        if self.last_export_folder:
            parts.append(f"تم إنشاء {len(files)} ملف PDF في المجلد: {self.last_export_folder}")
        elif files:
            parts.append(f"تم إنشاء {len(files)} ملف PDF" if len(files) > 1 else f"تم إنشاء الملف: {files[0]}")
        if self.report_path:
            parts.append(f"تقرير الفحص: {n} ملاحظة" + (" (راجعه)" if n else ""))
        self.status.set(" — ".join(parts) or "تم")

    def fail(self, msg):
        self.set_busy(False)
        self.status.set("فشل: " + msg)
        self.dialog(messagebox.showerror, "خطأ", msg)

    def open_pdf(self):
        target = self.last_export_folder or self.last_pdf
        if target:
            self.open_file(target)

    def open_report(self):
        if self.report_path:
            self.open_file(self.report_path)


if __name__ == "__main__":
    app = App()
    app.mainloop()
