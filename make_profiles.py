#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Generate ONE interactive PDF with a profile page per worker from an Excel file.

Usage:
    python make_profiles.py workers.xlsx
    python make_profiles.py workers.xlsx -o profiles.pdf
    python make_profiles.py workers.xlsx --sheet "حالي" --font C:/Windows/Fonts/arial.ttf

Features:
  * Index page(s) at the start listing every worker (click a name -> jumps to the profile)
  * Every profile page has a "back to index" link
  * PDF bookmarks/outline panel (one entry per worker)
  * Arabic (RTL) text with correct shaping
  * Reads the headers from row 1 automatically: if you add/rename columns,
    they still appear in the profile (under "other data") with no code change.

Install once:
    pip install fpdf2 openpyxl uharfbuzz
"""
import argparse
import datetime as dt
from dataclasses import dataclass
from functools import partial
import os
from random import Random
import sys
import tempfile
from itertools import chain
from pathlib import Path

import openpyxl
from fpdf import FPDF
from fpdf.enums import XPos, YPos

from css_style import Style
import data_tools as D

# --------------------------------------------------------------------------
# 1) Profile layout: section title -> list of column headers (exact Excel text)
#    Headers not listed here are put automatically in the last section.
# --------------------------------------------------------------------------
SECTIONS = [
    ("البيانات الشخصية", [
        "الاسم الاول", "اسم الاب", "الكنية", "اسم ونسبة الام", "الجنس",
        "تاريخ الولادة", "مكان الولادة", "الرقم الوطني", "الجنسية",
        "زمرة الدم", "النفوس", "القيد", "الخانه",
    ]),
    ("بيانات الاتصال والسكن", [
        "الموبايل", "موبايل بديل", "هاتف المنزل", "هاتف عمل", "السكن الحالي",
    ]),
    ("الوضع الوظيفي", [
        "الفئة", "رقم شام كاش", "العمل المسند إليه (المسمى الوظيفي الحالي)",
        "مكان العمل (القسم )", "حالة العامل الوظيفية", "مثبت / عقد",
        "نوع التعين", "قانون التعيين", "خاضع للزيادة النوعية", "النقاط",
        "الاجازات", "النقابة", "عدد المباشرات", "الفرز", "السجل", "البصمة",
    ]),
    ("جهة العمل", [
        "الجهة(الوزارة) التابع لها", "المديرية التي يتبع لها",
        "محافظة العمل", "مكان العمل",
    ]),
    ("تواريخ وقرارات التعيين", [
        "رقم قرار التعيين", "تاريخ قرار التعيين( العقد أو التثبيت)",
        "رقم أول عقد", "تاريخ أول عقد (أو قبل التثبيت)",
        "تاريخ المباشرة بالمديرية", "تاريخ المباشرة بمشفى ابن رشد",
        "تاريخ آخر مباشرة بمشفى ابن رشد (في حال تعددها)",
    ]),
    ("المؤهلات العلمية", [
        "آخر مؤهل علمي تم تعيينه على أساسه", "الشهادة حسب التعيين",
        "عام التخرج", "شهادة الاختصاص",
    ]),
    ("الوضع العائلي", [
        "الوضع العائلي", "عدد الأولاد", "عمل الزوج", "عمل الأب",
        "عدد الأخوة", "عدد الأخوات",
    ]),
    ("الإعاقة", ["وجود اعاقة", "نوع الاعاقة"]),
    ("ملاحظات", ["ملاحظات"]),
]
OTHER_TITLE = "بيانات أخرى"
LONG_FIELDS = {"ملاحظات"}          # shown full width
NAME_COL = "الاسم الثلاثي"
SUBTITLE_COLS = ["العمل المسند إليه (المسمى الوظيفي الحالي)", "مكان العمل (القسم )"]
INDEX_EXTRA_COLS = ["العمل المسند إليه (المسمى الوظيفي الحالي)", "مكان العمل (القسم )"]
ID_COLS = ["الرقم الوطني"]          # always keep as text (no 1.2E+10 etc.)

# folder of the program: next to the .py files, or next to the .exe when bundled with PyInstaller
APP_DIR = (Path(sys.executable).resolve().parent if getattr(sys, "frozen", False)
           else Path(__file__).resolve().parent)

# design comes from style.css (see css_style.py); ST is loaded in run()
ST = Style.load()

FONT_CANDIDATES = [
    # (regular, bold)
    ("C:/Windows/Fonts/arial.ttf", "C:/Windows/Fonts/arialbd.ttf"),
    ("C:/Windows/Fonts/tahoma.ttf", "C:/Windows/Fonts/tahomabd.ttf"),
    ("C:/Windows/Fonts/segoeui.ttf", "C:/Windows/Fonts/segoeuib.ttf"),
    ("/Library/Fonts/Arial Unicode.ttf", None),
    ("/System/Library/Fonts/Supplemental/Arial.ttf",
     "/System/Library/Fonts/Supplemental/Arial Bold.ttf"),
    ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
     "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
    ("/usr/share/fonts/dejavu/DejaVuSans.ttf",
     "/usr/share/fonts/dejavu/DejaVuSans-Bold.ttf"),
    ("/usr/share/fonts/TTF/DejaVuSans.ttf", "/usr/share/fonts/TTF/DejaVuSans-Bold.ttf"),
]


def named_font(name):
    """'tajawal' / 'arial' / 'tahoma' / 'segoe ui' -> (regular, bold) paths, or None if not installed"""
    name = (name or "").strip().strip('"\'').lower()
    if name == "tajawal":                                   # bundled in the fonts folder
        reg, bold = APP_DIR / "fonts" / "Tajawal-Regular.ttf", APP_DIR / "fonts" / "Tajawal-Bold.ttf"
        if reg.exists():
            return str(reg), str(bold if bold.exists() else reg)
        return None
    keys = {"arial": ("arial.ttf", "arialbd.ttf", "Arial.ttf", "Arial Bold.ttf"),
            "tahoma": ("tahoma.ttf", "tahomabd.ttf"),
            "segoe ui": ("segoeui.ttf", "segoeuib.ttf"),
            "dejavu sans": ("DejaVuSans.ttf", "DejaVuSans-Bold.ttf")}.get(name)
    if not keys:
        return None
    dirs = ["C:/Windows/Fonts", "/Library/Fonts", "/System/Library/Fonts/Supplemental",
            "/usr/share/fonts/truetype/dejavu", "/usr/share/fonts/dejavu", "/usr/share/fonts/TTF"]
    for d in dirs:
        reg = Path(d) / keys[0]
        if not reg.exists() and len(keys) > 2:
            reg = Path(d) / keys[2]
        if reg.exists():
            bold = Path(d) / (keys[1] if reg.name == keys[0] else keys[3])
            return str(reg), str(bold if bold.exists() else reg)
    return None


def find_fonts(user_font=None, user_bold=None):
    """user_font: a .ttf path or a name (Tajawal, Arial, Tahoma, Segoe UI) or empty = automatic"""
    if user_font:
        if os.path.exists(user_font):
            return user_font, user_bold if user_bold and os.path.exists(user_bold) else user_font
        found = named_font(user_font)
        if found:
            return found
        print(f"تنبيه: الخط «{user_font}» غير موجود، سيتم اختيار خط تلقائي", file=sys.stderr)
    for f in sorted(APP_DIR.glob("*.ttf")):              # a font placed next to the program wins
        return str(f), str(f)
    for name in ("tajawal", "arial", "tahoma", "segoe ui", "dejavu sans"):
        found = named_font(name)
        if found:
            return found
    for reg, bold in FONT_CANDIDATES:
        if os.path.exists(reg):
            return reg, bold if bold and os.path.exists(bold) else reg
    raise RuntimeError("لم يتم العثور على خط يدعم العربية. مرّر خطاً عبر --font مسار_الخط.ttf")


# --------------------------------------------------------------------------
# 2) Excel reading
# --------------------------------------------------------------------------
def known_headers(cfg=None):
    """canonical header names the program knows (used to match spelling variants)"""
    cfg = cfg or {}
    known = []
    for _, cols in SECTIONS:
        known += cols
    known += [NAME_COL] + list(SUBTITLE_COLS) + list(DEFAULT_HIDDEN)
    for g in cfg.get("groups") or []:
        known += g.get("fields", [])
    known += list(cfg.get("hidden") or [])
    known += list((cfg.get("aliases") or {}).values())
    return list(dict.fromkeys(known))


def load_data(excel, cfg, cancelled=None):
    return D.load_table(excel, cfg.get("sheet") or None, int(cfg.get("header_row") or 0),
                        known_headers(cfg), cfg.get("aliases"), cfg.get("fuzzy_headers", True), cancelled,
                        strict_sheet=cfg.get("strict_sheet", False))


def worker_name(rec, name_column="", *, row_fallback=True):
    name = rec.get(name_column) or rec.get(NAME_COL, "")
    if not name:
        name = " ".join(x for x in (rec.get("الاسم الاول", ""),
                                    rec.get("اسم الاب", ""),
                                    rec.get("الكنية", "")) if x)
    return name or (f"(بدون اسم - صف {rec['_row']})" if row_fallback else "")


# --------------------------------------------------------------------------
# 3) PDF
# --------------------------------------------------------------------------
def fill_rect(pdf, color, x, y, w, h):
    if color:
        pdf.set_fill_color(*color)
        pdf.rect(x, y, w, h, style="F")


def raised_panel(pdf, x, y, width, height, face, edge):
    """Layer rounded shapes to give the face a highlight and a shadow."""
    bevel = min(0.85, height / 5, width / 5)
    radius = min(2.6, height / 2, width / 2)
    for dx, dy, trim, rounding, color in (
        (0, 0, 0, radius, edge),
        (0, 0, bevel, radius, tint(face, 0.9)),
        (0.65 * bevel, 0.65 * bevel, 1.65 * bevel, radius - 0.65 * bevel, face),
    ):
        pdf.set_fill_color(*color)
        pdf.rect(x + dx, y + dy, width - trim, height - trim, style="F",
                 round_corners=True, corner_radius=rounding)


PROFILE_CREDIT = "أُنشئ باستخدام تطبيق مُعَرِّف، طوّره د. محمد علي حجار بمساعدة الذكاء الاصطناعي."


class ProfilePDF(FPDF):
    def __init__(self, font, bold, title, page_size):
        super().__init__(format=(148, 210) if page_size == "A5" else (210, 297))
        self.add_font("ar", "", font)
        self.add_font("ar", "B", bold)
        self.set_text_shaping(True, direction="rtl", script="arab", language="ara")
        self.set_auto_page_break(False)
        top, right, bottom, left = ST.margin("@page")
        if left + right > self.w - 50 or top + bottom > self.h - 50:
            raise ValueError("هوامش ملف التصميم لا تترك مساحة كافية في الصفحة")
        self.set_margins(left, top, right)
        self.bottom_mm = bottom
        self.page_background = ST.color("@page", "background", None)
        self.paper_grain = ST.color("@page", "grain-color", None)
        self.inner_rule = ST.color("@page", "inner-border-color", None)
        self.border_color = ST.color("@page", "border-color", None)
        self.border_radius = ST.mm("@page", "border-radius", 5)
        self.border_inset = 4
        self.inner_rule_gap = 1.8 if self.inner_rule else 0
        self.header_top = self.border_inset + 2 if self.border_color else 0
        self.footer_bottom = self.border_inset + self.inner_rule_gap + 1 if self.border_color else 2.7
        self.credit_size = ST.pt(".footer", "credit-font-size", 10)
        self.header_layout = ST.text(".header", "layout", "banner")
        self.field_layout = ST.text(".profile", "layout", "plain")
        self.index_layout = ST.text(".index", "layout", "list")
        self.set_title(title)
        self.set_creator("make_profiles.py")
        self.index_link = None                         # set later (page 1)
        self.current_worker = None
        self.profile_pages = set()
        self.profile_spacing = 1.0
        self.credit_left = self.l_margin
        self.credit_width = self.epw - 9

    def header(self):
        inset = self.border_inset
        width, height = self.w - 2 * inset, self.h - 2 * inset
        if self.page_background:
            with self.local_context(fill_color=self.page_background):
                self.rect(inset, inset, width, height, style="F",
                          round_corners=True, corner_radius=self.border_radius)
        if self.paper_grain:
            grain = Random(23)
            with self.local_context(draw_color=self.paper_grain, line_width=0.09):
                for _ in range(160):
                    x = grain.uniform(inset + 2, self.w - inset - 4)
                    y = grain.uniform(inset + 2, self.h - inset - 2)
                    self.line(x, y, x + grain.uniform(0.25, 1.65), y + grain.uniform(-0.2, 0.2))
        if self.border_color:
            with self.local_context(draw_color=self.border_color, line_width=0.4):
                self.rect(inset, inset, width, height, round_corners=True, corner_radius=self.border_radius)
        if self.inner_rule:
            gap = self.inner_rule_gap
            with self.local_context(draw_color=self.inner_rule, line_width=0.18):
                self.rect(inset + gap, inset + gap, width - 2 * gap, height - 2 * gap)
        if ST.text("@page", "watermark", "") == "syrian-eagle":
            # Keep the emblem's center on the left edge at either paper size.
            eagle_width = self.w * (190 / 148)
            self.image(str(APP_DIR / "styles" / "syrian-eagle-watermark.png"),
                       x=-eagle_width / 2, y=self.h * (56 / 210), w=eagle_width)
        rail = ST.color("@page", "right-rail-color", None)
        if rail:
            rail_x = self.w - 6
            fill_rect(self, rail, rail_x, 8, 1.8, self.h - 16)
            accent = ST.color("@page", "right-rail-accent-color", None)
            fill_rect(self, accent, rail_x, 8, 1.8, 17)

    def reserve_profile_footer(self):
        self.set_font("ar", "", self.credit_size)
        self.credit_line_height = max(3.3, self.font_size)
        lines = self.multi_cell(self.credit_width, self.credit_line_height, PROFILE_CREDIT,
                                align="C", dry_run=True, output="LINES")
        self.credit_height = len(lines) * self.credit_line_height
        self.bottom_mm = max(self.bottom_mm, self.credit_height + self.footer_bottom + 0.9)

    def footer(self):
        self.set_font("ar", "", ST.pt(".footer", "font-size", 8))
        self.set_text_color(*(ST.color(".footer", "color", (110, 110, 110)) or (110, 110, 110)))
        page = self.page_no()
        if page in self.profile_pages:
            y = self.h - self.credit_height - self.footer_bottom
            self.set_xy(self.credit_left, y)
            self.cell(9, self.credit_height, str(page), align="L")
            self.set_font("ar", "", self.credit_size)
            self.set_xy(self.credit_left + 9, y)
            self.multi_cell(self.credit_width, self.credit_line_height, PROFILE_CREDIT, align="C")
        else:
            footer_top = max(4.5, self.bottom_mm * 0.65)
            if self.inner_rule:
                footer_top = max(footer_top, self.footer_bottom + 3.5)
            self.set_y(-footer_top)
            self.cell(0, 5, str(page), align="C")

    def hline(self, y=None, color=(200, 210, 220)):
        y = y if y is not None else self.get_y()
        self.set_draw_color(*color)
        self.line(self.l_margin, y, self.w - self.r_margin, y)


def back_to_index_button(pdf, link, header_h, inset=0):
    scale = profile_header_scale()
    size = ST.pt(".back-button", "font-size", 9.5) * scale
    text = ST.text(".back-button", "content", "العودة إلى الفهرس")
    pdf.set_font("ar", "B", size)
    w = max(30 * scale, pdf.get_string_width(text) + 8 * scale)
    h = max(5.5 * scale, size * 0.68)
    x = pdf.l_margin + inset
    y = pdf.header_top + max(0.5 * scale, (header_h - h) / 2)
    bg = ST.color(".back-button", "background", (255, 255, 255))
    layout = ST.text(".back-button", "layout", "plain")
    if layout == "raised" and bg:
        raised_panel(pdf, x, y, w, h, bg, _c(".back-button", "border-color", (150, 163, 182)))
    elif layout == "rounded" and bg:
        pdf.set_fill_color(*bg)
        pdf.rect(x, y, w, h, style="F", round_corners=True, corner_radius=h / 2)
    elif bg:
        fill_rect(pdf, bg, x, y, w, h)
    pdf.set_xy(x, y)
    pdf.set_text_color(*(ST.color(".back-button", "color", (31, 78, 121)) or (31, 78, 121)))
    pdf.cell(w, h, text, align="C", link=link)
    return w


def profile_header_scale():
    return min(1.0, SCALE / 0.45)


def profile_header_height(pdf):
    height = ST.mm(".header", "height", 13.5)
    if pdf.profile_spacing < 1:
        text_height = (ST.pt(".header", "font-size", 16) * 0.45
                       + ST.pt(".header .subtitle", "font-size", 9.5) * 0.5)
        height = min(height, max(height * 0.72, text_height + 1.5))
    return height * profile_header_scale()


def profile_body_top(pdf):
    return pdf.header_top + profile_header_height(pdf) + 3 * pdf.profile_spacing * profile_header_scale()


def profile_header(pdf, name, subtitle, number, cont=False):
    pdf.profile_pages.add(pdf.page_no())
    hh = profile_header_height(pdf)
    top = pdf.header_top
    background = ST.color(".header", "background", (31, 78, 121))
    accent = _c(".index-rule", "border-color", (31, 78, 121))
    left, right = pdf.l_margin, pdf.w - pdf.r_margin
    scale = profile_header_scale()
    inset = 0
    name_inset = 0
    layout = pdf.header_layout

    if layout == "frame":
        fill_rect(pdf, background, left, top + 2 * scale, pdf.epw, hh - 3 * scale)
        pdf.set_draw_color(*accent)
        pdf.rect(left, top + 2 * scale, pdf.epw, hh - 3 * scale)
        inset = name_inset = 2
    elif layout == "tab":
        tab_inset = 34 * scale if pdf.index_link is not None else 0
        fill_rect(pdf, background, left + tab_inset, top + scale, pdf.epw - tab_inset, hh - scale)
        pdf.hline(top + hh, accent)
        name_inset = 2
    elif layout == "underline":
        pdf.hline(top + hh, accent)
        pdf.hline(top + hh - 1.1 * scale, accent)
    elif layout == "card" and background:
        pdf.set_fill_color(*background)
        pdf.rect(left, top + scale, pdf.epw, hh - scale, style="F",
                 round_corners=True, corner_radius=3 * scale)
        inset = name_inset = 3
    elif layout == "rail":
        fill_rect(pdf, background, left, top + scale, pdf.epw, hh - scale)
        fill_rect(pdf, accent, right - 2.2, top + scale, 2.2, hh - scale)
        inset, name_inset = 2, 5
    elif layout == "raised" and background:
        raised_panel(pdf, left, top + scale, pdf.epw, hh - scale, background,
                     _c(".header", "border-color", (150, 163, 182)))
        inset = name_inset = 3
    else:
        fill_rect(pdf, background, 0, top, pdf.w, hh)

    bw = (back_to_index_button(pdf, pdf.index_link, hh, inset * scale)
          if pdf.index_link is not None else 0)
    x = left + bw + (inset + 4) * scale
    wdt = right - name_inset * scale - x
    name_size = ST.pt(".header", "font-size", 16) * scale
    sub_size = ST.pt(".header .subtitle", "font-size", 9.5) * scale
    name_h, sub_h = name_size * 0.45, sub_size * 0.5
    y0 = top + max(0.4 * scale, (hh - name_h - (sub_h if subtitle else 0)) / 2)
    pdf.set_text_color(*(ST.color(".header", "color", (255, 255, 255)) or (255, 255, 255)))
    pdf.set_font("ar", "B", name_size)
    pdf.set_xy(x, y0)
    title = f"{number}. {name}" if pdf.index_link is not None else name
    fit_cell(pdf, wdt, name_h, title + ("  (تابع)" if cont else ""),
             "B", name_size, 8 * scale, "R")
    if subtitle:
        pdf.set_text_color(*(ST.color(".header .subtitle", "color", (255, 255, 255)) or (255, 255, 255)))
        pdf.set_font("ar", "", sub_size)
        pdf.set_xy(x, y0 + name_h)
        fit_cell(pdf, wdt, sub_h, subtitle, "", sub_size, 7 * scale, "R")
    pdf.set_y(profile_body_top(pdf))


def tint(color, k=0.88):
    """mix a colour with white (k = amount of white)"""
    return tuple(int(c + (255 - c) * k) for c in color)


def section_title_height(pdf):
    height = ST.mm(".section-title", "height", 8.5)
    if pdf.profile_spacing < 1:
        text_height = ST.pt(".section-title", "font-size", 16) * 25.4 / 72
        height = min(height, max(height * 0.72, text_height + 0.5))
    return height * SCALE


def section_title_gap(pdf):
    return 0.8 * pdf.profile_spacing * profile_header_scale()


def section_title(pdf, title, color=None):
    h = section_title_height(pdf)
    if color:
        bg = tint(color)
        fg = _c(".section-title", "group-text-color", color)
    else:
        bg = ST.color(".section-title", "background", (234, 241, 248))
        fg = ST.color(".section-title", "color", (31, 78, 121)) or (31, 78, 121)
    layout = ST.text(".section-title", "layout", "plain")
    if layout == "rounded" and bg:
        pdf.set_fill_color(*bg)
        pdf.rect(pdf.l_margin, pdf.get_y(), pdf.epw, h, style="F",
                 round_corners=True, corner_radius=2.2 * SCALE)
    elif layout == "raised" and bg:
        raised_panel(pdf, pdf.l_margin, pdf.get_y(), pdf.epw, h, bg,
                     _c(".section-title", "border-color", (150, 163, 182)))
    elif bg:
        pdf.set_fill_color(*bg)
    pdf.set_text_color(*fg)
    pdf.set_font("ar", "B", ST.pt(".section-title", "font-size", 16) * SCALE)
    pdf.set_x(pdf.l_margin)
    pdf.cell(pdf.epw, h, "  " + title + "  ", align="R",
             fill=bool(bg) and layout not in ("rounded", "raised"),
             new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    rule = ST.color(".section-title", "border-color", None)
    if rule and layout != "raised":
        pdf.hline(color=rule)
    pdf.ln(section_title_gap(pdf))


def empty_text():
    return ST.text(".value.empty", "content", "—")


def label_fit(pdf, label, width, field_width):
    """Prefer a single line in narrow columns when the title can stay readable."""
    size = LABEL_SIZE
    if field_width < pdf.epw and "\n" not in label:
        pdf.set_font("ar", "", size)
        available = width - 2 * pdf.c_margin
        text_width = pdf.get_string_width(label)
        if text_width <= available:
            return size, 1
        fitted = int(size * available / text_width * 100) / 100 if available > 0 else 0
        if fitted >= 8:
            return fitted, 1

    while True:
        pdf.set_font("ar", "", size)
        n = len(pdf.multi_cell(width, LABEL_H, label, dry_run=True,
                               output="LINES", align="R"))
        if n <= 2 or size <= 8:
            return size, max(1, min(n, 2)) if size > 8 else max(1, n)
        size -= 0.5


def value_size_for_label(label_size):
    if label_size >= LABEL_SIZE:
        return VAL_SIZE
    return max(min(9.0, VAL_SIZE), VAL_SIZE * label_size / LABEL_SIZE)


@dataclass(frozen=True)
class FieldGeometry:
    inset: float
    top: float
    bottom: float
    label_width: float
    value_width: float
    inline: bool

    def height(self, label_height, lines):
        value_height = LINE_H * max(1, lines)
        content = max(label_height, value_height) if self.inline else label_height + value_height
        return self.top + content + self.bottom

    def line_capacity(self, room, label_height):
        content = room - self.top - self.bottom
        if self.inline:
            return int(content // LINE_H) if content >= label_height else 0
        return int((content - label_height) // LINE_H)


def field_geometry(pdf, width):
    layout = pdf.field_layout
    padding = SCALE * pdf.profile_spacing
    if layout == "ledger":
        inset = padding
        label_width = width * 0.30 - inset
        return FieldGeometry(inset, 0.8 * padding, 1.8 * padding, label_width,
                             width - label_width - 3 * inset, True)
    inset, top, bottom = {
        "boxes": (1.3, 0.8, 2.4), "grid": (0.8, 0.4, 1.1),
        "cards": (2.8, 1.5, 4.6), "accent": (2.5, 1, 3.6), "raised": (2.3, 1.2, 3.7),
    }.get(layout, (0, 0, 2))
    inset, top, bottom = inset * padding, top * padding, bottom * padding
    inner_width = width - 2 * inset
    return FieldGeometry(inset, top, bottom, inner_width, inner_width, False)


def field_height(pdf, text, width, label=""):
    geometry = field_geometry(pdf, width)
    label_size, label_lines = label_fit(pdf, label, geometry.label_width, width)
    label_height = LABEL_H * label_lines
    pdf.set_font("ar", "", value_size_for_label(label_size))
    lines = pdf.multi_cell(geometry.value_width, LINE_H, text or empty_text(), dry_run=True,
                           output="LINES", align="R")
    return geometry.height(label_height, len(lines))


def draw_field(pdf, x, y, width, label, text, height):
    layout = pdf.field_layout
    geometry = field_geometry(pdf, width)
    size, lines = label_fit(pdf, label, geometry.label_width, width)
    label_height = LABEL_H * lines
    rule = ST.color(".field", "border-color", (200, 210, 220))
    background = ST.color(".field", "background", (248, 247, 250))
    accent = ST.color(".section-title", "color", (31, 78, 121))
    if rule:
        pdf.set_draw_color(*rule)
    if layout == "boxes":
        if rule:
            pdf.rect(x, y, width, height - SCALE)
            pdf.line(x, y + geometry.top + label_height,
                     x + width, y + geometry.top + label_height)
    elif layout == "grid":
        fill_rect(pdf, background, x, y, width, geometry.top + label_height)
        if rule:
            pdf.rect(x, y, width, height)
    elif layout == "cards":
        if background:
            pdf.set_fill_color(*background)
            pdf.rect(x, y, width, height - 2.2 * SCALE, style="DF" if rule else "F",
                     round_corners=True, corner_radius=2.5 * SCALE)
    elif layout == "raised" and background:
        raised_panel(pdf, x, y, width, height - 1.4 * SCALE, background, rule or (150, 163, 182))
    elif layout == "accent":
        fill_rect(pdf, background, x, y, width, height - 1.6 * SCALE)
        fill_rect(pdf, accent, x + width - SCALE, y, SCALE, height - 1.6 * SCALE)
    elif rule:
        line_y = y + height - 0.8 * SCALE * pdf.profile_spacing
        pdf.line(x, line_y, x + width, line_y)

    label_x = x + width - geometry.label_width - geometry.inset if geometry.inline else x + geometry.inset
    if geometry.inline and rule:
        divider = label_x - geometry.inset
        pdf.line(divider, y, divider, y + height - 0.8 * SCALE)
    pdf.set_xy(label_x, y + geometry.top)
    pdf.set_font("ar", "", size)
    pdf.set_text_color(*(ST.color(".label", "color", (110, 110, 110)) or (110, 110, 110)))
    pdf.multi_cell(geometry.label_width, LABEL_H, label, align="R")

    value_top = geometry.top if geometry.inline else geometry.top + label_height
    pdf.set_xy(x + geometry.inset, y + value_top)
    pdf.set_font("ar", "", value_size_for_label(size))
    selector = ".value" if text else ".value.empty"
    pdf.set_text_color(*(ST.color(selector, "color", (0, 0, 0)) or (0, 0, 0)))
    pdf.multi_cell(geometry.value_width, LINE_H, text or empty_text(), align="R")


def build_sections(headers):
    used = set()
    result = []
    for title, cols in SECTIONS:
        present = [c for c in cols if c in headers]
        used.update(present)
        if present:
            result.append((title, present))
    rest = [h for h in headers if h not in used and h != NAME_COL
            and h not in ("مدقق", "تسلسل مخصص")]
    if rest:
        result.append((OTHER_TITLE, rest))
    return result


def geom(pdf, ncol):
    gap = ST.mm(".profile", "column-gap", 3) * pdf.profile_spacing
    colw = (pdf.epw - gap * (ncol - 1)) / ncol
    xs = [pdf.w - pdf.r_margin - colw - k * (colw + gap) for k in range(ncol)]  # right -> left
    return colw, xs


def group_columns(title):
    n = (GROUP_OPTS.get(title) or {}).get("columns")
    try:
        n = int(n)
    except (TypeError, ValueError):
        n = 0
    return max(1, min(6, n)) if n else NCOL


def group_color(title):
    c = (GROUP_OPTS.get(title) or {}).get("color")
    if not c:
        return None
    parsed = Style._parse_color(str(c))
    return parsed or None


def iter_rows(items, ncol):
    """yield (is_long, [(label, text), ...]) following the same rules for measuring and drawing"""
    i = 0
    while i < len(items):
        if items[i][0] in LONG_FIELDS:
            yield True, [items[i]]
            i += 1
            continue
        group = []
        while i < len(items) and len(group) < ncol and items[i][0] not in LONG_FIELDS:
            group.append(items[i])
            i += 1
        yield False, group


def visible_items(rec, cols):
    return [(c, rec.get(c, "")) for c in cols if rec.get(c, "") or not HIDE_EMPTY]


def disp(label):
    return LABELS.get(label) or label


def missing_note(pdf, rec):
    """(text, height) of the 'required fields missing' line, or ('', 0)"""
    miss = rec.get("_missing") if SHOW_COMPLETE else None
    if not miss:
        return "", 0.0
    text = ST.text(".missing", "content", "حقول مطلوبة ناقصة:") + " " + "، ".join(disp(m) for m in miss)
    scale = profile_header_scale()
    pdf.set_font("ar", "", ST.pt(".missing", "font-size", 10) * scale)
    lines = pdf.multi_cell(pdf.epw, 5 * scale, text, dry_run=True, output="LINES", align="R")
    return text, (5.0 * max(1, len(lines)) + 1.5) * scale


def measure_worker(pdf, rec, sections, note_h):
    """height of a whole profile at the current scale (used by one-page mode)"""
    total = profile_body_top(pdf) + note_h
    full = pdf.epw
    gap = ST.mm(".profile", "section-gap", 1.5) * SCALE * pdf.profile_spacing
    next_gap = 0
    for title, cols in sections:
        items = visible_items(rec, cols)
        if not items:
            continue
        ncol = group_columns(title)
        colw, _ = geom(pdf, ncol)
        total += next_gap + section_title_height(pdf) + section_title_gap(pdf)
        for is_long, grp in iter_rows(items, ncol):
            w = full if is_long else colw
            total += max(field_height(pdf, t, w, disp(lab)) for lab, t in grp)
        next_gap = gap
    return total


def render_worker(pdf, rec, name, number, sections):
    subtitle = " - ".join(x for x in (rec.get(c, "") for c in SUBTITLE_COLS) if x)
    if SHOW_COMPLETE and rec.get("_pct") is not None:
        subtitle = (subtitle + "   |   " if subtitle else "") + f"اكتمال الحقول المطلوبة {rec['_pct']}%"

    if number > 1 or getattr(pdf, "summary_used", False):   # worker 1 may use the page after the index
        pdf.add_page()
    pdf.start_section(name, level=0)                   # bookmark + index entry
    pdf.current_worker = (number, name, subtitle)
    rec["_page"] = pdf.page_no()

    left, right = pdf.l_margin, pdf.r_margin
    bottom = pdf.h - pdf.bottom_mm

    def continue_profile():
        if ONE_PAGE:
            raise ValueError(f"تعذّر احتواء ملف «{name}» في صفحة واحدة (صف {rec['_row']}). "
                             "اختر صفحة أكبر، أو قلّل الحقول، أو أوقف خيار الصفحة الواحدة.")
        pdf.add_page()
        profile_header(pdf, name, subtitle, number, cont=True)

    try:
        note, note_h = missing_note(pdf, rec)
        if ONE_PAGE and measure_worker(pdf, rec, sections, note_h) > bottom:
            # Recover room from padding and margins before reducing the type.
            pdf.profile_spacing = 0.55
            pdf.set_left_margin(min(left, 8))
            pdf.set_right_margin(min(right, 9))
            scales = chain((percent / 100 for percent in range(100, 4, -5)),
                           (0.04, 0.03, 0.02, 0.01, 0.005, 0.0025, 0.00125))
            for scale in scales:
                set_scale(scale, line_spacing=0.88)
                note, note_h = missing_note(pdf, rec)
                if measure_worker(pdf, rec, sections, note_h) <= bottom:
                    break
            else:
                continue_profile()
        profile_header(pdf, name, subtitle, number)
        if note:
            scale = profile_header_scale()
            pdf.set_text_color(*(ST.color(".missing", "color", (176, 0, 32)) or (176, 0, 32)))
            pdf.set_font("ar", "", ST.pt(".missing", "font-size", 10) * scale)
            pdf.set_x(pdf.l_margin)
            pdf.multi_cell(pdf.epw, 5 * scale, note, align="R")
            pdf.set_y(pdf.get_y() + 1.5 * scale)

        full = pdf.epw
        def ensure(space):
            if pdf.get_y() + space > bottom:
                continue_profile()

        def draw_long_row(title, width, positions, group):
            cells = []
            geometry = field_geometry(pdf, width)
            for (label, text), x in zip(group, positions):
                label = disp(label)
                label_size, label_lines = label_fit(pdf, label, geometry.label_width, width)
                label_height = LABEL_H * label_lines
                pdf.set_font("ar", "", value_size_for_label(label_size))
                lines = pdf.multi_cell(geometry.value_width, LINE_H, text or empty_text(), dry_run=True,
                                       output="LINES", align="R")
                cells.append((x, label, label_height, list(lines) or [""], bool(text)))

            while any(lines for _, _, _, lines, _ in cells):
                y = pdf.get_y()
                room = bottom - y
                active = [cell for cell in cells if cell[3]]
                counts = [geometry.line_capacity(room, label_height)
                          for _, _, label_height, _, _ in active]
                if min(counts) < 1:
                    if abs(y - (start_y + section_h)) < 0.1:
                        raise ValueError("إعدادات التصميم لا تترك مساحة لمحتوى الحقل")
                    continue_profile()
                    section_title(pdf, title, group_color(title))
                    continue

                height = max(geometry.height(label_height, min(count, len(lines)))
                             for count, (_, _, label_height, lines, _) in zip(counts, active))
                for count, (x, label, _, lines, has_value) in zip(counts, active):
                    chunk = "\n".join(lines[:count]) if has_value else ""
                    draw_field(pdf, x, y, width, label, chunk, height)
                    del lines[:count]
                pdf.set_y(y + height)

        for title, cols in sections:
            items = visible_items(rec, cols)
            if not items:
                continue
            ncol = group_columns(title)
            colw, xs = geom(pdf, ncol)
            groups = iter(iter_rows(items, ncol))
            first = next(groups)
            section_h = section_title_height(pdf) + section_title_gap(pdf)
            start_y = profile_body_top(pdf)
            available = bottom - start_y - section_h
            first_w = full if first[0] else colw
            first_h = max(field_height(pdf, text, first_w, disp(label)) for label, text in first[1])
            if first_h > available:
                geometry = field_geometry(pdf, first_w)
                first_h = max(geometry.height(LABEL_H * label_fit(pdf, disp(label), geometry.label_width,
                                                                first_w)[1], 1)
                              for label, _ in first[1])
            ensure(section_h + first_h)
            section_title(pdf, title, group_color(title))
            for is_long, group in chain((first,), groups):
                width = full if is_long else colw
                positions = [pdf.l_margin] if is_long else xs
                height = max(field_height(pdf, text, width, disp(label)) for label, text in group)
                if height > available:
                    draw_long_row(title, width, positions, group)
                else:
                    ensure(height)
                    y = pdf.get_y()
                    for (label, text), x in zip(group, positions):
                        draw_field(pdf, x, y, width, disp(label), text, height)
                    pdf.set_y(y + height)
            pdf.ln(ST.mm(".profile", "section-gap", 1.5) * SCALE * pdf.profile_spacing)
    finally:
        set_scale(1.0)
        pdf.profile_spacing = 1.0
        pdf.set_left_margin(left)
        pdf.set_right_margin(right)


def select_fields(sections, headers, wanted):
    """Keep only the requested headers, inside the same groups (empty groups vanish)."""
    keep = set()
    for token in wanted:
        token = token.strip()
        if not token:
            continue
        if token in headers:
            keep.add(token)
            continue
        hits = [h for h in headers if token in h]       # partial match
        if not hits:
            print(f"تنبيه: العنوان غير موجود: {token}", file=sys.stderr)
        else:
            if len(hits) > 1:
                print(f"تنبيه: '{token}' يطابق عدة عناوين، تم اختيارها كلها: {', '.join(hits)}",
                      file=sys.stderr)
            keep.update(hits)
    out = []
    for title, cols in sections:
        cols = [c for c in cols if c in keep]
        if cols:
            out.append((title, cols))
    return out


IDX_COLS, IDX_ROW_H = 3, 11.0


def index_geometry(pdf_h):
    """(first_top, other_top, bottom) in mm for the index pages"""
    top, _, bottom, _ = ST.margin("@page")
    title_h = ST.pt(".index-title", "font-size", 24) * 0.54
    sub_h = ST.pt(".index-subtitle", "font-size", 11) * 0.64
    return top + title_h + sub_h + 8, top, pdf_h - bottom


def index_capacity(pdf_h):
    ft, ot, bot = index_geometry(pdf_h)
    first = int((bot - ft) // IDX_ROW_H) * IDX_COLS
    other = int((bot - ot) // IDX_ROW_H) * IDX_COLS
    if first < 1 or other < 1:
        raise ValueError("إعدادات التصميم لا تترك مساحة لفهرس الأسماء")
    return first, other


def index_pages_needed(n, pdf_h):
    first, other = index_capacity(pdf_h)
    if n <= first:
        return 1
    return 1 + -(-(n - first) // other)


def fit_cell(pdf, w, h, text, style, size, min_size, align, link=None):
    pdf.set_font("ar", style, size)
    while size > min_size and pdf.get_string_width(text) > w - 1:
        size = max(min_size, size - 0.5)
        pdf.set_font("ar", style, size)
    if pdf.get_string_width(text) > w - 1:
        ellipsis = "…"
        while text and pdf.get_string_width(text.rstrip() + ellipsis) > w - 1:
            text = text[:-1]
        text = text.rstrip() + ellipsis
    pdf.cell(w, h, text, align=align, link=link)


def _c(sel, prop, default):
    return ST.color(sel, prop, default) or default


def render_index(pdf, outline):
    """Called by fpdf2 to draw the index pages (columns from CSS, right to left)."""
    t_size = ST.pt(".index-title", "font-size", 24)
    s_size = ST.pt(".index-subtitle", "font-size", 11)
    pdf.set_text_color(*_c(".index-title", "color", (31, 78, 121)))
    pdf.set_font("ar", "B", t_size)
    pdf.set_xy(pdf.l_margin, pdf.get_y())
    pdf.cell(pdf.epw, t_size * 0.54,
             ST.text(".index-title", "content", "فهرس العاملين"), align="R",
             new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    pdf.set_font("ar", "", s_size)
    pdf.set_text_color(*_c(".index-subtitle", "color", (110, 110, 110)))
    pdf.cell(pdf.epw, s_size * 0.64,
             f"العدد الإجمالي: {len(outline)}  —  اضغط على أي اسم للانتقال إلى ملفه",
             align="R", new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    pdf.ln(1)
    pdf.hline(color=_c(".index-rule", "border-color", (31, 78, 121)))

    gap = ST.mm(".index", "column-gap", 3)
    total_w = pdf.epw
    colw = (total_w - gap * (IDX_COLS - 1)) / IDX_COLS
    n_size = ST.pt(".index-number", "font-size", 11)
    nm_size = ST.pt(".index-name", "font-size", 13)
    jb_size = ST.pt(".index-job", "font-size", 9)
    w_num = max(8, n_size * 0.9)
    w_name = colw - w_num
    name_h, job_h = nm_size * 0.485, jb_size * 0.49
    first_top, other_top, _ = index_geometry(pdf.h)
    first_cap, other_cap = index_capacity(pdf.h)
    top, cap, pos = first_top, first_cap, 0
    alt_bg = ST.color(".index-row.alt", "background", (234, 241, 248))
    row_rule = ST.color(".index-row", "border-color", None)
    row_bg = ST.color(".index-row", "background", (246, 248, 250))
    accent = _c(".index-rule", "border-color", (31, 78, 121))
    layout = pdf.index_layout
    for n, sec in enumerate(outline, start=1):
        if pos >= cap:
            pdf.add_page()
            top, cap, pos = other_top, other_cap, 0
        rows = cap // IDX_COLS
        col, row = divmod(pos, rows)              # fill a column top->bottom, then the next one (to the left)
        xr = pdf.w - pdf.r_margin - col * (colw + gap)
        left = xr - colw
        y = top + row * IDX_ROW_H
        link = pdf.add_link(page=sec.page_number)
        name_x, number_x, text_y = left, xr - w_num, y
        name_width = w_name
        if layout == "cards" and row_bg:
            pdf.set_fill_color(*row_bg)
            pdf.rect(left, y, colw, IDX_ROW_H - 1.6, style="F",
                     round_corners=True, corner_radius=2.2)
            fill_rect(pdf, accent, xr - w_num - 1.5, y + 2, 0.5, IDX_ROW_H - 5.6)
            name_x, name_width, number_x, text_y = left + 2.5, w_name - 6, xr - w_num - 0.5, y + 1
        elif layout == "raised" and row_bg:
            raised_panel(pdf, left, y, colw, IDX_ROW_H - 1.2, row_bg, row_rule or accent)
            name_x, name_width, number_x, text_y = left + 2, w_name - 4, xr - w_num - 1, y + 1
        elif layout in ("grid", "register", "rail"):
            line = row_rule or accent
            pdf.set_draw_color(*line)
            if layout == "grid":
                fill_rect(pdf, row_bg, xr - w_num, y, w_num, IDX_ROW_H)
                pdf.rect(left, y, colw, IDX_ROW_H)
                pdf.line(xr - w_num, y, xr - w_num, y + IDX_ROW_H)
            elif layout == "register":
                pdf.line(left, y + IDX_ROW_H - 0.8, xr, y + IDX_ROW_H - 0.8)
                pdf.line(left + w_num, y, left + w_num, y + IDX_ROW_H - 0.8)
                name_x, number_x = left + w_num, left
            else:
                fill_rect(pdf, row_bg, left, y, colw, IDX_ROW_H - 1.2)
                fill_rect(pdf, accent, xr - 1, y, 1, IDX_ROW_H - 1.2)
                name_x, name_width, number_x = left + 1.5, w_name - 4, xr - w_num - 1.5
        else:
            if row % 2 == 0:
                fill_rect(pdf, alt_bg, left, y, colw, IDX_ROW_H - 0.6)
            if row_rule:
                pdf.set_draw_color(*row_rule)
                pdf.line(left, y + IDX_ROW_H - 0.6, xr, y + IDX_ROW_H - 0.6)

        pdf.set_text_color(*_c(".index-number", "color", (110, 110, 110)))
        pdf.set_xy(number_x, y + 1)
        fit_cell(pdf, w_num, 9, str(n), "", n_size, 8, "C")
        pdf.set_text_color(*_c(".index-name", "color", (31, 78, 121)))
        pdf.set_xy(name_x, text_y)
        fit_cell(pdf, name_width, name_h, sec.name, "B", nm_size, 8, "R")
        pdf.set_text_color(*_c(".index-job", "color", (70, 70, 70)))
        pdf.set_xy(name_x, text_y + name_h - 0.9)
        fit_cell(pdf, name_width, job_h, JOBS.get(sec.name + f"#{n}", ""), "", jb_size, 6.5, "R")
        pdf.link(left, y, colw, IDX_ROW_H, link)
        pos += 1


JOBS = {}
NCOL, LABEL_SIZE, VAL_SIZE, LABEL_H, LINE_H = 4, 12.5, 18, 5.9, 8.3   # overwritten by apply_settings()
SCALE, BASE = 1.0, {"label": 12.5, "val": 18.0, "label_h": 5.9, "line_h": 8.3}
LABELS, GROUP_OPTS, ONE_PAGE, SHOW_COMPLETE = {}, {}, False, False


def set_scale(sc, line_spacing=1.0):
    """Scale field type and, when needed, tighten the space between lines."""
    global SCALE, LABEL_SIZE, VAL_SIZE, LABEL_H, LINE_H
    SCALE = sc
    LABEL_SIZE, VAL_SIZE = BASE["label"] * sc, BASE["val"] * sc
    LABEL_H, LINE_H = BASE["label_h"] * sc, BASE["line_h"] * sc
    if line_spacing < 1:
        LABEL_H = min(LABEL_H, max(LABEL_H * line_spacing, LABEL_SIZE * 25.4 / 72 + 0.35))
        LINE_H = min(LINE_H, max(LINE_H * line_spacing, VAL_SIZE * 25.4 / 72 + 0.35))
HIDE_EMPTY = False


SETTINGS_FILE = APP_DIR / "settings.json"
STYLE_FILE = APP_DIR / "style.css"
DEFAULT_STYLE_FILE = APP_DIR / "styles" / "00-damascus-editorial.css"
DEFAULTS = {
    "css": "",               # path to a CSS design file ("" = style.css next to the script)
    "hide_empty": False,     # skip empty fields
    "fields": [],            # [] = all fields, otherwise list of header names (quick filter)
    "groups": [],            # custom groups: [{"title": "...", "fields": ["header", ...]}, ...]
                             # order of groups and of fields inside them = order in the PDF
                             # [] = the built-in groups
    "hidden": [],            # headers you never want printed (used together with "groups")
    "sheet": "",             # "" = first sheet
    "page_size": "A5",
    "header_row": 0,         # 0 = detect the header row automatically, otherwise the row number
    "aliases": {},           # {"header in your file": "name the program should use"}
    "fuzzy_headers": True,   # also accept very close spellings of known headers
    # --- sort / filter / split
    "sort_by": [],           # headers, first = main key
    "sort_desc": False,
    "filters": [],           # [{"field": "...", "op": "equals", "value": "..."}]  (all must match)
    "split_by": "",          # one PDF per value of this header
    "export_per_worker": False,
    # --- privacy
    "mask": {},              # {"الرقم الوطني": 4}  show only the last 4 characters ("0" = hide all)
    "mask_char": "•",
    "pdf_password": "",      # never saved by the window; use --password or the window field
    "pdf_no_copy": False,
    "pdf_no_print": False,
    # --- layout extras
    "labels": {},            # {"header": "label printed in the PDF"}  (empty = original header)
    "one_page": False,       # one page per profile, or fail if it cannot fit
    "presets": {},           # {"name": {groups, hidden, labels, mask, one_page}}
    "preset": "",            # preset to use ("" = the layout stored in this file)
    "layout_file": "",       # a layout .json exported from the window
    # --- summary page
    "summary": False,
    "summary_fields": [],    # [] = department, category, gender, contract type (those that exist)
    # --- required fields / lists
    "required": [],          # headers that must be filled (completeness is measured on these only)
    "show_completeness": True,
    "check_lists": True,     # compare values with the lists sheet
    "lists_sheet": "خيارات",
    "lists_map": {           # list column in the lists sheet -> data header (when names differ)
        "مثبت_او_متعاقد": "مثبت / عقد",
        "الجهة الرئيسية": "الجهة(الوزارة) التابع لها",
        "الحالة": "حالة العامل الوظيفية",
    },
    "limit_rows": 0,         # preview: only the first N rows (not saved)
    # --- report
    "include_hidden_rows": True,
    "group_by_header_color": False,
    "source_columns": {},
    "check_report": True,    # write <pdf name>_check.txt
    "check_only": False,     # only make the check report
    "font": "",              # path to an Arabic TTF ("" = from CSS / auto)
    "bold_font": "",
    # optional one-off overrides of the CSS design (null = use the CSS value)
    "columns": None,
    "profile_name_column": "",
    "label_size": None,
    "value_size": None,
}


def ensure_style_file():
    """create style.css from the built-in default if it does not exist yet"""
    if not STYLE_FILE.exists():
        from css_style import DEFAULT_CSS
        STYLE_FILE.write_text(DEFAULT_CSS.strip() + "\n", encoding="utf-8")


def resolve_css(cfg):
    if cfg.get("css"):
        return cfg["css"]
    if DEFAULT_STYLE_FILE.is_file():
        return str(DEFAULT_STYLE_FILE)
    ensure_style_file()
    return str(STYLE_FILE)


def load_settings(path=None):
    cfg = dict(DEFAULTS)
    path = Path(path) if path else SETTINGS_FILE
    if path.exists():
        try:
            import json
            saved = json.loads(path.read_text(encoding="utf-8"))
            if not isinstance(saved, dict):
                raise ValueError("الإعدادات يجب أن تكون كائن JSON.")
            cfg.update(saved)
        except Exception as e:                      # bad file -> use defaults
            print(f"تنبيه: تعذرت قراءة {path}: {e}", file=sys.stderr)
    return cfg


def save_settings(cfg, path=None):
    import json
    path = Path(path) if path else SETTINGS_FILE
    cfg = {k: v for k, v in cfg.items() if k not in ("pdf_password", "limit_rows")}   # never store the password
    path.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")


DEFAULT_HIDDEN = ("مدقق", "تسلسل مخصص")


def resolve_sections(headers, cfg):
    """custom groups from settings (cfg['groups']) or the built-in groups"""
    if not cfg.get("groups"):
        return build_sections(headers)
    hs, hidden, used, out = set(headers), set(cfg.get("hidden") or []), set(), []
    for g in cfg["groups"]:
        cols = [c for c in dict.fromkeys(g.get("fields", [])) if c in hs and c not in used and c != NAME_COL]
        used.update(cols)
        if cols:
            out.append((g.get("title", ""), cols))
    rest = [h for h in headers if h not in used and h not in hidden and h != NAME_COL]
    if rest:                                   # new columns added to the Excel later
        out.append((OTHER_TITLE, rest))
    return out


def layout_for_editor(headers, cfg):
    """-> (groups [(title, [headers])], unused [headers]) for the GUI editor (empty groups kept)"""
    hs = [h for h in headers if h != NAME_COL]
    if not cfg.get("groups"):
        groups = [(t, c) for t, c in build_sections(headers)]
        used = {c for _, cols in groups for c in cols}
        return groups, [h for h in hs if h not in used]
    hset, used, groups = set(hs), set(), []
    for g in cfg["groups"]:
        cols = [c for c in dict.fromkeys(g.get("fields", [])) if c in hset and c not in used]
        used.update(cols)
        groups.append((g.get("title", ""), cols))
    hidden = [h for h in hs if h in set(cfg.get("hidden") or []) and h not in used]
    new = [h for h in hs if h not in used and h not in hidden]
    if new:
        for i, (t, c) in enumerate(groups):
            if t == OTHER_TITLE:
                groups[i] = (t, c + new)
                break
        else:
            groups.append((OTHER_TITLE, new))
    return groups, hidden


def apply_settings(cfg):
    global NCOL, LABEL_SIZE, VAL_SIZE, LABEL_H, LINE_H, HIDE_EMPTY, IDX_COLS, IDX_ROW_H
    ncol = cfg.get("columns") or ST.int_(".profile", "columns", 4)
    NCOL = max(1, min(6, int(ncol)))
    LABEL_SIZE = float(cfg.get("label_size") or ST.pt(".label", "font-size", 12.5))
    VAL_SIZE = float(cfg.get("value_size") or ST.pt(".value", "font-size", 18))
    LABEL_H = ST.mm(".label", "line-height", round(LABEL_SIZE * 0.47, 2))
    LINE_H = ST.mm(".value", "line-height", round(VAL_SIZE * 0.46, 2))
    BASE.update(label=LABEL_SIZE, val=VAL_SIZE, label_h=LABEL_H, line_h=LINE_H)
    global LABELS, GROUP_OPTS, ONE_PAGE, SHOW_COMPLETE
    LABELS = {k: v for k, v in (cfg.get("labels") or {}).items() if str(v).strip()}
    GROUP_OPTS = {g.get("title", ""): {"columns": g.get("columns"), "color": g.get("color")}
                  for g in (cfg.get("groups") or [])}
    ONE_PAGE = bool(cfg.get("one_page"))
    SHOW_COMPLETE = bool(cfg.get("required")) and bool(cfg.get("show_completeness", True))
    set_scale(1.0)
    HIDE_EMPTY = bool(cfg["hide_empty"])
    IDX_COLS = max(1, min(6, ST.int_(".index", "columns", 3)))
    IDX_ROW_H = max(8, ST.mm(".index", "row-height", 11.0))
    if cfg["page_size"] == "A5":
        IDX_COLS = max(1, min(2, IDX_COLS - 1))


LAYOUT_KEYS = ("groups", "hidden", "labels", "mask", "one_page")
RECENT_FILE = APP_DIR / "recent.json"
DEFAULT_SUMMARY = ["مكان العمل (القسم )", "الفئة", "الجنس", "مثبت / عقد"]


def read_layout_file(path):
    import json
    data = json.loads(Path(path).read_text(encoding="utf-8"))
    layout = data.get("layout", data) if isinstance(data, dict) else data
    if not isinstance(layout, dict):
        raise ValueError("ملف التخطيط يجب أن يحتوي على كائن JSON.")
    return layout


def apply_layout_overlay(cfg):
    """layout from a file or a named preset replaces groups/hidden/labels/mask/one_page"""
    lay = None
    if cfg.get("layout_file"):
        lay = read_layout_file(cfg["layout_file"])
    elif cfg.get("preset"):
        lay = (cfg.get("presets") or {}).get(cfg["preset"])
        if lay is None:
            raise ValueError(f"القالب غير موجود: {cfg['preset']}")
    if lay:
        cfg = dict(cfg)
        for k in LAYOUT_KEYS:
            if k in lay:
                cfg[k] = lay[k]
    return cfg


def load_recent():
    try:
        import json
        items = json.loads(RECENT_FILE.read_text(encoding="utf-8"))
        return [p for p in items if os.path.exists(p)]
    except Exception:
        return []


def add_recent(path, keep=8):
    try:
        import json
        items = [p for p in load_recent() if os.path.abspath(p) != os.path.abspath(path)]
        items.insert(0, os.path.abspath(path))
        RECENT_FILE.write_text(json.dumps(items[:keep], ensure_ascii=False, indent=1), encoding="utf-8")
    except Exception:
        pass


def inspect_file(excel, cfg=None, cancelled=None):
    cfg = dict(DEFAULTS, **(cfg or {}))
    return load_data(excel, cfg, cancelled)


def list_headers(excel, sheet=None, cfg=None):
    cfg = dict(DEFAULTS, **(cfg or {}))
    if sheet:
        cfg["sheet"] = sheet
    info = load_data(excel, cfg)
    return info["headers"], build_sections(info["headers"]), info["sheet"]


def render_summary(pdf, rows, headers, cfg):
    """one summary page after the index: counts + bar charts"""
    from collections import Counter
    fields = [f for f in (cfg.get("summary_fields") or DEFAULT_SUMMARY) if f in headers]
    L = pdf.l_margin
    W = pdf.epw
    t_size = ST.pt(".summary-title", "font-size", 22)
    txt_size = ST.pt(".summary-text", "font-size", 10.5)
    pdf.set_text_color(*_c(".summary-title", "color", (31, 78, 121)))
    pdf.set_font("ar", "B", t_size)
    pdf.set_xy(L, pdf.get_y())
    pdf.cell(W, t_size * 0.54, ST.text(".summary-title", "content", "ملخص العاملين"), align="R",
             new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    pdf.set_font("ar", "", txt_size + 1)
    pdf.set_text_color(*_c(".summary-text", "color", (0, 0, 0)))
    lines = [f"عدد العاملين: {len(rows)}"]
    req = cfg.get("required") or []
    if req and rows and rows[0].get("_pct") is not None:
        done = sum(1 for r in rows if not r.get("_missing"))
        avg = round(sum(r["_pct"] for r in rows) / len(rows))
        lines.append(f"الملفات المكتملة (الحقول المطلوبة): {done} من {len(rows)} — متوسط الاكتمال {avg}%")
    for ln in lines:
        pdf.cell(W, (txt_size + 1) * 0.55, ln, align="R", new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    pdf.ln(1)
    pdf.hline(color=_c(".index-rule", "border-color", (31, 78, 121)))

    gap = 5
    columns = max(1, min(2, ST.int_(".summary", "columns", 2)))
    bw = (W - gap * (columns - 1)) / columns
    xcols = [pdf.w - pdf.r_margin - bw - column * (bw + gap) for column in range(columns)]
    border = ST.color(".summary-block", "border-color", None)
    row_h, title_h = 7.0, 8.5
    bar_col = _c(".summary-bar", "background", (31, 78, 121))
    block_bg = ST.color(".summary-block-title", "background", (234, 241, 248))
    block_fg = _c(".summary-block-title", "color", (31, 78, 121))
    y = pdf.get_y() + 4
    bottom = pdf.h - pdf.bottom_mm

    def data(field):
        c = Counter((r.get(field, "").strip() or "غير محدد") for r in rows)
        items = sorted(c.items(), key=lambda kv: (-kv[1], kv[0]))
        if len(items) > 10:
            rest = sum(v for _, v in items[9:])
            items = items[:9] + [(f"أخرى ({len(items) - 9})", rest)]
        return items

    for i in range(0, len(fields), columns):
        pair = [(f, data(f)) for f in fields[i:i + columns]]
        h = max(title_h + len(it) * row_h + 3 for _, it in pair)
        if y + h > bottom:
            pdf.add_page()
            y = pdf.t_margin
        for k, (field, items) in enumerate(pair):
            x = xcols[k]
            if block_bg:
                pdf.set_fill_color(*block_bg)
                pdf.rect(x, y, bw, title_h, style="F")
            if border:
                pdf.set_draw_color(*border)
                pdf.rect(x, y, bw, title_h + len(items) * row_h + 3)
            pdf.set_text_color(*block_fg)
            pdf.set_xy(x, y)
            fit_cell(pdf, bw, title_h, " " + disp(field) + " ", "B",
                     ST.pt(".summary-block-title", "font-size", 13), 8, "R")
            top = max(v for _, v in items)
            lab_w, cnt_w = bw * 0.45, min(24, bw * 0.32)
            bar_w = bw - lab_w - cnt_w - 2
            for j, (label, count) in enumerate(items):
                yy = y + title_h + 1.5 + j * row_h
                pdf.set_text_color(*_c(".summary-text", "color", (0, 0, 0)))
                pdf.set_xy(x + bw - lab_w, yy)
                fit_cell(pdf, lab_w, row_h - 1, label, "", txt_size, 6.5, "R")
                length = max(0.8, bar_w * count / top)
                pdf.set_fill_color(*bar_col)
                bx = x + bw - lab_w - length
                pdf.rect(bx, yy + 1.2, length, row_h - 3.4, style="F")
                pdf.set_font("ar", "", txt_size - 0.5)
                pdf.set_xy(bx - cnt_w, yy)
                pdf.cell(cnt_w, row_h - 1, f"{count} ({round(100 * count / len(rows))}%)", align="R")
        y += h + 3
    pdf.summary_used = True


def _make_pdf(rows, headers, sections, font, bold, out, cfg, progress=None):
    pdf = ProfilePDF(font, bold, "ملفات العاملين", cfg["page_size"])
    if cfg.get("pdf_password"):
        from fpdf.enums import AccessPermission, EncryptionMethod
        perms = AccessPermission.all()
        if cfg.get("pdf_no_copy"):
            perms &= ~(AccessPermission.COPY | AccessPermission.COPY_FOR_ACCESSIBILITY)
        if cfg.get("pdf_no_print"):
            perms &= ~(AccessPermission.PRINT_LOW_RES | AccessPermission.PRINT_HIGH_RES)
        try:
            pdf.set_encryption(owner_password=cfg["pdf_password"], user_password=cfg["pdf_password"],
                               encryption_method=EncryptionMethod.AES_128, permissions=perms)
        except ImportError:
            raise RuntimeError("تشفير الـ PDF يحتاج:  pip install cryptography")
    pdf.add_page()
    pdf.reserve_profile_footer()
    if not cfg["export_per_worker"]:
        idx_start = pdf.page_no()
        idx_pages = index_pages_needed(len(rows), pdf.h)
        pdf.insert_toc_placeholder(render_index, pages=idx_pages)
        # Older fpdf2 leaves the cursor on the index when auto page breaks are off.
        while pdf.page_no() < idx_start + idx_pages:
            pdf.add_page()
        pdf.index_link = pdf.add_link(page=1)
        if cfg.get("summary"):
            render_summary(pdf, rows, headers, cfg)
    JOBS.clear()
    for i, rec in enumerate(rows, start=1):
        name = worker_name(rec, cfg["profile_name_column"])
        JOBS[name + f"#{i}"] = " - ".join(
            x for x in (rec.get(c, "") for c in INDEX_EXTRA_COLS) if x)
        render_worker(pdf, rec, name, i, sections)
        if progress:
            progress(1)
    target = Path(out)
    with tempfile.NamedTemporaryFile(dir=target.parent, suffix=".pdf", delete=False) as temp:
        staging = Path(temp.name)
    try:
        pdf.output(staging)
        staging.replace(target)
    finally:
        staging.unlink(missing_ok=True)
    return pdf.page_no()


def output_paths(base, parts, resolve_conflicts):
    base = Path(base)
    candidates = (base if key is None else base.with_name(f"{base.stem}_{D.safe_filename(key)}.pdf")
                  for key in parts)
    return reserve_output_paths(candidates, resolve_conflicts)


def reserve_output_paths(candidates, resolve_conflicts, default="replace"):
    used = set()

    def reserve(path, avoid_existing=False):
        candidate = path
        number = 2
        while str(candidate).casefold() in used or (avoid_existing and candidate.exists()):
            candidate = path.with_name(f"{path.stem}_{number}{path.suffix}")
            number += 1
        used.add(str(candidate).casefold())
        return candidate

    targets = [reserve(path) for path in candidates]
    existing = [target for target in targets if target.exists()]
    if existing:
        choice = resolve_conflicts(existing) if resolve_conflicts else default
        if choice == "cancel":
            return None
        if choice == "keep":
            used = {str(target).casefold() for target in targets if target not in existing}
            targets = [reserve(target, avoid_existing=True) if target in existing else target
                       for target in targets]
    return [str(target) for target in targets]


def resolve_source_columns(cfg, info, choose_column=None):
    """Resolve filters and splits by source column, and make ambiguous masks explicit."""
    filters = [dict(rule) for rule in cfg["filters"]]
    masks = dict(cfg["mask"])
    split = cfg["split_by"]
    named = cfg.get("source_columns") or {}
    for field, candidates in info.get("header_sources", {}).items():
        if len(candidates) < 2:
            continue
        filtered = [rule for rule in filters if rule["field"] == field]
        splitting = split == field
        masking = field in masks
        if not (filtered or splitting or masking):
            continue
        action = []
        if filtered:
            action.append("التصفية")
        if splitting:
            action.append("التقسيم")
        if masking:
            action.append("الإخفاء")
        column = named.get(field)
        if not column and choose_column:
            column = choose_column(field, candidates, action)
            if not column:
                return None
        if not column:
            columns = "، ".join(f"{item['column']} «{item['heading']}»" for item in candidates)
            raise ValueError(f"الحقل «{field}» له أعمدة متعددة في الورقة: {columns}. "
                             f"حدّد --source-column '{field}={candidates[0]['column']}' أو غيّر العناوين.")
        if column == "*" and masking and not (filtered or splitting):
            keep = masks.pop(field)
            for item in candidates:
                masks.setdefault(item["field"], keep)
            continue
        chosen = next((item["field"] for item in candidates if item["column"] == column.upper()), None)
        if not chosen:
            raise ValueError(f"العمود {column} ليس من أعمدة الحقل «{field}».")
        for rule in filtered:
            rule["field"] = chosen
        if splitting:
            split = chosen
        if masking and chosen != field:
            masks.setdefault(chosen, masks.pop(field))
    return dict(cfg, filters=filters, mask=masks, split_by=split)


def apply_header_colors(sections, info, cfg):
    """Group visible, filled headings by color without changing unfilled groups."""
    visible_fields = {field for _, fields in sections for field in fields}
    colors = {field: color for field, color in info.get("header_colors", {}).items() if field in visible_fields}
    by_color = {}
    for field, color in colors.items():
        by_color.setdefault(color, []).append(field)
    existing_titles = {title for title, _ in sections}
    colored, options = [], []
    for color, fields in by_color.items():
        title = f"لون العنوان {color}"
        while title in existing_titles:
            title += " •"
        colored.append((title, fields))
        options.append({"title": title, "color": color, "fields": fields})
    uncolored = [(title, [field for field in fields if field not in colors]) for title, fields in sections]
    return colored + [(title, fields) for title, fields in uncolored if fields], dict(
        cfg, groups=options + (cfg.get("groups") or [])), len(colored)


def run(excel, output=None, cfg=None, log=print, progress=None, resolve_conflicts=None,
        confirm_export=None, choose_column=None):
    """Generate the PDF(s). Used by both the command line and the GUI.
    -> {"files": [...], "report": path or None, "counts": {...}, "info": {...}}"""
    global ST
    cfg = dict(DEFAULTS, **(cfg or {}))
    cfg = apply_layout_overlay(cfg)
    if cfg["page_size"] not in ("A4", "A5"):
        raise ValueError("حجم الصفحة يجب أن يكون A4 أو A5")
    ST = Style.load(resolve_css(cfg))
    info = load_data(excel, cfg)
    headers, workers = info["headers"], info["workers"]
    D.normalize_dates(workers, headers)
    required = [h for h in (cfg.get("required") or []) if h in headers]
    cfg["required"] = required
    D.completeness(workers, required)
    per_worker = cfg["export_per_worker"]
    stem = Path(excel).stem + "_profiles"
    folder = Path(output or Path(excel).with_name(stem)) if per_worker else None
    base = folder / f"{stem}.pdf" if per_worker else output or Path(excel).with_name(f"{stem}.pdf")
    result = {"files": [], "report": None, "counts": {}, "info": info}
    log(f"الورقة «{info['sheet']}» — صف العناوين {info['header_row']} "
        f"({'تلقائي' if info['header_auto'] else 'يدوي'}) — {len(workers)} صفاً")

    def write_report():
        extra, info_lines = [], []
        name_of = partial(worker_name, name_column=cfg["profile_name_column"], row_fallback=False)
        if cfg.get("check_lists"):
            lists = D.load_option_lists(excel, cfg.get("lists_sheet") or "خيارات")
            if lists:
                mapping, info_lines = D.map_lists(lists, headers, cfg.get("lists_map"))
                extra = D.check_option_values(workers, mapping, lists, name_of)
        text, counts = D.build_report(info, workers, name_of, headers, extra, info_lines, required)
        rp = str(Path(base).with_suffix("")) + "_check.txt"
        Path(rp).write_text(text, encoding="utf-8")
        result["report"], result["counts"] = rp, counts
        n = sum(counts.values())
        log(f"تقرير الفحص: {n} ملاحظة  ←  {rp}")

    if cfg["check_only"]:
        if folder is not None:
            folder.mkdir(parents=True, exist_ok=True)
        write_report()
        return result

    if not workers:
        message = f"لا توجد بيانات عاملين تحت صف العناوين {info['header_row']} في الورقة «{info['sheet']}»."
        if info["missing_formula_count"]:
            message += " توجد معادلات بلا نتائج محفوظة. أعد الحساب في Excel واحفظ المصنف."
        raise ValueError(message)

    if per_worker:
        cfg["split_by"] = ""
    cfg = resolve_source_columns(cfg, info, choose_column)
    if cfg is None:
        return dict(result, cancelled=True)
    hidden = info["hidden_workers"]
    selected = workers if cfg["include_hidden_rows"] else [w for w in workers if w["_row"] not in hidden]
    missing_filters = list(dict.fromkeys(f["field"] for f in cfg["filters"] if f["field"] not in headers))
    if missing_filters:
        raise ValueError("حقول التصفية غير موجودة في الورقة: " + "، ".join(missing_filters))
    rows = D.apply_filters(selected, cfg["filters"])
    if not rows:
        raise ValueError("لا توجد صفوف تطابق شروط التصفية")
    if len(rows) != len(workers):
        log(f"بعد التصفية: {len(rows)} من {len(workers)}")
    rows = D.sort_workers(rows, [k for k in cfg["sort_by"] if k in headers], cfg["sort_desc"])
    if cfg.get("limit_rows"):
        rows = rows[:int(cfg["limit_rows"])]

    css_font = ST.text("body", "font-family", "")
    css_bold = ST.text("body", "font-family-bold", "")
    font, bold = find_fonts(cfg["font"] or css_font or None, cfg["bold_font"] or css_bold or None)
    sections = resolve_sections(headers, cfg)
    if cfg["fields"]:
        sections = select_fields(sections, headers, cfg["fields"])
        if not sections:
            raise ValueError("لم يتم العثور على أي عنوان مطابق للحقول المختارة")

    if per_worker:
        masked_rows = D.apply_masks(rows, cfg["mask"], cfg["mask_char"])
        candidates = (folder / f'{D.safe_filename(worker_name(row, cfg["profile_name_column"]))} - الملف الشخصي.pdf'
                      for row in masked_rows)
        targets = reserve_output_paths(candidates, resolve_conflicts, default="keep")
        subsets = ([row] for row in masked_rows)
    else:
        split = cfg["split_by"] if cfg["split_by"] in headers else ""
        parts = D.split_groups(rows, split) if split else {None: rows}
        targets = output_paths(base, parts, resolve_conflicts)
        subsets = (D.apply_masks(part, cfg["mask"], cfg["mask_char"]) for part in parts.values())
    if targets is None:
        return dict(result, cancelled=True)
    color_groups = 0
    if cfg["group_by_header_color"]:
        sections, cfg, color_groups = apply_header_colors(sections, info, cfg)
    preview = {
        "info": info, "count": len(rows), "total": len(workers),
        "hidden_included": sum(worker["_row"] in hidden for worker in rows),
        "files": targets, "color_groups": color_groups, "color_enabled": cfg["group_by_header_color"],
    }
    if confirm_export and not confirm_export(preview):
        return dict(result, cancelled=True)
    if folder is not None:
        folder.mkdir(parents=True, exist_ok=True)
        result["folder"] = str(folder)
    apply_settings(cfg)
    if cfg["check_report"]:
        write_report()
    done_so_far = [0]
    if progress:
        progress(0, len(rows))

    def step(n):
        done_so_far[0] += n
        progress(done_so_far[0], len(rows))
    for out, subset in zip(targets, subsets):
        pages = _make_pdf(subset, headers, sections, font, bold, out, cfg, step if progress else None)
        result["files"].append(out)
        log(f"تم إنشاء الملف: {out}  ({len(subset)} عامل، {pages} صفحة)")
    return result


def main():
    ap = argparse.ArgumentParser(
        description="Excel -> one interactive PDF of worker profiles. "
                    "Defaults come from settings.json (edit it, or use profiles_gui.py).")
    ap.add_argument("excel", help="input file: .xlsx .xlsm .xls .csv .tsv .txt")
    ap.add_argument("-o", "--output", help="output PDF, or a destination folder with --per-worker")
    ap.add_argument("--settings", help="settings file (default: settings.json next to the script)")
    ap.add_argument("--page-size", choices=("A5", "A4"), help="paper size (default: A5)")
    ap.add_argument("--sheet", help="sheet name (default: first sheet)")
    ap.add_argument("--font", help="path to a TTF font with Arabic support")
    ap.add_argument("--bold-font", help="path to the bold TTF (optional)")
    ap.add_argument("--fields", nargs="+", metavar="HEADER",
                    help="print only these headers (exact or partial text; spaces with quotes, "
                         "or commas). Overrides settings.json")
    ap.add_argument("--css", help="CSS design file (default: the bundled Damascus Editorial design)")
    ap.add_argument("--columns", type=int, help="columns per profile (overrides the CSS)")
    ap.add_argument("--label-size", type=float, help="font size of field names")
    ap.add_argument("--value-size", type=float, help="font size of values")
    ap.add_argument("--hide-empty", action="store_true", help="skip empty fields")
    ap.add_argument("--header-row", type=int, help="row number of the headers (default: automatic)")
    ap.add_argument("--alias", action="append", metavar="'YOUR HEADER=NAME'",
                    help="treat a header of your file as a known one, e.g. --alias 'الجوال=الموبايل'")
    ap.add_argument("--sort-by", nargs="+", metavar="HEADER", help="sort by these headers")
    ap.add_argument("--desc", action="store_true", help="descending sort")
    ap.add_argument("--filter", action="append", metavar="EXPR",
                    help="keep rows matching: 'H=value' 'H=a|b' 'H!=value' 'H~contains' 'H!~not' "
                         "'H^=starts' 'H?' (not empty) 'H!?' (empty); repeat for several (AND)")
    ap.add_argument("--split-by", metavar="HEADER", help="one PDF per value of this header")
    ap.add_argument("--per-worker", action="store_true", help="export a named profile PDF for each worker into a folder")
    ap.add_argument("--exclude-hidden", action="store_true", help="omit hidden worksheet rows from PDF output")
    ap.add_argument("--group-by-header-color", action="store_true", help="group columns with the same XLSX header fill")
    ap.add_argument("--source-column", action="append", metavar="FIELD=COLUMN",
                    help="pick an ambiguous source column, or FIELD=* to mask all matching columns")
    ap.add_argument("--mask", action="append", metavar="'HEADER=N'",
                    help="show only the last N characters of a field (N=0 hides it), e.g. --mask 'الرقم الوطني=4'")
    ap.add_argument("--mask-char", help="character used for hidden digits (default •)")
    ap.add_argument("--password", nargs="?", const="__ask__", help="encrypt the PDF (no value = ask)")
    ap.add_argument("--no-copy", action="store_true", help="forbid copying text from the PDF")
    ap.add_argument("--no-print", action="store_true", help="forbid printing the PDF")
    ap.add_argument("--no-report", action="store_true", help="do not write the check report")
    ap.add_argument("--preset", help="use a named layout preset saved in settings.json")
    ap.add_argument("--layout", metavar="FILE", help="use a layout .json exported from the window")
    ap.add_argument("--label", action="append", metavar="'HEADER=PRINTED LABEL'",
                    help="print a header under another name (optional, repeatable)")
    ap.add_argument("--one-page", action="store_true", help="require each profile to fit on one page")
    ap.add_argument("--summary", action="store_true", help="add a summary page after the index")
    ap.add_argument("--summary-fields", nargs="+", metavar="HEADER", help="fields counted in the summary")
    ap.add_argument("--required", nargs="+", metavar="HEADER", help="required fields (completeness check)")
    ap.add_argument("--lists-sheet", help="sheet that holds the allowed values (default: خيارات)")
    ap.add_argument("--no-lists-check", action="store_true", help="do not compare values with the lists sheet")
    ap.add_argument("--check-only", action="store_true", help="only write the check report")
    ap.add_argument("--list-fields", action="store_true",
                    help="print the Excel headers (grouped) and exit")
    args = ap.parse_args()

    cfg = load_settings(args.settings)
    if args.sheet:
        cfg["sheet"] = args.sheet
        cfg["strict_sheet"] = True
    if args.css: cfg["css"] = args.css
    if args.page_size: cfg["page_size"] = args.page_size
    if args.font: cfg["font"] = args.font
    if args.bold_font: cfg["bold_font"] = args.bold_font
    if args.fields: cfg["fields"] = [t for a in args.fields for t in a.split(",")]
    if args.columns: cfg["columns"] = args.columns
    if args.label_size: cfg["label_size"] = args.label_size
    if args.value_size: cfg["value_size"] = args.value_size
    if args.hide_empty: cfg["hide_empty"] = True
    if args.header_row: cfg["header_row"] = args.header_row
    if args.alias:
        cfg["aliases"] = dict(cfg.get("aliases") or {})
        for a in args.alias:
            k, _, v = a.partition("=")
            cfg["aliases"][k.strip()] = v.strip()
    if args.sort_by: cfg["sort_by"] = args.sort_by
    if args.desc: cfg["sort_desc"] = True
    if args.filter:
        try:
            cfg["filters"] = [D.parse_filter_expr(x) for x in args.filter]
        except ValueError as e:
            sys.exit(str(e))
    if args.split_by: cfg["split_by"] = args.split_by
    if args.per_worker: cfg["export_per_worker"] = True
    if args.exclude_hidden: cfg["include_hidden_rows"] = False
    if args.group_by_header_color: cfg["group_by_header_color"] = True
    if args.source_column:
        selections = dict(cfg.get("source_columns") or {})
        for selection in args.source_column:
            field, separator, column = selection.rpartition("=")
            if not separator or not field.strip() or not column.strip():
                ap.error("--source-column expects FIELD=COLUMN")
            selections[field.strip()] = column.strip().upper()
        cfg["source_columns"] = selections
    if args.mask:
        cfg["mask"] = dict(cfg.get("mask") or {})
        for m in args.mask:
            k, _, v = m.rpartition("=")
            cfg["mask"][k.strip()] = int(v)
    if args.mask_char: cfg["mask_char"] = args.mask_char
    if args.password:
        import getpass
        cfg["pdf_password"] = getpass.getpass("كلمة سر الـ PDF: ") if args.password == "__ask__" else args.password
    if args.no_copy: cfg["pdf_no_copy"] = True
    if args.no_print: cfg["pdf_no_print"] = True
    if args.no_report: cfg["check_report"] = False
    if args.check_only: cfg["check_only"] = True
    if args.preset: cfg["preset"] = args.preset
    if args.layout: cfg["layout_file"] = args.layout
    if args.label:
        cfg["labels"] = dict(cfg.get("labels") or {})
        for lb in args.label:
            k, _, v = lb.partition("=")
            cfg["labels"][k.strip()] = v.strip()
    if args.one_page: cfg["one_page"] = True
    if args.summary: cfg["summary"] = True
    if args.summary_fields: cfg["summary_fields"] = args.summary_fields
    if args.required: cfg["required"] = args.required
    if args.lists_sheet: cfg["lists_sheet"] = args.lists_sheet
    if args.no_lists_check: cfg["check_lists"] = False

    if args.list_fields:
        hdrs, _, _ = list_headers(args.excel, cfg["sheet"], cfg)
        sections = resolve_sections(hdrs, cfg)
        for title, cols in sections:
            print(f"\n[{title}]")
            for c in cols:
                print("  -", c)
        return
    try:
        run(args.excel, args.output, cfg)
    except (ValueError, RuntimeError) as e:
        sys.exit(str(e))


if __name__ == "__main__":
    main()
