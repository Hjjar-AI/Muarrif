# -*- coding: utf-8 -*-
"""
Data side of make_profiles.py (no PDF code here):
  * readers for .xlsx/.xlsm, .xls (needs xlrd) and .csv/.tsv/.txt
  * header-row detection, header matching (spelling variants / aliases), duplicate headers
  * filters, sorting, splitting values, masking (privacy)
  * the check report
"""
import csv
import datetime as dt
import difflib
import io
import re
import unicodedata
from collections import Counter
from pathlib import Path

from openpyxl.utils.cell import get_column_letter

from workbook_checks import check_cancel, check_file_size, check_sheet_size, open_excel, read_excel

# ---------------------------------------------------------------------------
# text helpers
# ---------------------------------------------------------------------------
_TASHKEEL = re.compile(r"[\u064B-\u065F\u0670\u0640\u200c\u200d\u200e\u200f\u202a-\u202e]")
_MAP = str.maketrans({"أ": "ا", "إ": "ا", "آ": "ا", "ٱ": "ا", "ى": "ي", "ة": "ه",
                      "ؤ": "و", "ئ": "ي", "\u00a0": " "})


def norm(text):
    """loose comparison key for Arabic/Latin text: no diacritics, unified hamza/ya/ta marbuta,
    single spaces, no space just inside parentheses, lower case"""
    t = unicodedata.normalize("NFKC", str(text or ""))
    t = _TASHKEEL.sub("", t).translate(_MAP).lower()
    t = re.sub(r"\s*([()/\-_])\s*", r"\1", t)
    return re.sub(r"\s+", " ", t).strip()


def fmt(value):
    if value is None:
        return ""
    if isinstance(value, dt.datetime):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, dt.date):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, bool):
        return "نعم" if value else "لا"
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


# ---------------------------------------------------------------------------
# readers -> list of rows (lists of raw values)
# ---------------------------------------------------------------------------
def file_kind(path):
    ext = Path(path).suffix.lower()
    if ext in (".xlsx", ".xlsm", ".xltx", ".xltm"):
        return "xlsx"
    if ext == ".xls":
        return "xls"
    if ext in (".csv", ".tsv", ".txt"):
        return "csv"
    raise ValueError(f"نوع الملف غير مدعوم: {ext}  (المدعوم: xlsx, xlsm, xls, csv, tsv, txt)")


def sheet_names(path, cancelled=None):
    kind = file_kind(path)
    check_cancel(cancelled)
    check_file_size(path)
    if kind == "xlsx":
        with open_excel(path, cancelled) as workbook:
            return [sheet.title for sheet in workbook.worksheets]
    if kind == "xls":
        xlrd = _need_xlrd()
        with xlrd.open_workbook(path, on_demand=True) as workbook:
            return workbook.sheet_names()
    return [Path(path).stem]


def _need_xlrd():
    try:
        import xlrd
        return xlrd
    except ImportError:
        raise RuntimeError("قراءة ملفات .xls القديمة تحتاج:  pip install xlrd\n"
                           "أو احفظ الملف بصيغة .xlsx من Excel.")


def read_rows(path, sheet=None):
    """Read rows and the sheet title for callers that do not use source metadata."""
    rows, title, _ = read_source(path, sheet)
    return rows, title


def read_source(path, sheet=None, header_row=0, cancelled=None, strict_sheet=False):
    kind = file_kind(path)
    check_cancel(cancelled)
    check_file_size(path)
    if kind == "xlsx":
        return read_excel(path, sheet, header_row, cancelled, strict_sheet)
    if kind == "xls":
        xlrd = _need_xlrd()
        try:
            with xlrd.open_workbook(path, on_demand=True, formatting_info=True) as book:
                names = book.sheet_names()
                if strict_sheet and sheet and sheet not in names:
                    raise ValueError(f"الورقة غير موجودة: {sheet}")
                sh = book.sheet_by_name(sheet) if sheet in names else book.sheet_by_index(0)
                check_sheet_size(sh.nrows, sh.ncols)
                rows, colors = [], {}
                for r in range(sh.nrows):
                    check_cancel(cancelled)
                    row = []
                    for cell in sh.row(r):
                        value = cell.value
                        if cell.ctype == xlrd.XL_CELL_DATE:
                            try:
                                value = xlrd.xldate.xldate_as_datetime(value, book.datemode)
                            except ValueError:
                                pass
                        elif cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                            value = None
                        elif cell.ctype == xlrd.XL_CELL_BOOLEAN:
                            value = bool(value)
                        row.append(value)
                    rows.append(row)
                    if r + 1 == header_row or (not header_row and r < 30):
                        fills = []
                        for c in range(sh.row_len(r)):
                            pattern = book.xf_list[sh.cell_xf_index(r, c)].background
                            rgb = book.colour_map.get(pattern.pattern_colour_index)
                            fills.append("#%02X%02X%02X" % rgb if rgb and pattern.fill_pattern == 1 else None)
                        colors[r + 1] = fills
                hidden = {index + 1 for index, row in sh.rowinfo_map.items() if row.hidden}
                return rows, sh.name, {"hidden_rows": hidden, "row_colors": colors}
        except xlrd.XLRDError as error:
            raise ValueError("تعذرت قراءة ملف XLS. إذا كان تالفاً أو محمياً، احفظ نسخة XLSX غير مشفرة.") from error
    # csv / tsv / txt  (values stay text: leading zeros are kept)
    title = Path(path).stem
    if strict_sheet and sheet and sheet != title:
        raise ValueError(f"الورقة غير موجودة: {sheet}")
    raw = Path(path).read_bytes()
    text = None
    for enc in ("utf-8-sig", "utf-8", "cp1256", "cp1252"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        text = raw.decode("utf-8", errors="replace")
    sample = text[:20000]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
    except csv.Error:
        # Older sniffers may count a quoted newline as a new record.
        first_line = next((line for line in sample.splitlines() if line.strip()), "")
        try:
            dialect = csv.Sniffer().sniff(first_line, delimiters=",;\t|")
        except csv.Error:
            dialect = csv.excel_tab if ext == ".tsv" else csv.excel
    rows, width = [], 0
    for number, row in enumerate(csv.reader(io.StringIO(text), dialect), start=1):
        check_cancel(cancelled)
        width = max(width, len(row))
        check_sheet_size(number, width)
        rows.append(row)
    return rows, title, {}


# ---------------------------------------------------------------------------
# header row detection + header matching
# ---------------------------------------------------------------------------
def _is_text(v):
    if v is None:
        return False
    s = str(v).strip()
    if not s:
        return False
    try:
        float(s.replace(",", ""))
        return False
    except ValueError:
        return True


def detect_header_row(rows, known_norm, aliases_norm, limit=30):
    """0-based index of the row that looks most like the headers"""
    best, best_score = 0, -1
    for i, row in enumerate(rows[:limit]):
        cells = [c for c in row if c is not None and str(c).strip()]
        if len(cells) < 2:
            continue
        hits = sum(1 for c in cells if norm(c) in known_norm or norm(c) in aliases_norm)
        texts = sum(1 for c in cells if _is_text(c))
        score = hits * 5 + texts
        if score > best_score:
            best, best_score = i, score
    return best


def match_headers(raw_headers, known, aliases, fuzzy=True):
    headers, notes, _ = header_matches(raw_headers, known, aliases, fuzzy)
    return headers, notes


def visible_heading(value):
    return "".join(f"[U+{ord(char):04X}]" if unicodedata.category(char) == "Cf" else char
                   for char in str(value or ""))


def header_matches(raw_headers, known, aliases, fuzzy=True):
    """
    Rename each Excel header to the program's canonical name when it is the same word with a
    different spelling (hamza, ya/alef maqsura, ta marbuta, spaces, diacritics), is listed in
    `aliases`, or is a very close match. Duplicates get "(2)", "(3)"...
    -> (headers, notes)  notes = [(kind, original, new)]
    """
    known_by_norm = {norm(k): k for k in known}
    alias_by_norm = {norm(a): v for a, v in (aliases or {}).items()}
    notes, result, taken = [], [], set()
    pending_fuzzy = []
    for idx, h in enumerate(raw_headers):
        h = "" if h is None else "".join(char for char in str(h) if unicodedata.category(char) != "Cf")
        h = re.sub(r"\s+", " ", h).strip()
        if not h:
            result.append("")
            continue
        n = norm(h)
        new = None
        if h in known:
            new = h
        elif n in alias_by_norm:
            new = alias_by_norm[n]
            notes.append(("alias", h, new))
        elif n in known_by_norm:
            new = known_by_norm[n]
            if new != h:
                notes.append(("spelling", h, new))
        else:
            pending_fuzzy.append(idx)
        result.append(new if new else h)
        if new:
            taken.add(new)
    if fuzzy:
        for idx in pending_fuzzy:
            h = result[idx]
            cands = [k for k in known if k not in taken]
            best = difflib.get_close_matches(norm(h), [norm(k) for k in cands], n=2, cutoff=0.88)
            if len(best) == 1 or (len(best) == 2 and
                                  difflib.SequenceMatcher(None, norm(h), best[0]).ratio()
                                  - difflib.SequenceMatcher(None, norm(h), best[1]).ratio() > 0.05):
                new = next(k for k in cands if norm(k) == best[0])
                notes.append(("fuzzy", h, new))
                result[idx] = new
                taken.add(new)
    # Keep all source columns, with unique labels and their canonical group recorded.
    first_names = {}
    original_keys = {norm(h) for h in result if h}
    used = set()
    final, sources = [], {}
    for position, title in enumerate(result, start=1):
        if not title:
            final.append("")
            continue
        key = norm(title)
        canonical = first_names.setdefault(key, title)
        name = canonical
        if canonical in used:
            number = 2
            while True:
                candidate = f"{canonical} ({number})"
                if candidate not in used and norm(candidate) not in original_keys:
                    name = candidate
                    break
                number += 1
        if name != canonical:
            notes.append(("duplicate", canonical, name))
        final.append(name)
        used.add(name)
        sources.setdefault(canonical, []).append({
            "field": name,
            "column": get_column_letter(position),
            "heading": visible_heading(raw_headers[position - 1]),
        })
    return final, notes, sources


def load_table(path, sheet=None, header_row=0, known=(), aliases=None, fuzzy=True, cancelled=None, strict_sheet=False):
    """Load logical cell values and retain source coordinates for workbook review."""
    rows, title, metadata = read_source(path, sheet, header_row, cancelled, strict_sheet)
    known_norm = {norm(k) for k in known}
    alias_norm = {norm(a) for a in (aliases or {})}
    if header_row and header_row > 0:
        if header_row > len(rows):
            raise ValueError(f"لا توجد عناوين في الصف {header_row}")
        hi = header_row - 1
        auto = False
    else:
        hi = detect_header_row(rows, known_norm, alias_norm) if rows else 0
        auto = True
    raw_headers = rows[hi] if rows else []
    headers, notes, sources = header_matches(raw_headers, known, aliases, fuzzy)
    issues = {
        "عناوين تحوي محارف غير مرئية": [],
        "عناوين متشابهة من أعمدة مختلفة": [],
        "معادلات بلا نتائج محفوظة (أعد الحساب في Excel واحفظ الملف)": [],
        "معرّفات أو هواتف رقمية قد تفقد الأصفار الأولى (استخدم خلايا نصية)": [],
    }
    invisible, duplicates, formulas, numeric = issues.values()
    for column, heading in enumerate(raw_headers, start=1):
        if any(unicodedata.category(char) == "Cf" for char in str(heading or "")):
            invisible.append(f"{title}!{get_column_letter(column)}{hi + 1}: {visible_heading(heading)}")
    for canonical, choices in sources.items():
        if len(choices) > 1:
            locations = "، ".join(f"{item['column']} «{item['heading']}»" for item in choices)
            duplicates.append(f"{title}: {canonical} ← {locations}")

    workers = []
    number_columns = [(index, field) for index, field in enumerate(headers)
                      if any(part in field for part in ("الرقم الوطني", "موبايل", "هاتف", "جوال"))]
    hidden = metadata.get("hidden_rows", set())
    uncached = metadata.get("uncached_formulas", {})
    hidden_workers = set()
    for off, row in enumerate(rows[hi + 1:], start=hi + 2):
        check_cancel(cancelled)
        missing = [col for col in uncached.get(off, ()) if col <= len(headers) and headers[col - 1]]
        for col in missing:
            formulas.append(f"{title}!{get_column_letter(col)}{off}: {headers[col - 1]}")
        rec = {h: fmt(v) for h, v in zip(headers, row) if h}
        if not any(rec.values()):
            continue
        for index, field in number_columns:
            if index < len(row) and type(row[index]) in (int, float):
                numeric.append(f"{title}!{get_column_letter(index + 1)}{off}: {field}")
        if off in hidden:
            hidden_workers.add(off)
        rec["_row"] = off
        workers.append(rec)
    colors = metadata.get("row_colors", {}).get(hi + 1, ())
    header_colors = {header: color for header, color in zip(headers, colors) if header and color}
    return {"headers": [h for h in headers if h], "workers": workers, "sheet": title,
            "header_row": hi + 1, "header_auto": auto, "notes": notes,
            "issues": issues, "header_sources": sources, "header_colors": header_colors,
            "hidden_workers": hidden_workers, "excel_filter": metadata.get("excel_filter", False),
            "missing_formula_count": len(formulas)}


# ---------------------------------------------------------------------------
# filters / sort
# ---------------------------------------------------------------------------
OPS = {
    "equals": "يساوي", "not_equals": "لا يساوي", "contains": "يحتوي",
    "not_contains": "لا يحتوي", "starts_with": "يبدأ بـ", "in": "ضمن القائمة (a|b)",
    "not_in": "ليس ضمن القائمة", "empty": "فارغ", "not_empty": "غير فارغ",
}


def _match(op, value, target):
    v, t = norm(value), norm(target)
    if op == "equals":
        return v == t
    if op == "not_equals":
        return v != t
    if op == "contains":
        return t in v
    if op == "not_contains":
        return t not in v
    if op == "starts_with":
        return v.startswith(t)
    if op in ("in", "not_in"):
        options = [norm(x) for x in str(target).split("|")]
        return (v in options) if op == "in" else (v not in options)
    if op == "empty":
        return v == ""
    if op == "not_empty":
        return v != ""
    return True


def apply_filters(workers, filters):
    if not filters:
        return workers
    out = []
    for w in workers:
        if all(_match(f.get("op", "equals"), w.get(f["field"], ""), f.get("value", ""))
               for f in filters):
            out.append(w)
    return out


def parse_filter_expr(expr):
    """'الفئة=الأولى|الثانية'  'القسم~مخبر'  'القسم!=إدارة'  'الموبايل?'  'الموبايل!?'"""
    for token, op in (("!?", "empty"), ("!=", "not_equals"), ("!~", "not_contains"),
                      ("^=", "starts_with"), ("~", "contains"), ("=", "equals"), ("?", "not_empty")):
        if token in expr:
            field, _, value = expr.partition(token)
            if op == "equals" and "|" in value:
                op = "in"
            return {"field": field.strip(), "op": op, "value": value.strip()}
    raise ValueError(f"صيغة الفلتر غير مفهومة: {expr}")


def _natural(s):
    return [int(p) if p.isdigit() else p for p in re.split(r"(\d+)", norm(s))]


def sort_workers(workers, keys, desc=False):
    if not keys:
        return workers

    ordered = list(workers)
    for field in reversed(keys):
        def sort_key(worker):
            value = worker.get(field, "")
            parts = [(0, part) if isinstance(part, int) else (1, part) for part in _natural(value)]
            return (value == "") != bool(desc), parts

        ordered.sort(key=sort_key, reverse=bool(desc))
    return ordered


def split_groups(workers, field):
    groups = {}
    for w in workers:
        groups.setdefault(w.get(field, "").strip() or "بدون " + field, []).append(w)
    return groups


def safe_filename(text):
    t = re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", str(text)).strip(" ._")
    return t[:60] or "بدون_قيمة"


# ---------------------------------------------------------------------------
# privacy: masking
# ---------------------------------------------------------------------------
def mask_value(v, keep_last, ch="•"):
    if not v:
        return v
    keep = max(0, min(int(keep_last), len(v) - 1))
    return "".join(c if c.isspace() or i >= len(v) - keep else ch for i, c in enumerate(v))


def apply_masks(workers, masks, ch="•"):
    if not masks:
        return workers
    out = []
    for w in workers:
        n = dict(w)
        for field, keep in masks.items():
            if field in n:
                n[field] = mask_value(n[field], keep, ch)
        out.append(n)
    return out


# ---------------------------------------------------------------------------
# check report
# ---------------------------------------------------------------------------
_DATE_FORMATS = ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d", "%d.%m.%Y", "%Y.%m.%d", "%d/%m/%y")
ID_COLS = ("الرقم الوطني",)


def try_date(s):
    for f in _DATE_FORMATS:
        try:
            return dt.datetime.strptime(s, f)
        except ValueError:
            continue
    return None


def normalize_dates(workers, headers):
    """text dates like 5/3/1990 -> 1990-03-05 (only for headers containing 'تاريخ')"""
    cols = [h for h in headers if "تاريخ" in h]
    for w in workers:
        for h in cols:
            v = w.get(h, "")
            if v and not re.fullmatch(r"\d{4}-\d{2}-\d{2}", v):
                d = try_date(v)
                if d:
                    w[h] = d.strftime("%Y-%m-%d")
    return workers


def _mask_id(v):
    return mask_value(v, 4) if v else v


# ---------------------------------------------------------------------------
# option lists sheet ("خيارات") and completeness
# ---------------------------------------------------------------------------
def load_option_lists(path, sheet="خيارات"):
    """-> {list header: [allowed values]} or None when the sheet does not exist"""
    try:
        if sheet not in sheet_names(path):
            return None
        rows, _ = read_rows(path, sheet)
    except Exception:
        return None
    start = next((i for i, r in enumerate(rows) if any(c is not None and str(c).strip() for c in r)), None)
    if start is None:
        return None
    head = rows[start]
    lists = {}
    for j, h in enumerate(head):
        if h is None or not str(h).strip():
            continue
        vals = [fmt(r[j]) for r in rows[start + 1:] if j < len(r) and fmt(r[j])]
        if vals:
            lists[str(h).strip()] = vals
    return lists


def map_lists(lists, headers, explicit=None):
    """link each list column to a data header -> (mapping {list: header}, info lines)"""
    explicit = explicit or {}
    hk = {norm(h.replace("_", " ")): h for h in headers}
    mapping, info = {}, []
    for lh in lists:
        key = norm(lh.replace("_", " "))
        target, how = None, ""
        if lh in explicit and explicit[lh] in headers:
            target, how = explicit[lh], "يدوي"
        elif key in hk:
            target, how = hk[key], "مطابق"
        else:
            close = difflib.get_close_matches(key, list(hk), n=1, cutoff=0.85)
            if close:
                target, how = hk[close[0]], "تقريبي"
        if target:
            mapping[lh] = target
            info.append(f"قائمة «{lh}» ← الحقل «{target}» ({how})")
        else:
            info.append(f"قائمة «{lh}» لم تُربط بأي حقل (أضف ربطاً في lists_map)")
    return mapping, info


def check_option_values(workers, mapping, lists, name_of):
    """-> [(title, [lines])] values that are not in their list"""
    out = []
    for lh, field in mapping.items():
        allowed = {norm(v) for v in lists[lh]}
        lines = []
        for w in workers:
            v = w.get(field, "")
            if v and norm(v) not in allowed:
                lines.append(f"صف {w['_row']}: {name_of(w)}  = «{v}»")
        out.append((f"قيم ليست في قائمة «{lh}» (الحقل: {field})", lines))
    return out


def completeness(workers, required):
    """sets w['_pct'] and w['_missing'] using ONLY the required fields"""
    if not required:
        return
    for w in workers:
        miss = [h for h in required if not str(w.get(h, "")).strip()]
        w["_missing"] = miss
        w["_pct"] = round(100 * (len(required) - len(miss)) / len(required))


def build_report(info, workers, name_of, headers, extra=None, info_lines=None, required=None):
    """-> (text, counts dict)   Personal data in the report is minimal (row numbers, names, masked IDs)."""
    L, counts = [], {}

    def section(title, lines):
        counts[title] = len(lines)
        if lines:
            L.append(f"\n[{title}]  ({len(lines)})")
            L.extend("  - " + x for x in lines[:200])
            if len(lines) > 200:
                L.append(f"  ... و {len(lines) - 200} أخرى")

    L.append("تقرير الفحص / Check report")
    L.append(f"الورقة: {info['sheet']}   صف العناوين: {info['header_row']} "
             f"({'تلقائي' if info['header_auto'] else 'يدوي'})   عدد الصفوف: {len(workers)}")

    kinds = {"alias": "اسم بديل", "spelling": "اختلاف إملائي", "fuzzy": "تطابق تقريبي (تحقق منه)",
             "duplicate": "عنوان مكرر"}
    section("العناوين التي تمت مطابقتها أو إعادة تسميتها",
            [f"{kinds[k]}: «{a}» ← «{b}»" for k, a, b in info["notes"]])
    for title, lines in info.get("issues", {}).items():
        section(title, lines)
    hidden = info.get("hidden_workers", set())
    if hidden:
        section("صفوف عاملين مخفية في Excel", [f"صف {row}" for row in sorted(hidden)])
    if info.get("excel_filter"):
        L.append("توجد تصفية محفوظة في Excel؛ تقرير الفحص يشمل الورقة كاملة.")


    section("صفوف بلا اسم", [f"صف {w['_row']}" for w in workers
                              if not w.get("الاسم الثلاثي") and not w.get("الاسم الاول")])

    for col in ID_COLS:
        if col not in headers:
            continue
        vals = [(w["_row"], w.get(col, ""), name_of(w)) for w in workers if w.get(col)]
        dup = Counter(v for _, v, _ in vals)
        section(f"{col}: قيم مكررة",
                [f"صف {r}: {n}  ({_mask_id(v)})" for r, v, n in vals if dup[v] > 1])
        lens = Counter(len(v) for _, v, _ in vals)
        if lens:
            common = lens.most_common(1)[0][0]
            section(f"{col}: طول مختلف عن المعتاد ({common} خانة) أو يحوي غير الأرقام",
                    [f"صف {r}: {n}  ({_mask_id(v)})" for r, v, n in vals
                     if len(v) != common or not v.isdigit()])
        section(f"{col}: فارغ", [f"صف {w['_row']}: {name_of(w)}" for w in workers if not w.get(col)])

    phone_cols = [h for h in headers if any(k in h for k in ("موبايل", "هاتف", "جوال"))]
    lines = []
    for h in phone_cols:
        for w in workers:
            v = w.get(h, "")
            if v.isdigit() and len(v) == 9 and v[0] == "9":
                lines.append(f"صف {w['_row']}: {name_of(w)}  [{h}]")
    section("أرقام هاتف يُحتمل أن الصفر الأول فيها ضاع (نسّق العمود كنص)", lines)

    date_cols = [h for h in headers if "تاريخ" in h]
    bad, odd = [], []
    for h in date_cols:
        for w in workers:
            v = w.get(h, "")
            if not v:
                continue
            d = try_date(v)
            if not d:
                bad.append(f"صف {w['_row']}: {name_of(w)}  [{h}] = «{v}»")
            elif d.year < 1900 or d.year > dt.date.today().year + 1:
                odd.append(f"صف {w['_row']}: {name_of(w)}  [{h}] = {v}")
    section("تواريخ غير مقروءة", bad)
    section("تواريخ مستبعدة (سنة غير معقولة)", odd)

    names = Counter(name_of(w) for w in workers if name_of(w))
    section("أسماء مكررة (قد تكون حالات مختلفة فعلاً)",
            [f"{n} × {c}" for n, c in names.items() if c > 1])

    if required:
        done = sum(1 for w in workers if not w.get("_missing"))
        avg = round(sum(w.get("_pct", 100) for w in workers) / max(1, len(workers)))
        L.append(f"\nاكتمال الحقول المطلوبة ({len(required)} حقلاً): {done} من {len(workers)} ملفاً مكتمل — المتوسط {avg}%")
        section("ملفات ينقصها حقل مطلوب",
                [f"صف {w['_row']}: {name_of(w)}  ← ينقص: {'، '.join(w['_missing'])}"
                 for w in workers if w.get("_missing")])
    for title, lines in (extra or []):
        section(title, lines)
    if info_lines:
        L.append("\n[معلومات ربط القوائم]")
        L.extend("  - " + x for x in info_lines)

    if not any(counts.values()):
        L.append("\nلا توجد ملاحظات. ✔")
    return "\n".join(L) + "\n", counts
