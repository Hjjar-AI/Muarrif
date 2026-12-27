"""Bounded workbook reads and source metadata for previews and validation."""
import colorsys
from contextlib import contextmanager
from pathlib import Path
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile, ZipFile

from defusedxml.common import DefusedXmlException
from defusedxml.ElementTree import fromstring, iterparse
from openpyxl import load_workbook
from openpyxl.styles.colors import COLOR_INDEX
from openpyxl.utils.cell import column_index_from_string, coordinate_from_string
from openpyxl.utils.exceptions import InvalidFileException

MAX_FILE_BYTES = 50 * 1024 * 1024
MAX_ARCHIVE_BYTES = 250 * 1024 * 1024
MAX_ROWS = 100_000
MAX_COLUMNS = 256
MAX_CELLS = 2_000_000
MAX_ARCHIVE_MEMBERS = 5_000
OLE_SIGNATURE = bytes.fromhex("D0 CF 11 E0 A1 B1 1A E1")

MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
DRAWING = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
THEME_KEYS = ("lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4",
              "accent5", "accent6", "hlink", "folHlink")


class LoadCancelled(Exception):
    """The user cancelled the active import."""


def check_cancel(cancelled):
    if cancelled and cancelled():
        raise LoadCancelled()


def check_file_size(path):
    if Path(path).stat().st_size > MAX_FILE_BYTES:
        raise ValueError("حجم الملف يتجاوز 50 ميغابايت. احفظ البيانات المطلوبة في ملف أصغر.")


def check_sheet_size(rows, columns, cells=None):
    if rows > MAX_ROWS:
        reason = f"توجد بيانات في الصف {rows:,}. الحد: {MAX_ROWS:,}."
    elif cells is None and columns > MAX_COLUMNS:
        reason = f"عدد الأعمدة: {columns:,}. الحد لهذا التنسيق: {MAX_COLUMNS:,}."
    elif (rows * columns if cells is None else cells) > MAX_CELLS:
        count = rows * columns if cells is None else cells
        reason = f"عدد الخلايا المطلوبة للقراءة: {count:,}. الحد: {MAX_CELLS:,}."
    else:
        return
    raise ValueError(f"حجم الورقة يتجاوز حد القراءة.\n{reason}\nانسخ البيانات المطلوبة إلى ورقة أصغر.")


@contextmanager
def open_excel(path, cancelled=None):
    check_cancel(cancelled)
    check_file_size(path)
    with open(path, "rb") as stream:
        if stream.read(8) == OLE_SIGNATURE:
            raise ValueError("قد يكون الملف محمياً بكلمة مرور أو بتنسيق XLS قديم. "
                             "افتحه في Excel واحفظ نسخة غير مشفرة بصيغة XLSX.")
    try:
        with ZipFile(path) as archive:
            members = archive.infolist()
            if len(members) > MAX_ARCHIVE_MEMBERS or sum(m.file_size for m in members) > MAX_ARCHIVE_BYTES:
                raise ValueError("حجم محتويات المصنف يتجاوز حد القراءة. احفظ البيانات في ملف أصغر.")
            if any(m.flag_bits & 1 for m in members):
                raise ValueError("المصنف محمي بكلمة مرور. احفظ نسخة غير مشفرة في Excel.")
            if "[Content_Types].xml" not in archive.namelist():
                raise ValueError("محتويات الملف ليست مصنف Excel. استخدم الصيغة الأصلية أو احفظه كملف XLSX.")
    except BadZipFile as error:
        raise ValueError("ملف XLSX تالف أو أن امتداده لا يطابق محتواه. افتحه في Excel واحفظه من جديد.") from error

    check_cancel(cancelled)
    try:
        workbook = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    except (ValueError, KeyError, ParseError, DefusedXmlException, BadZipFile, IndexError, InvalidFileException) as error:
        raise ValueError("تعذرت قراءة بنية مصنف Excel. افتحه في Excel واحفظ نسخة جديدة.") from error
    try:
        yield workbook
    except (KeyError, IndexError, ParseError, DefusedXmlException, BadZipFile) as error:
        raise ValueError("تعذرت قراءة محتويات الورقة. افتح المصنف في Excel واحفظ نسخة جديدة.") from error
    finally:
        workbook.close()


def sheet_metadata(workbook, sheet, cancelled):
    """Scan bounded worksheet XML for hidden rows and formulas without saved results."""
    hidden, uncached = set(), {}
    auto_filter = False
    widths = {}
    row = cells = 0
    # ReadOnlyWorksheet exposes the part path used by its own streaming reader.
    with workbook._archive.open(sheet._worksheet_path) as stream:
        sheet_data = None
        for event, element in iterparse(stream, events=("start", "end")):
            if event == "start" and element.tag == MAIN + "sheetData":
                sheet_data = element
            elif event == "end" and element.tag == MAIN + "row":
                check_cancel(cancelled)
                row = int(element.get("r", row + 1))
                column = width = 0
                for cell in element.iterfind(MAIN + "c"):
                    address = cell.get("r")
                    column = column_index_from_string(coordinate_from_string(address)[0]) if address else column + 1
                    result = cell.find(MAIN + "v")
                    inline = cell.find(MAIN + "is")
                    missing = cell.find(MAIN + "f") is not None and (
                        result is None or (result.text is None and cell.get("t") != "str")
                    )
                    if missing:
                        uncached.setdefault(row, []).append(column)
                    value = result.text if result is not None else None
                    if value is not None and cell.get("t") == "s":
                        value = sheet._shared_strings[int(value)]
                    inline_text = inline is not None and any(t.text and t.text.strip()
                                                              for t in inline.iter(MAIN + "t"))
                    if missing or (value is not None and str(value).strip()) or inline_text:
                        width = max(width, column)
                if width:
                    if element.get("hidden") in ("1", "true"):
                        hidden.add(row)
                    cells += width
                    check_sheet_size(row, width, cells=cells)
                    widths[row] = width
                sheet_data.remove(element)
            elif event == "end" and element.tag == MAIN + "autoFilter":
                auto_filter = bool(len(element))
    return {"hidden_rows": hidden, "uncached_formulas": uncached, "excel_filter": auto_filter,
            "row_widths": widths}


def theme_colors(workbook):
    if not workbook.loaded_theme:
        return {}
    scheme = fromstring(workbook.loaded_theme).find(f".//{DRAWING}clrScheme")
    if scheme is None:
        return {}
    return {item.tag[len(DRAWING):]:
            item[0].get("lastClr") or item[0].get("val") for item in scheme if len(item)}


def fill_color(cell, theme):
    fill = getattr(cell, "fill", None)
    if getattr(fill, "patternType", None) != "solid":
        return None
    color = fill.fgColor
    rgb = None
    if color.type == "rgb":
        rgb = color.rgb[-6:]
    elif color.type == "indexed" and 0 <= color.indexed < len(COLOR_INDEX):
        rgb = COLOR_INDEX[color.indexed][-6:]
    elif color.type == "theme" and 0 <= color.theme < len(THEME_KEYS):
        rgb = theme.get(THEME_KEYS[color.theme])
    if not rgb:
        return None
    if color.tint:
        red, green, blue = (int(rgb[i:i + 2], 16) / 255 for i in (0, 2, 4))
        hue, light, saturation = colorsys.rgb_to_hls(red, green, blue)
        light = light * (1 + color.tint) if color.tint < 0 else light + (1 - light) * color.tint
        rgb = "".join(f"{round(value * 255):02X}" for value in colorsys.hls_to_rgb(hue, light, saturation))
    return "#" + rgb.upper()


def read_excel(path, name, header_row, cancelled, strict_sheet):
    with open_excel(path, cancelled) as workbook:
        sheets = workbook.worksheets
        if not sheets:
            raise ValueError("المصنف لا يحتوي على أوراق بيانات.")
        names = {sheet.title for sheet in sheets}
        if strict_sheet and name and name not in names:
            raise ValueError(f"الورقة غير موجودة: {name}")
        sheet = workbook[name] if name in names else sheets[0]
        metadata = sheet_metadata(workbook, sheet, cancelled)
        rows, colors = [], {}
        widths = metadata.pop("row_widths")
        if not widths:
            return rows, sheet.title, metadata
        theme = theme_colors(workbook)
        sheet.reset_dimensions()
        for row_number, cells in enumerate(sheet.iter_rows(max_row=max(widths)), start=1):
            check_cancel(cancelled)
            cells = cells[:widths.get(row_number, 0)]
            rows.append([cell.value for cell in cells])
            if row_number == header_row or (not header_row and row_number <= 30):
                colors[row_number] = [fill_color(cell, theme) for cell in cells]
        metadata["row_colors"] = colors
        return rows, sheet.title, metadata
