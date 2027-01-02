# 👷 Worker Profiles PDF — مولّد ملفات العاملين

Turns an Excel / CSV staff list into **one interactive PDF**: a clickable index of all workers, then one profile
(one or more pages) per worker. Everything is customizable: fields, groups, order, colors, fonts, sort, filter, split,
privacy.

> **Arabic (RTL)** is fully supported — text is shaped correctly (via `uharfbuzz`) and laid out right-to-left.

---

## Contents

1. [Features](#features)
2. [Quick start](#quick-start)
3. [Files in this folder](#files-in-this-folder)
4. [The window (GUI)](#the-window-gui)
5. [Command line](#command-line)
6. [Input file requirements](#input-file-requirements)
7. [Layouts, groups, labels](#layouts-groups-labels-and-presets)
8. [Lists check, required fields, summary](#lists-check-required-fields-summary-one-page)
9. [Design with CSS](#design-with-css)
10. [Settings file](#settings-file-settingsjson)
11. [Check report](#check-report)
12. [Privacy](#privacy)
13. [Python versions and platforms](#python-versions-and-platforms)
14. [Bundling to an EXE](#bundling-to-an-exe)
15. [Troubleshooting](#troubleshooting)

---

## Features

- [x] Clickable **index** (3 columns) + back-to-index button on every page + PDF bookmarks
- [x] **Groups** of fields: create, rename, reorder, drag & drop, hide fields
- [x] **Columns per group**, **a colour per group**, **printed labels** (optional) for any header
- [x] **Layout presets** (named layouts) + **export / import** a layout as a file
- [x] **Check values** against your lists sheet (default `خيارات`) and **completeness** of required fields
- [x] Optional **summary page** (counts + bar charts) and **one page per worker** (auto shrink)
- [x] Window: **drag a file onto it**, recent files, progress bar, **preview of the first profile**
- [x] **Design in a CSS file** (`style.css`): colors, font sizes, columns, margins, header height, texts
- [x] Fonts: **Tajawal** (bundled), Arial, Tahoma, Segoe UI or any `.ttf`
- [x] Input: `.xlsx` `.xlsm` `.xls` `.csv` `.tsv` `.txt`
- [x] Header row **auto-detected**; spelling variants and duplicate headers handled
- [x] **Sort**, **filter**, **split** into one PDF per department (or any field)
- [x] **Check report** (duplicate IDs, bad dates, lost leading zeros, ...)
- [x] **Privacy**: PDF password, no-copy / no-print, masking (`•••••••8901`)
- [x] Windows `.exe` build script

---

## Quick start

```bash
pip install -r requirements.txt
python download_fonts.py                       # once: the bundled Tajawal font (see fonts/README.md)
python profiles_gui.py                         # the window
python make_profiles.py staff.xlsx             # or the command line
```

| Library | What for | Required? |
|---|---|---|
| `fpdf2` | creates the PDF | ✅ |
| `openpyxl` | reads `.xlsx` | ✅ |
| `uharfbuzz` | correct Arabic letter shaping | ✅ |
| `cryptography` | PDF password | optional |
| `xlrd` | old `.xls` files | optional |
| `tkinterdnd2` | drag a file onto the window | optional |

> **Linux only:** the window needs Tk → `sudo apt install python3-tk`. The requirements install the Arabic display helpers used by older Tk versions. Editable fields on those versions still have Tk’s text-entry limitations.

---

## Files in this folder

Keep them **together in one folder**.

| File | Role |
|---|---|
| `profiles_gui.py` | the window |
| `make_profiles.py` | the PDF engine + command line |
| `data_tools.py` | reading files, header matching, filters, masks, check report |
| `css_style.py` | the small CSS reader (also holds the built-in default design) |
| `style.css` | Classic Blue legacy CSS file |
| `styles/00-damascus-editorial.css` | Damascus Editorial, the default PDF design |
| `styles/` | Damascus Editorial and ten alternate designs for A5 and A4 |
| `settings.json` | your saved options (groups, filters, ...) |
| `fonts/` , `download_fonts.py` | the Tajawal font (+ its license): run `python download_fonts.py` once |
| `tests/` | automated tests: `pip install pytest pypdf` then `python -m pytest -q` |
| `.github/workflows/` | CI (tests on Python 3.8 / 3.10 / 3.12) and a Windows `.exe` build |
| `CHANGELOG.md` | what changed in each version |
| `requirements.txt` | libraries list |
| `build_exe.bat` | builds a Windows program |
| `sample_output_fake_data.pdf` | a sample made from invented data |

---

## The window (GUI)

```bash
python profiles_gui.py
```

1. **Open a file**: drag it onto the window (needs `tkinterdnd2`), use **استعراض**, or pick from **الملفات الأخيرة**.
   Choose the sheet if there are several.
2. Tab **المجموعات والحقول** — arrange the fields:
   - drag a field onto a group (or onto another field to put it before it); drag a group onto another group to reorder;
   - **▲ ▼**, **نقل إلى مجموعة**, **إخفاء الحقل**, **مجموعة جديدة** (selected fields go into it), **إعادة تسمية**
     (or double-click), **حذف المجموعة**, **الترتيب الافتراضي**;
   - **أعمدة المجموعة…** (columns for that group only), **لون المجموعة…** / **إزالة اللون**,
     **تسمية للطباعة…** (the label printed in the PDF instead of the Excel header; empty = original);
   - the last node **غير مستخدمة** = fields that are **not printed**;
   - **قالب التخطيط**: a drop-down of saved presets + **حفظ كقالب / حذف القالب / تصدير / استيراد**.
3. Tab **الفرز والتصفية والتقسيم** — sort by up to 2 fields, filter conditions, split into several PDFs.
4. Tab **الخصوصية** — password, no copy / no print, masks.
5. Tab **الفحص والملخص** — required fields, lists sheet, summary fields.
6. Tab **الإعدادات** — worksheet options, the profile name column, PDF design and paper size, **أعمدة الملف** (1–6, or use the design), and summary and report options.
   Leave the profile name column blank to use **الاسم الثلاثي** or the available name parts. The same fallback applies when a selected column is missing or empty.
7. The default PDF style is **Damascus Editorial** (`styles/00-damascus-editorial.css`). Pick another file under `styles/` to change it. The app uses your saved CSS selection when one is set.
8. **معاينة أول ملف** builds only the first profile and opens it (fast way to test colors, labels, columns).
   **إنشاء PDF** builds everything with a progress bar. **حفظ كافتراضي** saves everything
   (except the password) to `settings.json`.
   Enable **ملف PDF لكل عامل** in the export panel and choose a destination folder to save individual PDFs named `اسم العامل - الملف الشخصي.pdf`.

### Workbook review and colored headers

- **مراجعة الورقة** shows the detected header row, hidden row count, and original sheet/column addresses for ambiguous headers, invisible characters, numeric IDs and phone numbers, and formulas without saved results. Recalculate and save an XLSX workbook in Excel to supply missing formula results.
- **تضمين الصفوف المخفية في Excel** is on by default for compatibility. Turn it off to omit saved hidden rows from PDFs. The export confirmation shows the exact worker count and destination filenames. The check report still covers the full worksheet.
- **التجميع حسب لون عناوين Excel** is off by default. Turn it on to group visible fields whose header cells have the same solid fill. Uncolored fields keep their current groups. The override changes the exported layout without replacing the saved manual layout.
- When several source columns match a filter, split field, or mask, choose by Excel column letter. The CLI supports `--source-column 'FIELD=B'`, or `FIELD=*` to mask all matching columns when that field is only used for masking.
- Loading runs in the background and can be cancelled. The app limits files to 50 MiB, expanded XLSX contents to 250 MiB, and worksheets to 100,000 rows or two million cells. XLSX loading ignores formatting beyond the last value in each row. Legacy workbook and text imports allow up to 256 columns.

The alternate styles change how fields, headings, and index entries are laid out.

| PDF style | Profile and index |
|---|---|
| **Damascus Editorial** | Open sections, a green rail, and a faint Syrian eagle cropped along the left edge |
| Syrian Identity | Deep green header, warm gold frame and accents, and pale field cards |
| Classic Blue | Underlined fields and a striped multi-column index |
| Formal Personnel Record | Framed header, boxed fields, and a ruled register |
| Compact Office | Continuous field grid and densely ruled index |
| Open and Readable | Full-width rounded cards and a single-column card index |
| Grayscale Print | Side-by-side labels and values, with a one-column ruled index |
| Teal Sections | Inset header and field blocks with a vertical accent rail |
| Rounded Border | Rounded page outline, rounded field boxes, and a pill-shaped return link |
| Raised Edges | Rounded raised panels and links, teal edging, sky-blue fills, and black text |
| Old Paper | Warm paper with subtle fibers, a double frame, and brown headings |

Syrian Identity uses palette references from [MIYAAR by obeida amin](https://www.figma.com/community/file/1693297347612092715/miyaar-design-system).
The Damascus Editorial watermark uses the [Syrian national emblem artwork from Wikimedia Commons](https://commons.wikimedia.org/wiki/File:Emblem_of_Syria_(2025%E2%80%93present).svg).

> New columns added to the Excel later are appended automatically to the group **بيانات أخرى**.

---

## Command line

```bash
python make_profiles.py FILE [options]
```

| Option | Meaning |
|---|---|
| `-o out.pdf` | output file (default: `<file>_profiles.pdf`) |
| `--sheet NAME` | sheet name (default: first) |
| `--header-row N` | force the header row (default: automatic) |
| `--alias "الجوال=الموبايل"` | treat a header of your file as a known one (repeatable) |
| `--fields H [H ...]` | print only these headers (exact or partial text) |
| `--list-fields` | print the headers grouped, then exit |
| `--hide-empty` | skip empty fields |
| `--sort-by H [H ...]` `--desc` | sort (first = main key) |
| `--filter EXPR` | keep matching rows (repeat = all must match) |
| `--split-by H` | one PDF per value of `H` |
| `--per-worker` | export one named profile PDF per worker. Use `-o` for the folder (default: `<excel name>_profiles`) |
| `--mask "H=N"` | show only the last `N` characters (`0` = hide all) |
| `--mask-char C` | hiding character (default `•`) |
| `--password [PASS]` | encrypt the PDF (no value → asked on screen) |
| `--no-copy` `--no-print` | forbid copying text / printing |
| `--no-report` `--check-only` | skip the report / make only the report |
| `--preset NAME` | use a layout preset saved in `settings.json` |
| `--layout FILE.json` | use a layout exported from the window |
| `--label "H=printed label"` | print a header under another name (repeatable, optional) |
| `--one-page` | require one page per worker |
| `--summary` `--summary-fields H [H ...]` | summary page after the index / fields to count |
| `--required H [H ...]` | required fields (completeness is measured on these only) |
| `--lists-sheet NAME` `--no-lists-check` | lists sheet (default `خيارات`) / disable the values check |
| `--css FILE` | use another design file |
| `--columns N` `--label-size N` `--value-size N` | one-off override of the CSS |
| `--page-size A5\|A4` | portrait paper size (default A5) |
| `--exclude-hidden` | omit saved hidden worksheet rows from PDFs |
| `--group-by-header-color` | override PDF groups using matching solid header fills |
| `--source-column FIELD=B` | choose a source column for a duplicated heading |
| `--font PATH_OR_NAME` `--bold-font PATH` | font for this run |
| `--settings FILE` | another settings file |

**Filter expressions**

| Expression | Meaning |
|---|---|
| `H=v` | equals |
| `H=a\|b` | equals one of |
| `H!=v` | not equal |
| `H~text` / `H!~text` | contains / does not contain |
| `H^=text` | starts with |
| `H?` / `H!?` | not empty / empty |

Examples:

```bash
# only first and second category, sorted by department then name, one PDF per department
python make_profiles.py staff.xlsx --filter "الفئة=الأولى|الثانية" ^
    --sort-by "مكان العمل (القسم )" "الاسم الثلاثي" --split-by "مكان العمل (القسم )"

# protect the file and hide most of the national ID
python make_profiles.py staff.xlsx --password --mask "الرقم الوطني=4" --no-copy
```

> `^` is the line-continuation character of Windows `cmd`; use `\` on Linux/macOS (or write it on one line).

---

## Input file requirements

| Rule | Details |
|---|---|
| Formats | `.xlsx` `.xlsm` `.xls` `.csv` `.tsv` `.txt` (CSV: encoding and separator detected) |
| Layout | headers in one row, **one worker per row** below |
| Header row | detected automatically; title lines above are skipped |
| Name | from `الاسم الثلاثي`; if missing, first + father + last name |
| Job line under the name | `العمل المسند إليه (المسمى الوظيفي الحالي)` and `مكان العمل (القسم )` |
| Formulas | the last **saved** values are read |
| Phone / ID columns | format them as **Text** in Excel, or leading zeros are lost before the script sees them |

**Headers**

- Spelling variants are matched to the program's names (أ/إ/ا، ى/ي، ة/ه، extra spaces, diacritics); very close
  spellings too — those are listed in the report so you can verify.
- Your own matches: `--alias "الجوال=الموبايل"` or `"aliases"` in `settings.json`.
- Duplicate headers are kept apart: the second becomes `الموبايل (2)`.

---

## Layouts, groups, labels and presets

| Item | Meaning |
|---|---|
| **Group** | a titled block of fields; its order and the order of its fields = the order in the PDF |
| **Columns per group** | e.g. contact details in 2 columns, personal data in 4. Groups without an override use **أعمدة الملف**. |
| **Colour per group** | the group title gets that colour (text) with a light tint behind it |
| **Printed label** | optional: the PDF prints this text instead of the Excel header. Empty = the original header |
| **Unused** | fields that are never printed |
| **Preset** | a named layout: groups (+ their columns/colours), unused fields, labels, masks, one-page option |
| **Export / import** | a preset as a small `.json` file you can give to a colleague (`--layout file.json`) |

Typical use: one preset **"كامل"** for the HR office and one **"لمدير القسم"** that hides the national ID and the notes.

```json
{"version": 1, "name": "لمدير القسم",
 "layout": {
   "groups": [{"title": "الأساسية", "fields": ["الاسم الاول", "الكنية"], "columns": 2, "color": "#7a1f3d"}],
   "hidden": ["الرقم الوطني"],
   "labels": {"العمل المسند إليه (المسمى الوظيفي الحالي)": "المسمى الوظيفي"},
   "mask": {}, "one_page": true}}
```

---

## Lists check, required fields, summary, one page

**Values against your lists** — the sheet `خيارات` (name changeable: `--lists-sheet` / window) holds one column per
dropdown. Every value in your data that is **not in its list** is reported (e.g. `الأولى` when the list says `أولى`).

- A list column is linked to a data header automatically when the names are the same (underscores count as spaces) or
  very close. Other links go in `settings.json`:
  ```json
  "lists_map": {"مثبت_او_متعاقد": "مثبت / عقد", "الحالة": "حالة العامل الوظيفية"}
  ```
- The report lists **every link that was made** (`مطابق / تقريبي / يدوي`) and every list that could not be linked,
  so you can verify them. Please check the defaults I put in `lists_map` — they are guesses from the header names.
- Spelling differences such as أ/ا or ى/ي are tolerated; a CSV file has no lists sheet, so the check is skipped.

**Required fields and completeness** — choose the fields that must be filled (tab الفحص والملخص, or `--required`).
Completeness is measured **only on those fields**: each profile shows `اكتمال الحقول المطلوبة 75%` in its header and a
red line listing what is missing; the report lists the incomplete files. No required fields = nothing is shown.

**Summary page** — after the index: number of workers, completeness (if required fields are set) and bar charts for
the chosen fields (default: department, category, gender, contract type — those that exist). Each field shows its
top 10 values + "أخرى". The page follows the filter and each split file has its own.

**One page per worker** — the font and spacing shrink (down to about 45 %) until the profile fits one page.
If it still does not fit, it continues on a second page.

---

## Design with CSS

The selected CSS file controls the look. Open it with the design panel’s edit button, save your changes, and export again.

```css
:root { --primary: #7a1f3d; --light: #f7e9ee; }   /* colors used everywhere */
.profile { columns: 3; }                          /* columns in each profile */
.value   { font-size: 20pt; }                     /* big values */
body     { font-family: "Arial"; }                /* Tajawal | Arial | Tahoma | Segoe UI | path.ttf */
.index-title { content: "قائمة العاملين"; }       /* change a text */
```

> The renderer supports a small CSS subset. Use the bundled themes as examples of supported selectors and properties.
> Selectors match by exact text and the last rule wins. Omitted properties use the built-in base rules.
> Select `styles/00-damascus-editorial.css` to return to the default design.

| Value type | Accepted |
|---|---|
| Colors | `#rgb` `#rrggbb` `rgb(r,g,b)` `white` `black` `red` ... or `var(--name)` |
| Lengths (`height`, `margin`, `gap`, `row-height`) | `mm` `cm` `pt` `px` `in` (bare number = mm) |
| `font-size` | `pt` or `px` (bare number = pt) |
| Text | `content: "text";` |
| `@page margin` | order: top right bottom left |
| `columns` | 1–6 (profile and index) |

Other design file without touching this one: `--css my_design.css`, or the window.

---

## Settings file (`settings.json`)

Written by **حفظ كافتراضي**; you can also edit it by hand. Command-line options override it for one run.

| Key | Meaning |
|---|---|
| `css` | design file (`""` = `style.css`) |
| `groups` | `[{"title": "...", "fields": ["header", ...], "columns": 2, "color": "#7a1f3d"}]` — order = order in the PDF (`[]` = built-in groups; `columns`/`color` optional) |
| `hidden` | headers never printed |
| `fields` | quick filter: print only these headers |
| `hide_empty` | skip empty fields |
| `sheet`, `header_row` | sheet name; header row (`0` = automatic) |
| `aliases`, `fuzzy_headers` | header matching |
| `sort_by`, `sort_desc` | sorting |
| `filters` | `[{"field": "...", "op": "equals", "value": "..."}]` — ops: `equals` `not_equals` `contains` `not_contains` `starts_with` `in` `not_in` `empty` `not_empty` |
| `split_by` | one PDF per value |
| `mask`, `mask_char` | `{"الرقم الوطني": 4}` |
| `pdf_no_copy`, `pdf_no_print` | PDF permissions |
| `labels` | `{"header": "printed label"}` |
| `presets`, `preset`, `layout_file` | named layouts / the one to use / a layout `.json` file |
| `one_page` | Require one page per worker. Tighten spacing first, then scale the type further as needed to keep every field. |
| `summary`, `summary_fields` | summary page |
| `required`, `show_completeness` | required fields; show the completeness in the profile |
| `check_lists`, `lists_sheet`, `lists_map` | values-vs-lists check |
| `check_report`, `check_only` | report options |
| `page_size` | `"A5"` by default or `"A4"` |
| `profile_name_column` | Worksheet column for profile titles and index entries (`""` = automatic) |
| `font`, `bold_font` | font name or `.ttf` path (overrides the CSS) |
| `columns`, `label_size`, `value_size` | optional overrides of the CSS (`null` = use CSS) |

> The PDF password is **never** saved in this file.

---

For reusable checks before opening the app, see [contributor CSV preflight](https://github.com/Hjjar-AI/Notes/blob/Final/tools/data-import/README.md) and [import identity and workbook review](https://github.com/Hjjar-AI/Notes/blob/Final/operations/data-and-reliability/data-imports-and-editorial-provenance.md).

## Check report

Written next to the PDF as `<name>_check.txt` (disable with `--no-report`; `--check-only` makes only the report).

| Check | Example |
|---|---|
| Rows without a name | `صف 8` |
| Duplicate national IDs | shown masked (`•••••••8901`) |
| ID with a different length / non-digits | |
| Phone numbers whose leading `0` was probably lost | `933111222` |
| Unreadable dates / impossible years | `غير معروف` |
| Values not in the lists sheet | `الأولى` when the list says `أولى` (+ the list of links made) |
| Required fields missing | per worker, and the average completeness |
| Duplicate names | may be different people |
| Renamed / matched headers | `fuzzy` matches need your verification |

Text dates such as `5/3/1985` are converted automatically to `1985-03-05`.

---

## Privacy

| Tool | How |
|---|---|
| **PDF password** | AES encryption: window tab الخصوصية, or `--password`. Not stored anywhere — **if you forget it, the PDF cannot be opened** |
| **No copy / no print** | permissions inside the encrypted PDF |
| **Masking** | `--mask "الرقم الوطني=4"` → `•••••••8901` (the report always shows only the last 4 digits) |

> 🔒 The PDF and the report still contain personal data. Keep them in a safe place and share them only with people
> who need them.

---

## Python versions and platforms

| Platform | Status |
|---|---|
| Windows | main target (GUI + command line) |
| Linux | works (`python3-tk` needed for the window) |
| macOS | should work like Windows (not tested) |
| Android | not as an app; only via Termux with the command line (not tested) |

Python **3.8 and newer**. On 3.8, `pip` installs older compatible library versions by itself (checked: `fpdf2` 2.8.3,
`Pillow` 10.4, `uharfbuzz` 0.51). If an install fails, first run `python -m pip install --upgrade pip`.

---

## Bundling to an EXE

Use the workflows and build commands below for this project's executable. See [Windows packaging](https://github.com/Hjjar-AI/Notes/blob/Final/operations/deployment/windows-packaging.md) and [release bundle verification](https://github.com/Hjjar-AI/Notes/blob/Final/operations/deployment/verify-release-bundles.md) for the shared target-machine checks.

### GitHub Actions builds

Run these workflows from **Actions → Run workflow** and download the artifact from the run summary.

| Workflow | Artifact |
|---|---|
| **build-windows-exe** | Portable ZIPs for Windows x64 and x86. Each uses a matching Python architecture. |
| **build-linux** | Portable Linux x64 `.tar.gz` built in an Ubuntu 22.04 container. |
| **build-windows7-experimental** | Experimental Windows 7 x86 ZIP built with pinned Python 3.8 dependencies. It includes the file picker and standard PDF export. Drag-and-drop and password protection are omitted from this build. |

Build and test workflows run manually. The build jobs run tests and open a fake Arabic workbook using the packaged GUI. The packaged CLI then exports A5 and A4 PDFs and checks page sizes, the embedded Arabic glyph map, and index links. The current Windows and Linux builds also check password-protected export.

The Windows smoke tests run on GitHub's Windows Server image. Check the package on a real Windows 10 or Windows 7 machine or VM before calling it compatible with that version. The Windows 7 build is labeled experimental because it uses an older Python runtime and the hosted smoke test cannot exercise Windows 7 itself.

### Build locally

On Windows, use the architecture of Python you intend to distribute and run:

```bat
build_exe.bat
```

On Linux, install Tk (`sudo apt install python3-tk` on Ubuntu), activate a virtual environment, and run:

```bash
python -m pip install -r requirements.txt "pyinstaller>=6"
python packaging/build_bundle.py
```

Copy the whole `dist/WorkerProfiles` directory. Run `WorkerProfiles.exe` on Windows or `./WorkerProfiles` on Linux. The folder also contains `WorkerProfilesCLI`, the libraries, the Tajawal fonts and their license, and the PDF styles. Existing `settings.json` and `recent.json` files are kept out of the build. For an update, keep your existing `settings.json` and any custom CSS.

### Check on the target desktop

- Open a fake Arabic workbook in the GUI and export A5 and A4 profiles.
- Confirm the Arabic text is connected, and use a worker's index link and return link.
- If the package includes password protection, open an encrypted PDF with its password.

---

## Troubleshooting

| Problem | Fix |
|---|---|
| `ModuleNotFoundError: fpdf` (or another) | `pip install -r requirements.txt` |
| Arabic letters are separated / reversed | `uharfbuzz` is missing: `pip install uharfbuzz` |
| Boxes instead of letters | the font has no Arabic: use `Tajawal` or give a `.ttf` with `--font` |
| `.xls` does not open | `pip install xlrd` or save the file as `.xlsx` |
| "PDF password needs cryptography" | `pip install cryptography` |
| Window does not start on Linux | `sudo apt install python3-tk` |
| Dropping a file does nothing | `pip install tkinterdnd2` (otherwise use the button) |
| Every value is reported as "not in list" | the list column is linked to the wrong header: fix `lists_map` (see the end of the report) |
| Wrong row used as headers | set the header row manually (window / `--header-row`) |
| A column is missing in the PDF | it may be in the group **غير مستخدمة** (hidden) or hidden by `--fields` |
| Phone numbers lost their `0` | format the column as **Text** in Excel (CSV keeps them as they are) |
| Design change has no effect | the selector/property must already exist in `style.css`; check spelling |
| Want the original design back | delete `style.css` and run again |
| Original settings back | delete `settings.json` |


---

## Development

```bash
pip install -r requirements.txt pytest pypdf
python download_fonts.py
python -m pytest -q
```

- **GitHub Actions tests** run manually on Linux with Python 3.10 and 3.12 and on Windows x64 and x86 with Python 3.12. Each job requires Tk GUI tests and uploads branch coverage. Python 3.8 keeps its separate Linux compatibility job.
- The build workflows produce downloadable Windows and Linux archives. See [GitHub Actions builds](#github-actions-builds).
- **Never commit staff data.** `.gitignore` blocks `*.xlsx`, `*.xls`, `*.csv`, generated PDFs, reports and `settings.json`.
