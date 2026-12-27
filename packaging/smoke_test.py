"""Exercise an extracted portable bundle using fake Arabic worker data."""
import argparse
from pathlib import Path
import struct
import subprocess
import tempfile

from openpyxl import Workbook
from pypdf import PdfReader


SHEET = "العاملون"
WORKERS = ("سلامة علي منصور", "ريم أحمد الخطيب")
PAPER_MM = {"A5": (148, 210), "A4": (210, 297)}


def make_workbook(path):
    book = Workbook()
    sheet = book.active
    sheet.title = SHEET
    sheet.append(["الاسم الثلاثي", "مكان العمل (القسم )", "ملاحظات"])
    for name in WORKERS:
        sheet.append([name, "الدعم IT", "عينة PDF لاختبار العرض"])
    book.save(path)


def check_architecture(executable, arch):
    with executable.open("rb") as stream:
        magic = stream.read(4)
        if magic == b"\x7fELF":
            stream.seek(18)
            matches = arch == "x64" and stream.read(2) == b"\x3e\x00"
        elif magic.startswith(b"MZ"):
            stream.seek(0x3C)
            offset, = struct.unpack("<I", stream.read(4))
            stream.seek(offset)
            signature, machine = struct.unpack("<4sH", stream.read(6))
            matches = signature == b"PE\0\0" and machine == {"x86": 0x14C, "x64": 0x8664}[arch]
        else:
            matches = False
    if not matches:
        raise RuntimeError(f"{executable.name} is not a {arch} executable")


def run_checked(command, cwd):
    result = subprocess.run(command, cwd=cwd, timeout=90, capture_output=True, encoding="utf-8", errors="replace")
    if result.returncode:
        raise RuntimeError(f"{Path(command[0]).name} exited with {result.returncode}:\n"
                           f"{result.stdout}{result.stderr}")


def verify_pdf(path, size, password=None):
    pdf = PdfReader(path)
    if bool(pdf.is_encrypted) != bool(password) or (password and not pdf.decrypt(password)):
        raise RuntimeError(f"{size}: unexpected PDF password behavior")
    if len(pdf.pages) != 3 or len(pdf.outline) != len(WORKERS):
        raise RuntimeError(f"{size}: expected an index and two worker profiles")
    for page in pdf.pages:
        dimensions = (float(page.mediabox.width) * 25.4 / 72, float(page.mediabox.height) * 25.4 / 72)
        if any(abs(actual - expected) > 0.05 for actual, expected in zip(dimensions, PAPER_MM[size])):
            raise RuntimeError(f"{size}: wrong page dimensions {dimensions}")
    index = pdf.pages[0]
    targets = {link.get_object()["/Dest"][0].idnum for link in index.get("/Annots", [])}
    for name, outline in zip(WORKERS, pdf.outline):
        page = pdf.pages[pdf.get_destination_page_number(outline)]
        backlinks = {link.get_object()["/Dest"][0].idnum for link in page.get("/Annots", [])}
        if name not in index.extract_text() or name not in page.extract_text():
            raise RuntimeError(f"{size}: Arabic worker name missing from the index or profile: {name}")
        if page.indirect_reference.idnum not in targets or index.indirect_reference.idnum not in backlinks:
            raise RuntimeError(f"{size}: missing link between the index and profile")
    font_maps = [font.get_object()["/ToUnicode"].get_data().lower()
                 for font in index["/Resources"]["/Font"].values() if "/ToUnicode" in font.get_object()]
    if not any(b"<06440627>" in mapping for mapping in font_maps):
        raise RuntimeError(f"{size}: the embedded font map is missing the joined Arabic lam-alef glyph")


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("bundle", type=Path)
    parser.add_argument("--arch", choices=("x86", "x64"), required=True)
    parser.add_argument("--check-password", action="store_true")
    args = parser.parse_args()
    bundle = args.bundle.resolve()
    suffix = ".exe" if (bundle / "WorkerProfiles.exe").is_file() else ""
    gui = bundle / ("WorkerProfiles" + suffix)
    cli = bundle / ("WorkerProfilesCLI" + suffix)
    for executable in (gui, cli):
        check_architecture(executable, args.arch)
    assets = (bundle / "style.css", bundle / "fonts" / "Tajawal-Regular.ttf",
              bundle / "fonts" / "Tajawal-Bold.ttf", bundle / "fonts" / "OFL.txt",
              bundle / "styles" / "rounded-border.css", bundle / "styles" / "raised-edges.css",
              bundle / "styles" / "old-paper.css", bundle / "styles" / "00-syrian-identity.css",
              bundle / "styles" / "00-damascus-editorial.css",
              bundle / "styles" / "syrian-eagle-watermark.png",
              bundle / "styles" / "classic-blue.css")
    if not all(asset.is_file() for asset in assets) or len(list((bundle / "styles").glob("*.css"))) < 10:
        raise RuntimeError("The bundle is missing fonts, a font license, or PDF styles")

    with tempfile.TemporaryDirectory(prefix="muarrif-smoke-") as temporary:
        workspace = Path(temporary)
        workbook = workspace / "sample workbook.xlsx"
        make_workbook(workbook)
        run_checked([str(gui), "--smoke-test", str(workbook)], workspace)
        for size in PAPER_MM:
            output = workspace / f"sample-{size}.pdf"
            arguments = [str(cli), str(workbook), "--settings", str(workspace / "settings.json"),
                         "--sheet", SHEET, "--page-size", size, "--no-report", "-o", str(output)]
            if size == "A4":
                arguments += ["--css", str(bundle / "styles" / "open.css")]
            password = None
            if size == "A4" and args.check_password:
                password = "sample-test-password"
                arguments += ["--password", password]
            run_checked(arguments, workspace)
            verify_pdf(output, size, password)

    print("Packaged GUI opened the workbook and the CLI exported linked, shaped A5 and A4 PDFs.")


if __name__ == "__main__":
    main()
