from importlib.util import find_spec
from pathlib import Path

from PyInstaller.utils.hooks import collect_all


root = Path(SPECPATH).resolve().parent


def package_files(names):
    data, binaries, imports = [], [], []
    for name in names:
        if find_spec(name) is None:
            continue
        package_data, package_binaries, package_imports = collect_all(name)
        data.extend(package_data)
        binaries.extend(package_binaries)
        imports.extend(package_imports)
    return data, binaries, imports


def analyze(source, files):
    data, binaries, imports = files
    return Analysis(
        [str(root / source)],
        pathex=[str(root)],
        datas=data,
        binaries=binaries,
        hiddenimports=imports,
    )


common = package_files(("fpdf", "uharfbuzz"))
gui_files = package_files(("tkinterdnd2",))
gui = analyze("packaging/gui_entry.py", tuple(a + b for a, b in zip(common, gui_files)))
cli = analyze("make_profiles.py", common)
python_options = [("X utf8", None, "OPTION")]
gui_exe = EXE(PYZ(gui.pure), gui.scripts, python_options, exclude_binaries=True, name="WorkerProfiles",
              console=False, upx=False)
cli_exe = EXE(PYZ(cli.pure), cli.scripts, python_options, exclude_binaries=True, name="WorkerProfilesCLI",
              console=True, upx=False)
bundle = COLLECT(gui_exe, cli_exe, gui.binaries, cli.binaries, gui.datas, cli.datas,
                 name="WorkerProfiles", upx=False)
