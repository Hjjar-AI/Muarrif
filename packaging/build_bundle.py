"""Build the GUI and CLI into one portable Muarrif directory."""
from pathlib import Path
import shutil
import subprocess
import sys


ROOT = Path(__file__).resolve().parents[1]


def main():
    subprocess.run([
        sys.executable, "-m", "PyInstaller", "--noconfirm", "--clean",
        str(ROOT / "packaging" / "WorkerProfiles.spec"),
    ], cwd=ROOT, check=True)
    bundle = ROOT / "dist" / "WorkerProfiles"
    for directory in ("fonts", "styles"):
        shutil.copytree(ROOT / directory, bundle / directory, dirs_exist_ok=True)
    shutil.copy2(ROOT / "style.css", bundle)
    print(f"Built {bundle}")


if __name__ == "__main__":
    main()
