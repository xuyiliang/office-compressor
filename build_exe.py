"""PyInstaller packaging script to build standalone Windows .exe executables."""

from __future__ import annotations

import argparse
import subprocess
import sys
from pathlib import Path

from make_icon import create_app_icon

ROOT_DIR = Path(__file__).resolve().parent


def build(build_cli: bool = False) -> None:
    icon_path = ROOT_DIR / "assets" / "app.ico"
    if not icon_path.exists():
        create_app_icon(icon_path)

    common_args = [
        sys.executable,
        "-m",
        "PyInstaller",
        "--noconfirm",
        "--clean",
        "--onefile",
        f"--icon={icon_path}",
        f"--add-data={icon_path};assets",
        "--hidden-import=win32com.client",
        "--hidden-import=pythoncom",
        "--hidden-import=pywintypes",
        "--exclude-module=matplotlib",
        "--exclude-module=numpy",
        "--exclude-module=scipy",
        "--exclude-module=pandas",
        "--exclude-module=pytest",
    ]

    gui_cmd = [
        *common_args,
        "--windowed",
        "--name=OfficeCompressor",
        str(ROOT_DIR / "main.py"),
    ]
    print("Building GUI executable...")
    subprocess.run(gui_cmd, cwd=ROOT_DIR, check=True)

    if build_cli:
        cli_cmd = [
            *common_args,
            "--console",
            "--name=OfficeCompressor-CLI",
            str(ROOT_DIR / "cli.py"),
        ]
        print("Building CLI executable...")
        subprocess.run(cli_cmd, cwd=ROOT_DIR, check=True)

    print("Build finished. Output in:", ROOT_DIR / "dist")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Build standalone .exe with PyInstaller")
    parser.add_argument("--cli", action="store_true", help="Also build OfficeCompressor-CLI.exe")
    ns = parser.parse_args()
    build(build_cli=ns.cli)
