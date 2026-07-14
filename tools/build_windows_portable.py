from __future__ import annotations

import argparse
import shutil
import subprocess
import sys
import tempfile
import urllib.request
import zipfile
from pathlib import Path


PYTHON_VERSION = "3.12.8"
PYTHON_EMBED_URL = (
    f"https://www.python.org/ftp/python/{PYTHON_VERSION}/"
    f"python-{PYTHON_VERSION}-embed-amd64.zip"
)
DEPENDENCIES = ["openpyxl==3.1.5", "et_xmlfile==2.0.0"]


def main() -> int:
    parser = argparse.ArgumentParser(description="Build a Windows portable package with embedded Python.")
    parser.add_argument("--output-dir", default="dist/doccenter-llms-windows")
    parser.add_argument("--python-url", default=PYTHON_EMBED_URL)
    args = parser.parse_args()

    repo_root = Path(__file__).resolve().parents[1]
    output_dir = (repo_root / args.output_dir).resolve()
    python_dir = output_dir / "python"
    package_src = output_dir / "src"

    if output_dir.exists():
        shutil.rmtree(output_dir)
    python_dir.mkdir(parents=True)
    package_src.mkdir(parents=True)

    with tempfile.TemporaryDirectory() as tmp_name:
        tmp_dir = Path(tmp_name)
        python_zip = tmp_dir / "python-embed.zip"
        wheels_dir = tmp_dir / "wheels"
        wheels_dir.mkdir()

        print(f"Downloading Python embeddable package: {args.python_url}")
        download(args.python_url, python_zip)

        print("Extracting Python runtime")
        with zipfile.ZipFile(python_zip) as archive:
            archive.extractall(python_dir)

        print("Downloading Python dependencies")
        subprocess.run(
            [
                sys.executable,
                "-m",
                "pip",
                "download",
                "--only-binary=:all:",
                "--dest",
                str(wheels_dir),
                *DEPENDENCIES,
            ],
            check=True,
        )

        site_packages = python_dir / "Lib" / "site-packages"
        site_packages.mkdir(parents=True)
        for wheel in wheels_dir.glob("*.whl"):
            print(f"Extracting dependency: {wheel.name}")
            with zipfile.ZipFile(wheel) as archive:
                archive.extractall(site_packages)

    configure_embedded_python(python_dir)
    shutil.copy2(repo_root / "src" / "cli.py", package_src / "cli.py")
    write_run_cmd(output_dir)
    shutil.copy2(repo_root / "README.md", output_dir / "README.md")
    archive_path = shutil.make_archive(str(output_dir), "zip", output_dir)

    print(f"Windows portable package created: {output_dir}")
    print(f"Windows portable zip created: {archive_path}")
    print("Copy this folder to Windows and run run.cmd.")
    return 0


def download(url: str, target: Path) -> None:
    request = urllib.request.Request(url, headers={"User-Agent": "doccenter-llms-build/0.1"})
    with urllib.request.urlopen(request, timeout=120) as response:
        target.write_bytes(response.read())


def configure_embedded_python(python_dir: Path) -> None:
    pth_files = list(python_dir.glob("python*._pth"))
    if not pth_files:
        raise RuntimeError("Could not find python ._pth file in embedded runtime.")
    pth_file = pth_files[0]
    lines = []
    for line in pth_file.read_text(encoding="utf-8").splitlines():
        if line.strip() == "#import site":
            lines.append("import site")
        else:
            lines.append(line)
    if "Lib\\site-packages" not in lines:
        lines.insert(-1 if lines and lines[-1] == "import site" else len(lines), "Lib\\site-packages")
    pth_file.write_text("\n".join(lines) + "\n", encoding="utf-8")


def write_run_cmd(output_dir: Path) -> None:
    run_cmd = output_dir / "run.cmd"
    run_cmd.write_text(
        """@echo off
setlocal
cd /d "%~dp0"

if "%~1"=="" (
  python\\python.exe src\\cli.py build --output-dir outputs\\current --concurrency 16 --retry 3 --timeout 30
) else (
  python\\python.exe src\\cli.py %*
)

echo.
echo Done. Press any key to close this window.
pause >nul
""",
        encoding="utf-8",
    )


if __name__ == "__main__":
    raise SystemExit(main())
