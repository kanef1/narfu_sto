"""Кроссплатформенный поиск внешних инструментов (Linux, macOS, Windows)."""

from __future__ import annotations

import os
import shutil
import subprocess
import sys
from pathlib import Path


def _first_existing(candidates: list[Path]) -> str | None:
    for p in candidates:
        if p.exists() and p.is_file():
            return str(p)
    return None


def find_libreoffice() -> str:
    """Находит исполняемый файл LibreOffice (`soffice` / `libreoffice`) на Linux, macOS и Windows."""
    env_bin = os.environ.get("SAFU_LIBREOFFICE_BIN")
    if env_bin and Path(env_bin).exists():
        return env_bin

    for name in ("soffice", "libreoffice", "soffice.exe"):
        found = shutil.which(name)
        if found:
            return found

    candidates: list[Path] = []
    if sys.platform == "darwin":
        candidates.extend(
            [
                Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"),
                Path.home() / "Applications/LibreOffice.app/Contents/MacOS/soffice",
            ]
        )
    elif sys.platform == "win32":
        for env_var in ("ProgramFiles", "ProgramFiles(x86)", "LocalAppData"):
            base = os.environ.get(env_var)
            if base:
                candidates.append(Path(base) / "LibreOffice/program/soffice.exe")

    hit = _first_existing(candidates)
    if hit:
        return hit

    raise FileNotFoundError(
        "Не найден LibreOffice (soffice/libreoffice). Установите LibreOffice "
        "или укажите путь через переменную окружения SAFU_LIBREOFFICE_BIN."
    )


def find_pdftotext() -> str:
    """Находит утилиту `pdftotext` из пакета Poppler на Linux, macOS и Windows."""
    env_bin = os.environ.get("SAFU_PDFTOTEXT_BIN")
    if env_bin and Path(env_bin).exists():
        return env_bin

    for name in ("pdftotext", "pdftotext.exe"):
        found = shutil.which(name)
        if found:
            return found

    candidates: list[Path] = []
    if sys.platform == "darwin":
        candidates.extend(
            [
                Path("/opt/homebrew/bin/pdftotext"),
                Path("/usr/local/bin/pdftotext"),
            ]
        )
    elif sys.platform == "win32":
        candidates.extend(
            [
                Path.home() / "scoop/shims/pdftotext.exe",
                Path("C:/ProgramData/chocolatey/bin/pdftotext.exe"),
                Path("C:/Program Files/poppler/Library/bin/pdftotext.exe"),
            ]
        )

    hit = _first_existing(candidates)
    if hit:
        return hit

    raise FileNotFoundError(
        "Не найден pdftotext (Poppler). Установите poppler (apt/pacman/brew/winget) "
        "или укажите путь через SAFU_PDFTOTEXT_BIN."
    )


def find_browser() -> str:
    """Находит Chromium / Google Chrome / Microsoft Edge для headless-рендера .ansi."""
    env_bin = os.environ.get("SAFU_BROWSER_BIN")
    if env_bin and Path(env_bin).exists():
        return env_bin

    for name in (
        "chromium",
        "chromium-browser",
        "google-chrome",
        "google-chrome-stable",
        "chrome",
        "chrome.exe",
        "msedge",
        "msedge.exe",
    ):
        found = shutil.which(name)
        if found:
            return found

    candidates: list[Path] = []
    if sys.platform == "darwin":
        candidates.extend(
            [
                Path("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"),
                Path("/Applications/Chromium.app/Contents/MacOS/Chromium"),
                Path("/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge"),
            ]
        )
    elif sys.platform == "win32":
        for env_var in ("ProgramFiles", "ProgramFiles(x86)", "LocalAppData"):
            base = os.environ.get(env_var)
            if base:
                b = Path(base)
                candidates.extend(
                    [
                        b / "Google/Chrome/Application/chrome.exe",
                        b / "Chromium/Application/chrome.exe",
                        b / "Microsoft/Edge/Application/msedge.exe",
                    ]
                )

    hit = _first_existing(candidates)
    if hit:
        return hit

    raise FileNotFoundError(
        "Не найден Chromium / Google Chrome / Edge для рендера .ansi. "
        "Установите браузер или укажите путь через SAFU_BROWSER_BIN."
    )


def convert_docx_to_pdf(docx_path: Path, out_dir: Path) -> Path:
    """Конвертирует DOCX в PDF через LibreOffice в headless-режиме."""
    lo_bin = find_libreoffice()
    out_dir.mkdir(parents=True, exist_ok=True)
    subprocess.run(
        [lo_bin, "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(docx_path)],
        check=True,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )
    return out_dir / docx_path.with_suffix(".pdf").name


def extract_pdf_pages(pdf_path: Path) -> list[str]:
    """Извлекает текст каждой страницы PDF (список строк по страницам)."""
    pdftotext_bin = find_pdftotext()
    res = subprocess.run(
        [pdftotext_bin, str(pdf_path), "-"],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=True,
    )
    pages = res.stdout.split("\f")
    if pages and not pages[-1].strip():
        pages = pages[:-1]
    return pages
