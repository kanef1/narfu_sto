"""Тесты кроссплатформенного поиска утилит (Linux / macOS / Windows)."""

from __future__ import annotations

import subprocess
from pathlib import Path

import pytest

from safu_docgen import platform_tools
from safu_docgen.ansi_render import render_ansi_to_png


def test_env_overrides_take_precedence(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    fake_lo = tmp_path / "soffice"
    fake_pdf = tmp_path / "pdftotext"
    fake_br = tmp_path / "chrome"
    for p in (fake_lo, fake_pdf, fake_br):
        p.write_text("#!/bin/sh\n", encoding="utf-8")

    monkeypatch.setenv("SAFU_LIBREOFFICE_BIN", str(fake_lo))
    monkeypatch.setenv("SAFU_PDFTOTEXT_BIN", str(fake_pdf))
    monkeypatch.setenv("SAFU_BROWSER_BIN", str(fake_br))

    assert platform_tools.find_libreoffice() == str(fake_lo)
    assert platform_tools.find_pdftotext() == str(fake_pdf)
    assert platform_tools.find_browser() == str(fake_br)


def test_missing_tools_raise_helpful_errors(monkeypatch: pytest.MonkeyPatch) -> None:
    for var in ("SAFU_LIBREOFFICE_BIN", "SAFU_PDFTOTEXT_BIN", "SAFU_BROWSER_BIN"):
        monkeypatch.delenv(var, raising=False)
    monkeypatch.setattr(platform_tools.shutil, "which", lambda _: None)
    monkeypatch.setattr(platform_tools.sys, "platform", "linux")

    with pytest.raises(FileNotFoundError, match="SAFU_LIBREOFFICE_BIN"):
        platform_tools.find_libreoffice()
    with pytest.raises(FileNotFoundError, match="SAFU_PDFTOTEXT_BIN"):
        platform_tools.find_pdftotext()
    with pytest.raises(FileNotFoundError, match="SAFU_BROWSER_BIN"):
        platform_tools.find_browser()


def test_windows_and_macos_candidate_lookup(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    for var in ("SAFU_LIBREOFFICE_BIN", "SAFU_PDFTOTEXT_BIN", "SAFU_BROWSER_BIN"):
        monkeypatch.delenv(var, raising=False)
    monkeypatch.setattr(platform_tools.shutil, "which", lambda _: None)

    win_prog = tmp_path / "ProgramFiles"
    lo_exe = win_prog / "LibreOffice/program/soffice.exe"
    lo_exe.parent.mkdir(parents=True)
    lo_exe.write_text("exe", encoding="utf-8")

    edge_exe = win_prog / "Microsoft/Edge/Application/msedge.exe"
    edge_exe.parent.mkdir(parents=True)
    edge_exe.write_text("exe", encoding="utf-8")

    monkeypatch.setattr(platform_tools.sys, "platform", "win32")
    monkeypatch.setenv("ProgramFiles", str(win_prog))
    monkeypatch.delenv("ProgramFiles(x86)", raising=False)
    monkeypatch.delenv("LocalAppData", raising=False)

    assert platform_tools.find_libreoffice() == str(lo_exe)
    assert platform_tools.find_browser() == str(edge_exe)


def test_extract_pdf_pages_and_convert_docx(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(platform_tools, "find_libreoffice", lambda: "/usr/bin/soffice")
    monkeypatch.setattr(platform_tools, "find_pdftotext", lambda: "/usr/bin/pdftotext")

    calls: list[list[str]] = []

    def fake_run(cmd: list[str], **kwargs):
        calls.append(cmd)
        if cmd[0].endswith("pdftotext"):
            return subprocess.CompletedProcess(cmd, 0, stdout="Page 1\fPage 2\f", stderr="")
        return subprocess.CompletedProcess(cmd, 0, stdout="", stderr="")

    monkeypatch.setattr(platform_tools.subprocess, "run", fake_run)

    out_dir = tmp_path / "pdfs"
    docx_file = tmp_path / "report.docx"
    docx_file.write_bytes(b"")

    pdf_path = platform_tools.convert_docx_to_pdf(docx_file, out_dir)
    assert out_dir.exists()
    assert pdf_path == out_dir / "report.pdf"
    assert calls[0][:4] == ["/usr/bin/soffice", "--headless", "--convert-to", "pdf"]

    pages = platform_tools.extract_pdf_pages(pdf_path)
    assert pages == ["Page 1", "Page 2"]


def test_ansi_render_uses_find_browser_and_file_uri(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    from PIL import Image
    from safu_docgen import ansi_render

    monkeypatch.setattr(ansi_render, "find_browser", lambda: "/mock/browser")
    captured_cmds: list[list[str]] = []

    def fake_run(cmd: list[str], **kwargs):
        captured_cmds.append(cmd)
        shot_arg = [arg for arg in cmd if arg.startswith("--screenshot=")][0]
        shot_path = Path(shot_arg.split("=", 1)[1])
        Image.new("RGB", (400, 200), (12, 12, 12)).save(shot_path)
        return subprocess.CompletedProcess(cmd, 0)

    monkeypatch.setattr(ansi_render.subprocess, "run", fake_run)

    out_png = tmp_path / "term.png"
    render_ansi_to_png("\x1b[32mOK\x1b[0m\n", out_png)
    assert out_png.exists()
    assert captured_cmds[0][0] == "/mock/browser"
    assert captured_cmds[0][-1].startswith("file:///")
