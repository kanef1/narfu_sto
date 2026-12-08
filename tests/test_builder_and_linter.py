"""Интеграционные тесты сборки DOCX и линтера СТО 2026."""

import subprocess
from pathlib import Path

from safu_docgen.builder import build_document
from safu_docgen.linter import check_docx
from safu_docgen.schema import load_spec

EXAMPLES = Path(__file__).resolve().parent.parent / "examples"


def test_build_rgr_example_and_lint(tmp_path: Path):
    spec, base_dir = load_spec(EXAMPLES / "rgr_sample.yaml")
    out_docx = tmp_path / "rgr_out.docx"
    res = build_document(spec, base_dir, out_docx, export_pdf=True)

    assert out_docx.exists()
    pdf_path = Path(res["pdf_path"])
    assert pdf_path.exists()

    lint = check_docx(out_docx, check_pdf=True)
    assert lint.ok, f"Ошибки линтера: {lint.errors}"

    # Проверяем нумерацию страниц в PDF: титул (1), задание (2), лист замечаний (3), Оглавление (4)
    txt = subprocess.run(["pdftotext", str(pdf_path), "-"], capture_output=True, text=True, check=True).stdout
    pages = txt.split("\f")[:-1]
    assert len(pages) >= 6
    # На первых трёх страницах не должно быть одиночных цифр номера страницы в самом низу
    for idx in range(3):
        last_line = [ln.strip() for ln in pages[idx].splitlines() if ln.strip()][-1]
        assert last_line != str(idx + 1), f"На ненумерованной стр. {idx+1} обнаружен номер страницы!"
    assert "Оглавление" in pages[3]
    last_toc_line = [ln.strip() for ln in pages[3].splitlines() if ln.strip()][-1]
    assert last_toc_line == "4", f"На странице Оглавления ожидался номер 4, получено: {last_toc_line!r}"
    # Нативный лист задания содержит текст и таблицу варианта (не картинку)
    assert "ЗАДАНИЕ НА РАСЧЕТНО-ГРАФИЧЕСКУЮ РАБОТУ" in pages[1]
    assert "controller" in pages[1]
    # В списке источников нет двойных точек после сокращений (например Inc..)
    assert "Inc.." not in pages[-1]


def test_build_coursework_example_and_lint(tmp_path: Path):
    spec, base_dir = load_spec(EXAMPLES / "coursework_sample.yaml")
    out_docx = tmp_path / "cw_out.docx"
    res = build_document(spec, base_dir, out_docx, export_pdf=True)
    assert out_docx.exists()

    lint = check_docx(out_docx, check_pdf=True)
    assert lint.ok, f"Ошибки линтера: {lint.errors}"
    assert res["stats"]["sources"] == 1
    assert res["stats"]["appendices"] == 1
