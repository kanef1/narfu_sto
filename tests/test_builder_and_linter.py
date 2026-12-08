"""Интеграционные тесты сборки DOCX и линтера СТО 2026."""

import subprocess
import xml.etree.ElementTree as ET
import zipfile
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
    # В XML рисунков не должно быть рамки (<w:pBdr>)
    _assert_figures_have_no_pbdr(out_docx)


def _assert_figures_have_no_pbdr(docx_path: Path) -> None:
    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    with zipfile.ZipFile(docx_path) as zf:
        root = ET.fromstring(zf.read("word/document.xml"))
    drawings = [p for p in root.iter(f"{{{w_ns}}}p") if p.find(f".//{{{w_ns}}}drawing") is not None]
    assert drawings, "В тестовом документе ожидался хотя бы один рисунок (<w:drawing>)"
    for p in drawings:
        assert p.find(f".//{{{w_ns}}}pBdr") is None, "Вокруг рисунка не должно быть рамки <w:pBdr>"


def test_figure_never_adds_border_even_if_legacy_option_passed(tmp_path: Path):
    from PIL import Image

    img = tmp_path / "pic.png"
    Image.new("RGB", (200, 100), (10, 80, 140)).save(img)

    yaml_path = tmp_path / "spec.yaml"
    yaml_path.write_text(
        "\n".join(
            [
                "work_type: lab",
                "title_page:",
                '  discipline: "Информатика"',
                '  topic: "Тест без рамки"',
                '  supervisor: "Иванов И.И."',
                "settings:",
                "  two_pass_pdf: false",
                "sections:",
                '  - title: "Раздел"',
                "    blocks:",
                '      - "См. рисунок 1."',
                "      - type: figure",
                f'        path: "{img.name}"',
                "        border: true",
                '        caption: "Тестовый рисунок"',
            ]
        ),
        encoding="utf-8",
    )
    spec, base_dir = load_spec(yaml_path)
    out_docx = tmp_path / "no_border.docx"
    build_document(spec, base_dir, out_docx, export_pdf=False)
    _assert_figures_have_no_pbdr(out_docx)


def test_build_coursework_example_and_lint(tmp_path: Path):
    spec, base_dir = load_spec(EXAMPLES / "coursework_sample.yaml")
    out_docx = tmp_path / "cw_out.docx"
    res = build_document(spec, base_dir, out_docx, export_pdf=True)
    assert out_docx.exists()

    lint = check_docx(out_docx, check_pdf=True)
    assert lint.ok, f"Ошибки линтера: {lint.errors}"
    assert res["stats"]["sources"] == 1
    assert res["stats"]["appendices"] == 1
