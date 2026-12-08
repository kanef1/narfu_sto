"""Автоматический валидатор соответствия .docx требованиям СТО САФУ 2026."""

from __future__ import annotations

import re
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

from .platform_tools import convert_docx_to_pdf, extract_pdf_pages


@dataclass
class LintResult:
    """Результат проверки .docx по СТО 2026."""

    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    info: list[str] = field(default_factory=list)

    @property
    def ok(self) -> bool:
        return len(self.errors) == 0


def check_docx(docx_path: str | Path, *, check_pdf: bool = True) -> LintResult:
    """Выполняет комплексную проверку готового DOCX (и PDF-рендера LibreOffice)."""
    p = Path(docx_path).resolve()
    res = LintResult()
    if not p.exists():
        res.errors.append(f"Файл не найден: {p}")
        return res

    with zipfile.ZipFile(p, "r") as z:
        names = z.namelist()
        if any("comment" in n.lower() for n in names):
            res.errors.append("В архиве DOCX присутствуют XML-файлы комментариев.")

        doc_xml = z.read("word/document.xml").decode("utf-8")
        if "commentRange" in doc_xml:
            res.errors.append("В document.xml обнаружены теги commentRange.")

        if "docProps/core.xml" in names:
            core_root = ET.fromstring(z.read("docProps/core.xml"))
            ns_dc = {"dc": "http://purl.org/dc/elements/1.1/"}
            title_el = core_root.find(".//dc:title", ns_dc)
            creator_el = core_root.find(".//dc:creator", ns_dc)
            if title_el is None or not (title_el.text or "").strip():
                res.warnings.append("Не заполнено свойство Title в метаданных документа (СТО п. 3.12.2).")
            if creator_el is None or not (creator_el.text or "").strip():
                res.warnings.append("Не заполнено свойство Author в метаданных документа (СТО п. 3.12.2).")

        root = ET.fromstring(doc_xml)
        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        paras = root.findall(".//w:p", ns)
        bms = root.findall(".//w:bookmarkStart", ns)
        media = [n for n in names if n.startswith("word/media/")]
        res.info.append(f"Абзацев: {len(paras)}, закладок: {len(bms)}, медиафайлов: {len(media)}")

        # Проверка библиографии и подписей
        in_bib = False
        bib_items: list[str] = []
        fig_captions: set[str] = set()
        tbl_captions: set[str] = set()
        lst_captions: set[str] = set()
        all_texts: list[str] = []

        for par in paras:
            txt = "".join(t.text or "" for t in par.findall(".//w:t", ns)).strip()
            if not txt:
                continue
            all_texts.append(txt)

            if txt == "Список использованных источников":
                in_bib = True
                continue
            if in_bib:
                if txt.startswith("Приложение "):
                    in_bib = False
                else:
                    bib_items.append(txt)
                    if re.match(r"^\d+\.", txt):
                        res.errors.append(f"Точка после номера в списке источников (нарушение СТО п. 4.13.3): {txt[:50]!r}")
                    # Проверяем отсутствие bold/italic на библиографии (СТО п. 4.13.15)
                    def _flag_on(el: ET.Element | None) -> bool:
                        if el is None:
                            return False
                        val = el.attrib.get(f"{{{ns['w']}}}val", "1").lower()
                        return val not in ("0", "false", "off")

                    for r in par.findall(".//w:r", ns):
                        rPr = r.find("w:rPr", ns)
                        if rPr is not None and (_flag_on(rPr.find("w:b", ns)) or _flag_on(rPr.find("w:i", ns))):
                            res.errors.append(f"Запрещённое полужирное/курсивное выделение в источниках (СТО п. 4.13.15): {txt[:40]!r}")
                            break

            m_fig = re.match(r"^Рисунок\s+([А-ЯA-Z]?\.\d+|\d+(?:\.\d+)?)", txt)
            if m_fig:
                fig_captions.add(m_fig.group(1))
            m_tbl = re.match(r"^Таблица\s+([А-ЯA-Z]?\.\d+|\d+(?:\.\d+)?)", txt)
            if m_tbl:
                tbl_captions.add(m_tbl.group(1))
            m_lst = re.match(r"^Листинг\s+([А-ЯA-Z]?\.\d+|\d+(?:\.\d+)?)", txt)
            if m_lst:
                lst_captions.add(m_lst.group(1))

        # Проверка неиспользуемых картинок / ссылок на рисунки и таблицы
        body_joined = "\n".join(all_texts)
        for fnum in sorted(fig_captions):
            if fnum not in body_joined.replace(f"Рисунок {fnum}", "").replace(f"Рисунок\u00A0{fnum}", ""):
                res.warnings.append(f"На рисунок {fnum} не найдено ссылки в тексте (СТО п. 4.5.4).")
        for tnum in sorted(tbl_captions):
            if tnum not in body_joined.replace(f"Таблица {tnum}", "").replace(f"Таблица\u00A0{tnum}", ""):
                res.warnings.append(f"На таблицу {tnum} не найдено ссылки в тексте (СТО п. 4.9.3).")
        for lnum in sorted(lst_captions):
            if lnum not in body_joined.replace(f"Листинг {lnum}", "").replace(f"Листинг\u00A0{lnum}", ""):
                res.warnings.append(f"На листинг {lnum} не найдено ссылки в тексте (СТО п. 6.1.5).")

        if bib_items:
            res.info.append(f"Источников в списке: {len(bib_items)}")

    if check_pdf:
        with tempfile.TemporaryDirectory(prefix="safu_lint_") as tmp_dir:
            pdf_file = convert_docx_to_pdf(p, Path(tmp_dir))
            pages = extract_pdf_pages(pdf_file)
            res.info.append(f"Страниц при экспорте в PDF: {len(pages)}")

            if pages:
                p1 = " ".join(pages[0].split())
                if "Архангельск" not in p1:
                    res.warnings.append("Строка «Архангельск <год>» не обнаружена на 1-й странице — проверьте, не съехал ли титульный лист на 2-ю страницу.")
            # Проверяем отсутствие "..."-заглушек в оглавлении
            for idx, pg in enumerate(pages):
                if "Оглавление" in pg and "..." in pg and re.search(r"\.\.\.\s*$", pg, re.M):
                    res.errors.append(f"На странице {idx+1} (Оглавление) остались неразрешённые заглушки '...'.")

    return res
