"""Основной двухпроходный сборщик .docx по СТО САФУ 2026."""

from __future__ import annotations

import hashlib
import os
import re
import shutil
import tempfile
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import docx
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt
from PIL import Image

from .ansi_render import render_ansi_to_png
from .platform_tools import convert_docx_to_pdf, extract_pdf_pages
from .front_back import (
    add_structural_heading,
    build_abstract,
    build_assignment_sheet,
    build_bibliography,
    build_independence_declaration,
    build_review_sheet,
)
from .ooxml import (
    add_bookmark,
    add_next_page_section,
    add_paragraph,
    add_table_cell_text,
    add_toc_entry,
    cm_to_twips,
    configure_base_styles,
    set_cell_margins,
    set_outline_level,
    set_row_cant_split,
    set_row_repeat_header,
    set_run_font,
    set_table_grid_borders,
    usable_width_cm,
)
from .schema import resolve_path
from .title_pages import build_title_page

# Без букв Е, З, Й, О, Ч, Ь, Ы, Ъ по СТО п. 4.16.4
APPENDIX_LETTERS = [ch for ch in "АБВГДЖИКЛМНПРСТУФХЦШЩЭЮЯ"]


@dataclass
class RenderState:
    """Счётчики нумерации элементов и метаданные для оглавления и реферата."""

    bm_counter: int = 100
    section_num: int = 0
    appendix_letter: str | None = None
    fig_counter: int = 0
    tbl_counter: int = 0
    lst_counter: int = 0
    eq_counter: int = 0
    total_figures: int = 0
    total_tables: int = 0
    total_listings: int = 0
    total_appendices: int = 0
    toc_entries: list[tuple[str, str, int]] = field(default_factory=list)  # (title, bm_name, level)

    def next_bm_id(self) -> int:
        self.bm_counter += 1
        return self.bm_counter

    def enter_section(self, sec_num: int, numbering_mode: str) -> None:
        self.section_num = sec_num
        self.appendix_letter = None
        if numbering_mode == "per_section":
            self.fig_counter = 0
            self.lst_counter = 0
            self.eq_counter = 0

    def enter_appendix(self, letter: str) -> None:
        self.appendix_letter = letter
        self.fig_counter = 0
        self.tbl_counter = 0
        self.lst_counter = 0
        self.eq_counter = 0

    def next_figure_label(self, numbering_mode: str) -> str:
        self.fig_counter += 1
        self.total_figures += 1
        if self.appendix_letter:
            return f"{self.appendix_letter}.{self.fig_counter}"
        if numbering_mode == "per_section" and self.section_num > 0:
            return f"{self.section_num}.{self.fig_counter}"
        return str(self.total_figures)

    def next_table_label(self, table_mode: str = "continuous") -> str:
        self.tbl_counter += 1
        self.total_tables += 1
        if self.appendix_letter:
            return f"{self.appendix_letter}.{self.tbl_counter}"
        if table_mode == "per_section" and self.section_num > 0:
            return f"{self.section_num}.{self.tbl_counter}"
        return str(self.total_tables)

    def next_listing_label(self, numbering_mode: str) -> str:
        self.lst_counter += 1
        self.total_listings += 1
        if self.appendix_letter:
            return f"{self.appendix_letter}.{self.lst_counter}"
        if numbering_mode == "per_section" and self.section_num > 0:
            return f"{self.section_num}.{self.lst_counter}"
        return str(self.total_listings)

    def next_eq_label(self, numbering_mode: str) -> str:
        self.eq_counter += 1
        if self.appendix_letter:
            return f"{self.appendix_letter}.{self.eq_counter}"
        if numbering_mode == "per_section" and self.section_num > 0:
            return f"{self.section_num}.{self.eq_counter}"
        return str(self.eq_counter)


def _strip_leading_number(title: str) -> tuple[bool, str]:
    m = re.match(r"^(\d+(?:\.\d+)*)\s+(.+)$", title.strip())
    return (True, title.strip()) if m else (False, title.strip())


def _render_figure(
    doc: docx.Document,
    block: dict[str, Any],
    spec: dict[str, Any],
    state: RenderState,
    base_dir: Path,
    cache_dir: Path,
) -> None:
    settings = spec["settings"]
    font_name = settings["font_name"]
    font_size = settings["font_size_pt"]
    numbering_mode = settings.get("numbering_mode", "per_section")

    img_path: Path | None = None
    if block.get("path"):
        img_path = resolve_path(block["path"], base_dir)
    elif block.get("ansi_path") or block.get("ansi_text"):
        if block.get("ansi_path"):
            ap = resolve_path(block["ansi_path"], base_dir)
            raw_ansi = ap.read_text(encoding="utf-8")
            stem = ap.stem
        else:
            raw_ansi = str(block["ansi_text"])
            stem = "ansi_" + hashlib.sha1(raw_ansi.encode("utf-8")).hexdigest()[:10]
        cached = cache_dir / f"{stem}.png"
        if not cached.exists():
            render_ansi_to_png(raw_ansi, cached)
        img_path = cached

    if img_path is None or not img_path.exists():
        raise FileNotFoundError(f"Изображение для рисунка не найдено: {block}")

    with Image.open(img_path) as im:
        w_px, h_px = im.size
    max_w = float(block.get("max_width_cm", min(15.8, usable_width_cm(settings))))
    max_h = float(block.get("max_height_cm", 18.5))
    ratio = h_px / w_px
    w_cm = max_w
    h_cm = w_cm * ratio
    if h_cm > max_h:
        h_cm = max_h
        w_cm = h_cm / ratio

    p_img = add_paragraph(
        doc,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0.0,
        before_pt=12,
        after_pt=6,
        line_spacing=1.0,
        font_name=font_name,
        keep_with_next=True,
    )
    if block.get("border"):
        pPr = p_img._p.get_or_add_pPr()
        pPr.append(
            parse_xml(
                f'<w:pBdr {nsdecls("w")}>'
                '<w:top w:val="single" w:sz="4" w:space="4" w:color="000000"/>'
                '<w:left w:val="single" w:sz="4" w:space="4" w:color="000000"/>'
                '<w:bottom w:val="single" w:sz="4" w:space="4" w:color="000000"/>'
                '<w:right w:val="single" w:sz="4" w:space="4" w:color="000000"/>'
                "</w:pBdr>"
            )
        )
    p_img.add_run().add_picture(str(img_path), width=Cm(w_cm))

    cap_size = max(10, font_size - 2)
    legend = block.get("legend")
    if legend:
        legend_txt = "\n".join(legend) if isinstance(legend, list) else str(legend)
        add_paragraph(
            doc,
            legend_txt,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            first_line_cm=0.0,
            before_pt=0,
            after_pt=4,
            line_spacing=1.0,
            size_pt=cap_size,
            font_name=font_name,
            keep_with_next=True,
        )

    num_label = block.get("number") or state.next_figure_label(numbering_mode)
    cap_title = str(block.get("caption", "")).strip().rstrip(".")
    cap_full = f"Рисунок\u00A0{num_label}. {cap_title}" if cap_title else f"Рисунок\u00A0{num_label}"
    add_paragraph(
        doc,
        cap_full,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0.0,
        before_pt=0,
        after_pt=12,
        line_spacing=1.0,
        size_pt=cap_size,
        font_name=font_name,
    )


def _render_table(
    doc: docx.Document,
    block: dict[str, Any],
    spec: dict[str, Any],
    state: RenderState,
) -> None:
    settings = spec["settings"]
    font_name = settings["font_name"]
    font_size = settings["font_size_pt"]
    tbl_mode = settings.get("table_numbering_mode", "continuous")
    num_label = block.get("number") or state.next_table_label(tbl_mode)
    caption = str(block.get("caption", "")).strip().rstrip(".")
    source_ref = f" [{block['source']}]" if block.get("source") else ""
    cap_text = f"Таблица\u00A0{num_label}. {caption}{source_ref}" if caption else f"Таблица\u00A0{num_label}{source_ref}"

    add_paragraph(
        doc,
        cap_text,
        align=WD_ALIGN_PARAGRAPH.LEFT,
        first_line_cm=0.0,
        before_pt=6,
        after_pt=4 if block.get("units") else 6,
        line_spacing=1.0,
        size_pt=font_size,
        font_name=font_name,
        keep_with_next=True,
    )

    if block.get("units"):
        add_paragraph(
            doc,
            str(block["units"]),
            align=WD_ALIGN_PARAGRAPH.RIGHT,
            first_line_cm=0.0,
            before_pt=0,
            after_pt=4,
            line_spacing=1.0,
            size_pt=max(10, font_size - 1),
            font_name=font_name,
            keep_with_next=True,
        )

    headers: list[str] = [str(h) for h in block.get("headers", [])]
    rows: list[list[str]] = [[str(c) for c in r] for r in block.get("rows", [])]
    ncols = len(headers) if headers else (len(rows[0]) if rows else 1)
    total_rows = (1 if headers else 0) + len(rows)

    tbl = doc.add_table(rows=total_rows, cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_grid_borders(tbl, sz=4, color="000000")

    max_w = usable_width_cm(settings)
    if block.get("col_widths_cm") and len(block["col_widths_cm"]) == ncols:
        widths = [float(w) for w in block["col_widths_cm"]]
    else:
        widths = [round(max_w / ncols, 2)] * ncols

    cell_size = max(10, font_size - 2)
    r_idx = 0
    if headers:
        hdr_row = tbl.rows[0]
        set_row_repeat_header(hdr_row)
        set_row_cant_split(hdr_row)
        for ci, htxt in enumerate(headers):
            set_cell_margins(hdr_row.cells[ci], top_dxa=40, bottom_dxa=40, left_dxa=75, right_dxa=75)
            add_table_cell_text(
                hdr_row.cells[ci],
                htxt,
                width_cm=widths[ci],
                align=WD_ALIGN_PARAGRAPH.CENTER,
                bold=True,
                size_pt=cell_size,
                font_name=font_name,
            )
        r_idx = 1

    col_aligns = block.get("col_aligns", [])
    for row_data in rows:
        row_obj = tbl.rows[r_idx]
        set_row_cant_split(row_obj)
        for ci in range(ncols):
            val = row_data[ci] if ci < len(row_data) else ""
            set_cell_margins(row_obj.cells[ci], top_dxa=35, bottom_dxa=35, left_dxa=75, right_dxa=75)
            if val.strip() in ("-", "—"):
                al = WD_ALIGN_PARAGRAPH.CENTER
            elif ci < len(col_aligns):
                m = {"left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER, "right": WD_ALIGN_PARAGRAPH.RIGHT}
                al = m.get(col_aligns[ci], WD_ALIGN_PARAGRAPH.LEFT)
            else:
                al = WD_ALIGN_PARAGRAPH.LEFT if ci == 0 else WD_ALIGN_PARAGRAPH.CENTER
            add_table_cell_text(
                row_obj.cells[ci],
                val,
                width_cm=widths[ci],
                align=al,
                bold=False,
                size_pt=cell_size,
                font_name=font_name,
            )
        r_idx += 1

    if block.get("note"):
        add_paragraph(
            doc,
            f"Примечание – {block['note']}",
            align=WD_ALIGN_PARAGRAPH.LEFT,
            first_line_cm=0.0,
            before_pt=4,
            after_pt=12,
            line_spacing=1.0,
            size_pt=cell_size,
            font_name=font_name,
        )
    else:
        # Интервал 12 пт после таблицы по СТО п. 4.9.10
        add_paragraph(doc, "", first_line_cm=0.0, before_pt=0, after_pt=6, line_spacing=1.0, size_pt=6, font_name=font_name)


def _render_listing(
    doc: docx.Document,
    block: dict[str, Any],
    spec: dict[str, Any],
    state: RenderState,
    base_dir: Path,
) -> None:
    """Оформляет программный код по СТО 2026 раздел 6 (моноширинный 10-11 пт, 4 пробела вместо табуляции)."""
    settings = spec["settings"]
    font_name = settings["font_name"]
    font_size = settings["font_size_pt"]
    numbering_mode = settings.get("numbering_mode", "per_section")

    num_label = block.get("number") or state.next_listing_label(numbering_mode)
    caption = str(block.get("caption", "")).strip().rstrip(".")
    lang = f" (язык {block['language']})" if block.get("language") else ""
    cap_txt = f"Листинг\u00A0{num_label}. {caption}{lang}" if caption else f"Листинг\u00A0{num_label}{lang}"

    add_paragraph(
        doc,
        cap_txt,
        align=WD_ALIGN_PARAGRAPH.LEFT,
        first_line_cm=0.0,
        before_pt=12,
        after_pt=4,
        line_spacing=1.0,
        size_pt=font_size,
        font_name=font_name,
        keep_with_next=True,
    )

    if block.get("code_path"):
        code_raw = resolve_path(block["code_path"], base_dir).read_text(encoding="utf-8")
    else:
        code_raw = str(block.get("code", ""))
    # СТО п. 6.1.2: заменяем символы табуляции пробелами
    code_clean = code_raw.replace("\r\n", "\n").replace("\t", "    ").rstrip("\n")
    lines = code_clean.split("\n")
    if block.get("line_numbers"):
        w = len(str(len(lines)))
        lines = [f"{i:>{w}} | {line}" for i, line in enumerate(lines, start=1)]
    code_text = "\n".join(lines)

    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_grid_borders(tbl, sz=4, color="808080")
    cell = tbl.rows[0].cells[0]
    set_cell_margins(cell, top_dxa=70, bottom_dxa=70, left_dxa=110, right_dxa=110)
    code_font = block.get("code_font", "Courier New")
    code_size = float(block.get("font_size_pt", 10))
    add_table_cell_text(
        cell,
        code_text,
        width_cm=usable_width_cm(settings),
        align=WD_ALIGN_PARAGRAPH.LEFT,
        size_pt=code_size,
        font_name=code_font,
        line_spacing=1.05,
        before_pt=0,
        after_pt=0,
    )
    if block.get("ai_note"):
        add_paragraph(
            doc,
            f"Примечание – {block['ai_note']}",
            align=WD_ALIGN_PARAGRAPH.LEFT,
            first_line_cm=0.0,
            before_pt=4,
            after_pt=12,
            line_spacing=1.0,
            size_pt=max(10, font_size - 2),
            font_name=font_name,
        )
    else:
        add_paragraph(doc, "", first_line_cm=0.0, before_pt=0, after_pt=6, line_spacing=1.0, size_pt=6, font_name=font_name)


def _render_formula(
    doc: docx.Document,
    block: dict[str, Any],
    spec: dict[str, Any],
    state: RenderState,
) -> None:
    """Оформляет формулу по СТО п. 4.6.1: слева с отступом 1.25 см, номер (N) справа."""
    settings = spec["settings"]
    font_name = settings["font_name"]
    font_size = settings["font_size_pt"]
    numbering_mode = settings.get("numbering_mode", "per_section")

    num_label = block.get("number") or state.next_eq_label(numbering_mode)
    has_where = bool(block.get("where"))
    p = add_paragraph(
        doc,
        align=WD_ALIGN_PARAGRAPH.LEFT,
        first_line_cm=1.25,
        before_pt=6,
        after_pt=4 if has_where else 12,
        line_spacing=1.15,
        font_name=font_name,
        keep_with_next=has_where,
    )
    pPr = p._p.get_or_add_pPr()
    tabs = OxmlElement("w:tabs")
    tab = OxmlElement("w:tab")
    tab.set(qn("w:val"), "right")
    tab.set(qn("w:pos"), str(cm_to_twips(usable_width_cm(settings))))
    tabs.append(tab)
    pPr.append(tabs)

    r_f = p.add_run(str(block.get("formula", "")).strip())
    set_run_font(r_f, font_name=font_name, size_pt=font_size, italic=False)
    r_tab = p.add_run("\t")
    set_run_font(r_tab, font_name=font_name, size_pt=font_size)
    r_n = p.add_run(f"({num_label})")
    set_run_font(r_n, font_name=font_name, size_pt=font_size)

    if has_where:
        where_items = block["where"]
        ex_size = max(10, font_size - 1)
        for i, item in enumerate(where_items):
            is_last = i == len(where_items) - 1
            sym = item["symbol"]
            desc = item["text"].rstrip(";.")
            punct = "." if is_last else ";"
            prefix = "где " if i == 0 else ""
            add_paragraph(
                doc,
                f"{prefix}{sym}\u00A0– {desc}{punct}",
                align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                first_line_cm=1.25,
                before_pt=0,
                after_pt=12 if is_last else 0,
                line_spacing=1.0,
                size_pt=ex_size,
                font_name=font_name,
            )


def _render_block(
    doc: docx.Document,
    block: str | dict[str, Any],
    spec: dict[str, Any],
    state: RenderState,
    base_dir: Path,
    cache_dir: Path,
) -> None:
    settings = spec["settings"]
    font_name = settings["font_name"]
    font_size = settings["font_size_pt"]
    ls = settings["line_spacing"]

    if isinstance(block, str):
        add_paragraph(
            doc,
            block,
            align=WD_ALIGN_PARAGRAPH.JUSTIFY,
            first_line_cm=settings["first_line_indent_cm"],
            line_spacing=ls,
            size_pt=font_size,
            font_name=font_name,
        )
        return

    btype = block.get("type", "paragraph")
    if btype == "paragraph":
        add_paragraph(
            doc,
            str(block.get("text", "")),
            align=WD_ALIGN_PARAGRAPH.JUSTIFY,
            first_line_cm=settings["first_line_indent_cm"],
            before_pt=float(block.get("before_pt", 0)),
            after_pt=float(block.get("after_pt", 0)),
            line_spacing=ls,
            bold=bool(block.get("bold", False)),
            italic=bool(block.get("italic", False)),
            size_pt=font_size,
            font_name=font_name,
        )
    elif btype == "list":
        lstyle = block.get("style", "dash")
        items = block.get("items", [])
        letters = "абвгджиклмнпрстуфхцшщэюя"  # без е, ё, з, о, ч, ь, й, ы, ъ по СТО 4.4.4
        for idx, item in enumerate(items):
            if isinstance(item, dict):
                txt = str(item.get("text", ""))
                subitems = item.get("subitems", [])
            else:
                txt = str(item)
                subitems = []
            if lstyle == "letter":
                marker = f"{letters[idx % len(letters)]}) "
            elif lstyle == "number":
                marker = f"{idx + 1}) "
            else:
                marker = "- "
            add_paragraph(
                doc,
                f"{marker}{txt}",
                align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                first_line_cm=settings["first_line_indent_cm"],
                line_spacing=ls,
                size_pt=font_size,
                font_name=font_name,
            )
            for s_idx, sub in enumerate(subitems, start=1):
                add_paragraph(
                    doc,
                    f"{s_idx}) {sub}",
                    align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                    first_line_cm=settings["first_line_indent_cm"] * 2,
                    line_spacing=ls,
                    size_pt=font_size,
                    font_name=font_name,
                )
    elif btype == "figure":
        _render_figure(doc, block, spec, state, base_dir, cache_dir)
    elif btype == "table":
        _render_table(doc, block, spec, state)
    elif btype == "listing":
        _render_listing(doc, block, spec, state, base_dir)
    elif btype == "formula":
        _render_formula(doc, block, spec, state)
    elif btype == "note":
        notes = block.get("notes") or ([block["text"]] if block.get("text") else [])
        if len(notes) == 1:
            add_paragraph(
                doc,
                f"Примечание\u00A0– {notes[0]}",
                align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                first_line_cm=1.25,
                before_pt=6,
                after_pt=6,
                line_spacing=ls,
                size_pt=font_size,
                font_name=font_name,
            )
        elif notes:
            add_paragraph(
                doc,
                "Примечания",
                align=WD_ALIGN_PARAGRAPH.LEFT,
                first_line_cm=1.25,
                before_pt=6,
                after_pt=0,
                line_spacing=ls,
                size_pt=font_size,
                font_name=font_name,
            )
            for n_i, n_txt in enumerate(notes, start=1):
                add_paragraph(
                    doc,
                    f"{n_i} {n_txt}",
                    align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                    first_line_cm=1.25,
                    before_pt=0,
                    after_pt=6 if n_i == len(notes) else 0,
                    line_spacing=ls,
                    size_pt=font_size,
                    font_name=font_name,
                )
    elif btype == "example":
        examples = block.get("examples") or ([block["text"]] if block.get("text") else [])
        if len(examples) == 1:
            p = add_paragraph(
                doc,
                align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                first_line_cm=1.25,
                before_pt=12,
                after_pt=12,
                line_spacing=ls,
                font_name=font_name,
            )
            set_run_font(p.add_run("Пример"), font_name=font_name, size_pt=font_size, bold=True, italic=True)
            set_run_font(p.add_run(f"\u00A0– {examples[0]}"), font_name=font_name, size_pt=font_size)
        elif examples:
            p = add_paragraph(
                doc,
                align=WD_ALIGN_PARAGRAPH.LEFT,
                first_line_cm=1.25,
                before_pt=12,
                after_pt=0,
                line_spacing=ls,
                font_name=font_name,
            )
            set_run_font(p.add_run("Примеры"), font_name=font_name, size_pt=font_size, bold=True, italic=True)
            for ex_i, ex_t in enumerate(examples, start=1):
                add_paragraph(
                    doc,
                    f"{ex_i} {ex_t}",
                    align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                    first_line_cm=1.25,
                    before_pt=0,
                    after_pt=12 if ex_i == len(examples) else 0,
                    line_spacing=ls,
                    size_pt=font_size,
                    font_name=font_name,
                )


def _render_subsections(
    doc: docx.Document,
    subsections: list[dict[str, Any]],
    parent_prefix: str,
    level: int,
    spec: dict[str, Any],
    state: RenderState,
    base_dir: Path,
    cache_dir: Path,
) -> None:
    settings = spec["settings"]
    auto_num = settings.get("auto_number_sections", True)
    font_name = settings["font_name"]
    font_size = settings["font_size_pt"]
    ls = settings["line_spacing"]

    for idx, sub in enumerate(subsections, start=1):
        has_num, raw_t = _strip_leading_number(sub["title"])
        full_title = raw_t if (has_num or not auto_num) else f"{parent_prefix}.{idx} {raw_t}"
        bm_id = state.next_bm_id()
        bm_name = f"_toc_bm_{bm_id}"
        state.toc_entries.append((full_title, bm_name, min(level, 2)))

        p = add_paragraph(
            doc,
            full_title,
            align=WD_ALIGN_PARAGRAPH.LEFT,
            first_line_cm=settings["first_line_indent_cm"],
            before_pt=12,
            after_pt=12,
            line_spacing=ls,
            bold=True,
            size_pt=font_size,
            font_name=font_name,
            page_break_before=False,
            keep_with_next=True,
        )
        set_outline_level(p, min(level, 2))
        add_bookmark(p, bm_id, bm_name)

        for blk in sub.get("blocks", []):
            _render_block(doc, blk, spec, state, base_dir, cache_dir)

        if sub.get("subsections"):
            next_prefix = full_title.split()[0] if (has_num or not auto_num) else f"{parent_prefix}.{idx}"
            _render_subsections(doc, sub["subsections"], next_prefix, level + 1, spec, state, base_dir, cache_dir)


def _patch_zip_metadata(docx_path: Path, spec: dict[str, Any], total_pages: int | None) -> None:
    """Обновляет поля lastModifiedBy и Pages в zip-архиве DOCX по СТО п. 3.12.2."""
    student = spec["title_page"].get("student", "")
    tmp = docx_path.with_suffix(".docx.tmp")
    with zipfile.ZipFile(docx_path, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "docProps/core.xml" and student:
                txt = data.decode("utf-8")
                if "<cp:lastModifiedBy>" in txt:
                    txt = re.sub(r"<cp:lastModifiedBy>.*?</cp:lastModifiedBy>", f"<cp:lastModifiedBy>{student}</cp:lastModifiedBy>", txt)
                else:
                    txt = txt.replace("</cp:coreProperties>", f"<cp:lastModifiedBy>{student}</cp:lastModifiedBy></cp:coreProperties>")
                data = txt.encode("utf-8")
            elif item.filename == "docProps/app.xml" and total_pages is not None:
                txt = data.decode("utf-8")
                txt = re.sub(r"<Pages>.*?</Pages>", f"<Pages>{total_pages}</Pages>", txt)
                data = txt.encode("utf-8")
            zout.writestr(item, data)
    shutil.move(tmp, docx_path)


def _detect_pages_from_pdf(
    pdf_path: Path,
    items: list[tuple[str, str, int]],
    min_search_page_idx: int,
) -> tuple[dict[str, str], int]:
    """Определяет реальные 1-based номера страниц заголовков в сгенерированном PDF."""
    pages = extract_pdf_pages(pdf_path)
    total_pages = max(1, len(pages))
    found: dict[str, str] = {}
    cursor = min_search_page_idx
    for title, bm_name, _ in items:
        norm_title = " ".join(title.split())
        matched = False
        # Ищем вперёд от cursor (ускорение + защита от совпадений в другом месте),
        # при необходимости с откатом до min_search_page_idx
        for start_idx in (cursor, min_search_page_idx):
            for p_idx in range(start_idx, len(pages)):
                norm_page = " ".join(pages[p_idx].split())
                if norm_title in norm_page:
                    found[bm_name] = str(p_idx + 1)
                    cursor = p_idx
                    matched = True
                    break
            if matched:
                break
    return found, total_pages


def _build_single_pass(
    spec: dict[str, Any],
    base_dir: Path,
    out_docx: Path,
    cache_dir: Path,
    page_map: dict[str, str] | None = None,
    stats: dict[str, int] | None = None,
) -> tuple[list[tuple[str, str, int]], dict[str, int]]:
    page_map = page_map or {}
    settings = spec["settings"]
    tp = spec["title_page"]
    font_name = settings["font_name"]
    font_size = settings["font_size_pt"]
    ls = settings["line_spacing"]
    numbering_mode = settings.get("numbering_mode", "per_section")

    doc = docx.Document()
    configure_base_styles(doc, settings)

    # Метаданные документа (СТО 2026 п. 3.12.2)
    doc.core_properties.title = tp.get("topic") or spec["_work_defaults"]["title_heading"]
    doc.core_properties.author = tp.get("student", "")
    doc.core_properties.subject = " | ".join(x for x in (tp.get("discipline", ""), tp.get("direction", "")) if x)
    if spec.get("abstract", {}).get("keywords"):
        doc.core_properties.keywords = ", ".join(spec["abstract"]["keywords"])

    # --- Ненумерованные начальные разделы (СТО 2026 п. 4.3.2) ---
    # 1. Титульный лист
    build_title_page(doc, spec)

    # 2. Лист задания
    assign = spec.get("assignment_sheet")
    if assign and assign.get("enabled", True):
        add_next_page_section(doc, settings, numbered=False)
        build_assignment_sheet(doc, spec, base_dir)

    # 3. Лист для замечаний
    if spec.get("review_sheet"):
        add_next_page_section(doc, settings, numbered=False)
        build_review_sheet(doc, settings)

    # 4. Реферат / Аннотация (не нумеруется по СТО п. 4.3.2)
    if spec.get("abstract"):
        add_next_page_section(doc, settings, numbered=False)
        build_abstract(doc, spec, stats=stats)

    # --- Нумерованная часть (первая видимая цифра страницы — на Оглавлении или первом основном разделе) ---
    add_next_page_section(doc, settings, numbered=True)

    state = RenderState()
    include_toc = bool(spec.get("toc", True))
    first_numbered_element = True

    if include_toc:
        add_paragraph(
            doc,
            "Оглавление",
            align=WD_ALIGN_PARAGRAPH.CENTER,
            first_line_cm=0.0,
            before_pt=0,
            after_pt=12,
            line_spacing=ls,
            bold=True,
            size_pt=font_size,
            font_name=font_name,
            page_break_before=False,
            keep_with_next=True,
        )
        # Если page_map уже собран (Pass 2), вставим оглавление позже в этот якорь?
        # Удобнее собирать все остальные блоки в body и потом вставить TOC-абзацы перед следующим элементом,
        # ЛИБО передавать toc_items из Pass 1! Для Pass 2 передаём `toc_items` или строим предварительно?
        # Хитрый и 100% чистый способ: запомним элемент-маркер после заголовка "Оглавление"!
        toc_anchor = doc.add_paragraph()
        first_numbered_element = False
    else:
        toc_anchor = None

    def next_page_break() -> bool:
        nonlocal first_numbered_element
        if first_numbered_element:
            first_numbered_element = False
            return False
        return True

    # Нормативные ссылки
    if spec.get("normative_refs"):
        nr = spec["normative_refs"]
        bm_id = state.next_bm_id()
        bm_name = "_toc_norm"
        title = nr.get("title", "Нормативные ссылки")
        state.toc_entries.append((title, bm_name, 0))
        add_structural_heading(doc, title, bm_id, bm_name, settings, page_break=next_page_break())
        intro = nr.get("intro", "В настоящем текстовом документе использованы ссылки на следующие нормативные документы:")
        add_paragraph(doc, intro, first_line_cm=1.25, line_spacing=ls, size_pt=font_size, font_name=font_name)
        for item in nr.get("items", []):
            add_paragraph(doc, item, first_line_cm=1.25, line_spacing=ls, size_pt=font_size, font_name=font_name)

    # Определения, обозначения и сокращения
    if spec.get("abbreviations"):
        ab = spec["abbreviations"]
        bm_id = state.next_bm_id()
        bm_name = "_toc_abbr"
        title = ab.get("title", "Определения, обозначения и сокращения")
        state.toc_entries.append((title, bm_name, 0))
        add_structural_heading(doc, title, bm_id, bm_name, settings, page_break=next_page_break())
        intro = ab.get("intro", "В настоящем текстовом документе применяются следующие определения, обозначения и сокращения:")
        add_paragraph(doc, intro, first_line_cm=1.25, line_spacing=ls, size_pt=font_size, font_name=font_name)
        for item in ab.get("items", []):
            if isinstance(item, dict):
                line = f"{item['term']} – {item['definition']}"
            else:
                line = str(item)
            add_paragraph(doc, line, first_line_cm=1.25, line_spacing=ls, size_pt=font_size, font_name=font_name)

    # Введение
    if spec.get("introduction"):
        intro_cfg = spec["introduction"]
        if isinstance(intro_cfg, list):
            intro_title = "Введение"
            intro_blocks = intro_cfg
        else:
            intro_title = intro_cfg.get("title", "Введение")
            intro_blocks = intro_cfg.get("blocks", [])
        bm_id = state.next_bm_id()
        bm_name = "_toc_intro"
        state.toc_entries.append((intro_title, bm_name, 0))
        add_structural_heading(doc, intro_title, bm_id, bm_name, settings, page_break=next_page_break())
        for blk in intro_blocks:
            _render_block(doc, blk, spec, state, base_dir, cache_dir)

    # Основные разделы
    auto_num = settings.get("auto_number_sections", True)
    for sec_idx, sec in enumerate(spec.get("sections", []), start=1):
        has_num, raw_t = _strip_leading_number(sec["title"])
        sec_title = raw_t if (has_num or not auto_num) else f"{sec_idx} {raw_t}"
        state.enter_section(sec_idx, numbering_mode)

        bm_id = state.next_bm_id()
        bm_name = f"_toc_s{sec_idx}"
        state.toc_entries.append((sec_title, bm_name, 0))

        p_h1 = add_paragraph(
            doc,
            sec_title,
            align=WD_ALIGN_PARAGRAPH.LEFT,
            first_line_cm=settings["first_line_indent_cm"],
            before_pt=0,
            after_pt=12,
            line_spacing=ls,
            bold=True,
            size_pt=font_size,
            font_name=font_name,
            page_break_before=next_page_break(),
            keep_with_next=True,
        )
        set_outline_level(p_h1, 0)
        add_bookmark(p_h1, bm_id, bm_name)

        for blk in sec.get("blocks", []):
            _render_block(doc, blk, spec, state, base_dir, cache_dir)

        if sec.get("subsections"):
            parent_p = sec_title.split()[0] if (has_num or not auto_num) else str(sec_idx)
            _render_subsections(doc, sec["subsections"], parent_p, 1, spec, state, base_dir, cache_dir)

    # Раздел об использовании ИИ (СТО 2026 п. 3.9, при наличии)
    if spec.get("ai_disclosure"):
        ai = spec["ai_disclosure"]
        bm_id = state.next_bm_id()
        bm_name = "_toc_ai"
        ai_title = ai.get("title", "Информация об использовании технологий искусственного интеллекта (ИИ)")
        state.toc_entries.append((ai_title, bm_name, 0))
        add_structural_heading(doc, ai_title, bm_id, bm_name, settings, page_break=next_page_break())
        for blk in ai.get("blocks", []):
            _render_block(doc, blk, spec, state, base_dir, cache_dir)

    # Заключение
    if spec.get("conclusion"):
        conc_cfg = spec["conclusion"]
        if isinstance(conc_cfg, list):
            conc_title = "Заключение"
            conc_blocks = conc_cfg
        else:
            conc_title = conc_cfg.get("title", "Заключение")
            conc_blocks = conc_cfg.get("blocks", [])
        bm_id = state.next_bm_id()
        bm_name = "_toc_conc"
        state.toc_entries.append((conc_title, bm_name, 0))
        add_structural_heading(doc, conc_title, bm_id, bm_name, settings, page_break=next_page_break())
        for blk in conc_blocks:
            _render_block(doc, blk, spec, state, base_dir, cache_dir)

    # Список использованных источников
    bib_count = 0
    if spec.get("bibliography"):
        bib_title = spec["bibliography"].get("title", "Список использованных источников")
        bm_id = state.next_bm_id()
        state.toc_entries.append((bib_title, "_toc_refs", 0))
        bib_count = build_bibliography(doc, spec, bm_id, page_break=next_page_break())

    # Приложения (СТО п. 4.16)
    for app_idx, app in enumerate(spec.get("appendices", [])):
        letter = app.get("letter") or APPENDIX_LETTERS[app_idx % len(APPENDIX_LETTERS)]
        status = app.get("status", "обязательное")
        app_title = app.get("title", "").strip()
        state.enter_appendix(letter)
        state.total_appendices += 1

        bm_id = state.next_bm_id()
        bm_name = f"_toc_app_{letter}"
        toc_app_title = f"Приложение {letter} ({status}) {app_title}".strip()
        state.toc_entries.append((toc_app_title, bm_name, 0))

        p_app = add_paragraph(
            doc,
            f"Приложение {letter}",
            align=WD_ALIGN_PARAGRAPH.CENTER,
            first_line_cm=0,
            before_pt=0,
            after_pt=0,
            line_spacing=1.0,
            bold=True,
            size_pt=font_size,
            font_name=font_name,
            page_break_before=next_page_break(),
            keep_with_next=True,
        )
        set_outline_level(p_app, 0)
        add_bookmark(p_app, bm_id, bm_name)

        add_paragraph(
            doc,
            f"({status})",
            align=WD_ALIGN_PARAGRAPH.CENTER,
            first_line_cm=0,
            before_pt=0,
            after_pt=6,
            line_spacing=1.0,
            size_pt=font_size,
            font_name=font_name,
            keep_with_next=True,
        )
        if app_title:
            add_paragraph(
                doc,
                app_title,
                align=WD_ALIGN_PARAGRAPH.CENTER,
                first_line_cm=0,
                before_pt=0,
                after_pt=12,
                line_spacing=1.0,
                bold=True,
                size_pt=font_size,
                font_name=font_name,
                keep_with_next=True,
            )

        for blk in app.get("blocks", []):
            _render_block(doc, blk, spec, state, base_dir, cache_dir)

    # Сведения о самостоятельности выполнения работы (Приложение А в конце)
    build_independence_declaration(doc, spec)

    # Вставляем строки Оглавления строго перед маркером toc_anchor и удаляем сам пустой маркер
    if include_toc and toc_anchor is not None:
        anchor_el = toc_anchor._p
        for title, bm_name, lvl in state.toc_entries:
            p_toc = add_toc_entry(doc, title, bm_name, page_map.get(bm_name, "..."), lvl, settings)
            anchor_el.addprevious(p_toc._p)
        anchor_el.getparent().remove(anchor_el)

    out_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_docx))

    cur_stats = {
        "pages": 0,
        "figures": state.total_figures,
        "tables": state.total_tables,
        "listings": state.total_listings,
        "sources": bib_count,
        "appendices": state.total_appendices,
    }
    return state.toc_entries, cur_stats


def build_document(
    spec: dict[str, Any],
    base_dir: Path,
    out_docx: str | Path,
    *,
    export_pdf: bool = False,
) -> dict[str, Any]:
    """Собирает итоговый DOCX (с двухпроходной синхронизацией страниц Оглавления через LibreOffice)."""
    out_path = Path(out_docx).resolve()
    settings = spec["settings"]

    with tempfile.TemporaryDirectory(prefix="safu_build_") as tmp_dir:
        tmp_path = Path(tmp_dir)
        cache_dir = tmp_path / "rendered_media"
        pdf_dir = tmp_path / "pdf"
        cache_dir.mkdir(parents=True, exist_ok=True)
        pdf_dir.mkdir(parents=True, exist_ok=True)

        # Pass 1
        toc_entries, stats = _build_single_pass(spec, base_dir, out_path, cache_dir)

        total_pages: int | None = None
        page_map: dict[str, str] = {}

        if settings.get("two_pass_pdf", True) or export_pdf:
            pdf_file = convert_docx_to_pdf(out_path, pdf_dir)

            # Вычисляем стартовый индекс поиска после страницы с Оглавлением
            pdf_pages = extract_pdf_pages(pdf_file)
            toc_page_idx = 0
            if spec.get("toc", True):
                for idx, txt in enumerate(pdf_pages):
                    if "Оглавление" in txt:
                        toc_page_idx = idx + 1
                        break
            else:
                toc_page_idx = 1

            page_map, total_pages = _detect_pages_from_pdf(pdf_file, toc_entries, min_search_page_idx=toc_page_idx)
            stats["pages"] = total_pages

            if settings.get("two_pass_pdf", True) and spec.get("toc", True):
                # Pass 2 с точными номерами страниц и статистикой в реферате
                _build_single_pass(spec, base_dir, out_path, cache_dir, page_map=page_map, stats=stats)
                convert_docx_to_pdf(out_path, pdf_dir)
                page_map2, total_pages2 = _detect_pages_from_pdf(pdf_file, toc_entries, min_search_page_idx=toc_page_idx)
                stats["pages"] = total_pages2
                if page_map2 != page_map:
                    # Pass 3 при редком сдвиге длины цифр (например 9 -> 10)
                    _build_single_pass(spec, base_dir, out_path, cache_dir, page_map=page_map2, stats=stats)
                    if export_pdf:
                        convert_docx_to_pdf(out_path, pdf_dir)
                total_pages = stats["pages"]

            if export_pdf:
                shutil.copy2(pdf_file, out_path.with_suffix(".pdf"))

        _patch_zip_metadata(out_path, spec, total_pages)

    return {
        "docx_path": str(out_path),
        "pdf_path": str(out_path.with_suffix(".pdf")) if export_pdf else None,
        "stats": stats,
        "toc_pages": page_map,
    }
