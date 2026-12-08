"""Низкоуровневые помощники OOXML и типографики СТО САФУ 2026."""

from __future__ import annotations

from typing import Any

import docx
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor


def cm_to_twips(cm: float) -> int:
    """Переводит сантиметры в twips (dxa)."""
    return int(round(cm * 566.929))


def usable_width_cm(settings: dict[str, Any]) -> float:
    """Возвращает ширину текстового поля листа А4 (21.0 см минус поля)."""
    return 21.0 - float(settings["margin_left_cm"]) - float(settings["margin_right_cm"])


def set_run_font(
    run: Any,
    font_name: str = "Times New Roman",
    size_pt: float = 12,
    bold: bool = False,
    italic: bool = False,
    color: tuple[int, int, int] = (0, 0, 0),
) -> None:
    """Явно задаёт гарнитуру (включая cs/eastAsia), кегль и цвет для run."""
    run.font.name = font_name
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), font_name)
    run.font.size = Pt(size_pt)
    if bold:
        run.bold = True
    if italic:
        run.italic = True
    run.font.color.rgb = RGBColor(*color)


def configure_base_styles(doc: docx.Document, settings: dict[str, Any]) -> None:
    """Сбрасывает базовые стили чистого документа под СТО 2026."""
    font_name = settings["font_name"]
    font_size = settings["font_size_pt"]
    line_spacing = settings["line_spacing"]

    for style_name in ("Normal", "Footer", "Header"):
        if style_name in doc.styles:
            st = doc.styles[style_name]
            st.font.name = font_name
            st.font.size = Pt(font_size)
            st.font.color.rgb = RGBColor(0, 0, 0)
            rPr = st._element.get_or_add_rPr()
            rFonts = rPr.find(qn("w:rFonts"))
            if rFonts is None:
                rFonts = OxmlElement("w:rFonts")
                rPr.insert(0, rFonts)
            for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
                rFonts.set(qn(attr), font_name)
            pf = st.paragraph_format
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            pf.line_spacing = 1.0 if style_name in ("Footer", "Header") else line_spacing

    apply_section_geometry(doc.sections[0], settings)
    doc.sections[0].different_first_page_header_footer = False
    clear_footer(doc.sections[0])


def apply_section_geometry(section: Any, settings: dict[str, Any]) -> None:
    """Задаёт формат А4 и поля страницы по СТО 2026."""
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.left_margin = Cm(float(settings["margin_left_cm"]))
    section.right_margin = Cm(float(settings["margin_right_cm"]))
    section.top_margin = Cm(float(settings["margin_top_cm"]))
    section.bottom_margin = Cm(float(settings["margin_bottom_cm"]))
    section.footer_distance = Cm(float(settings["footer_distance_cm"]))
    section.header_distance = Cm(1.25)


def clear_footer(section: Any) -> None:
    """Очищает верхний/нижний колонтитул раздела (делает страницы ненумерованными)."""
    section.footer.is_linked_to_previous = False
    section.first_page_footer.is_linked_to_previous = False
    for ftr in (section.footer, section.first_page_footer):
        for p in list(ftr.paragraphs):
            p._element.getparent().remove(p._element)
        ftr.add_paragraph()


def enable_page_numbers(section: Any, settings: dict[str, Any]) -> None:
    """Добавляет сквозной номер страницы по центру нижнего колонтитула (без точки)."""
    section.different_first_page_header_footer = False
    section.footer.is_linked_to_previous = False
    ftr = section.footer
    for p in list(ftr.paragraphs):
        p._element.getparent().remove(p._element)

    p = ftr.add_paragraph()
    pf = p.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf.first_line_indent = Cm(0)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.0

    font_name = settings["font_name"]
    font_size = settings["font_size_pt"]

    def _add_field_run(instr: str | None = None, fld_type: str | None = None, text: str | None = None):
        r = p.add_run()
        set_run_font(r, font_name=font_name, size_pt=font_size)
        if fld_type:
            fc = OxmlElement("w:fldChar")
            fc.set(qn("w:fldCharType"), fld_type)
            r._r.append(fc)
        if instr:
            it = OxmlElement("w:instrText")
            it.set(qn("xml:space"), "preserve")
            it.text = instr
            r._r.append(it)
        if text:
            r.text = text

    _add_field_run(fld_type="begin")
    _add_field_run(instr=" PAGE ")
    _add_field_run(fld_type="separate")
    _add_field_run(text="1")
    _add_field_run(fld_type="end")

    # Гарантируем сквозную нумерацию (без w:start)
    sectPr = section._sectPr
    pgNumType = sectPr.find(qn("w:pgNumType"))
    if pgNumType is not None:
        sectPr.remove(pgNumType)
    pgNumType = OxmlElement("w:pgNumType")
    pgNumType.set(qn("w:fmt"), "decimal")
    sectPr.append(pgNumType)


def add_next_page_section(doc: docx.Document, settings: dict[str, Any], numbered: bool = False) -> Any:
    """Добавляет новый раздел с разрывом на следующую страницу."""
    sec = doc.add_section(WD_SECTION.NEW_PAGE)
    apply_section_geometry(sec, settings)
    if numbered:
        enable_page_numbers(sec, settings)
    else:
        sec.different_first_page_header_footer = False
        clear_footer(sec)
    return sec


def add_paragraph(
    doc: docx.Document,
    text: str = "",
    *,
    align: WD_ALIGN_PARAGRAPH | None = WD_ALIGN_PARAGRAPH.JUSTIFY,
    first_line_cm: float | None = 1.25,
    left_cm: float | None = None,
    right_cm: float | None = None,
    before_pt: float = 0,
    after_pt: float = 0,
    line_spacing: float = 1.5,
    bold: bool = False,
    italic: bool = False,
    size_pt: float = 12,
    font_name: str = "Times New Roman",
    page_break_before: bool = False,
    keep_with_next: bool = False,
    keep_together: bool = False,
) -> Any:
    """Добавляет абзац с точными параметрами форматирования."""
    p = doc.add_paragraph()
    pf = p.paragraph_format
    if align is not None:
        pf.alignment = align
    if first_line_cm is not None:
        pf.first_line_indent = Cm(first_line_cm)
    if left_cm is not None:
        pf.left_indent = Cm(left_cm)
    if right_cm is not None:
        pf.right_indent = Cm(right_cm)
    pf.space_before = Pt(before_pt)
    pf.space_after = Pt(after_pt)
    pf.line_spacing = line_spacing
    pf.page_break_before = page_break_before
    pf.keep_with_next = keep_with_next
    pf.keep_together = keep_together
    if text:
        r = p.add_run(text)
        set_run_font(r, font_name=font_name, size_pt=size_pt, bold=bold, italic=italic)
    return p


def add_bookmark(p: Any, bm_id: int, bm_name: str) -> None:
    """Оборачивает абзац закладкой для оглавления и PDF-ссылок."""
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), str(bm_id))
    start.set(qn("w:name"), bm_name)
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), str(bm_id))
    p._p.insert(0, start)
    p._p.append(end)


def set_outline_level(p: Any, level: int) -> None:
    """Задаёт уровень структуры для закладок PDF (п. 3.12.1) и отключает перенос."""
    pPr = p._p.get_or_add_pPr()
    ol = OxmlElement("w:outlineLvl")
    ol.set(qn("w:val"), str(level))
    pPr.append(ol)
    pPr.append(OxmlElement("w:suppressAutoHyphens"))


def add_toc_entry(
    doc: docx.Document,
    title: str,
    bm_name: str,
    page_num: str,
    level: int,
    settings: dict[str, Any],
) -> Any:
    """Добавляет кликабельную строку оглавления с отточием и полем PAGEREF (п. 3.3.8–3.3.10)."""
    indent_cm = 0.0 if level == 0 else (1.25 if level == 1 else 2.0)
    align = WD_ALIGN_PARAGRAPH.JUSTIFY if level == 0 else WD_ALIGN_PARAGRAPH.LEFT
    p = add_paragraph(
        doc,
        align=align,
        first_line_cm=indent_cm,
        before_pt=0,
        after_pt=0,
        line_spacing=settings["line_spacing"],
        size_pt=settings["font_size_pt"],
        font_name=settings["font_name"],
    )
    pPr = p._p.get_or_add_pPr()
    tabs = OxmlElement("w:tabs")
    tab = OxmlElement("w:tab")
    tab.set(qn("w:val"), "right")
    tab.set(qn("w:leader"), "dot")
    tab.set(qn("w:pos"), str(cm_to_twips(usable_width_cm(settings))))
    tabs.append(tab)
    pPr.append(tabs)

    font_name = settings["font_name"]
    sz_half_pt = str(int(round(float(settings["font_size_pt"]) * 2)))

    hl = OxmlElement("w:hyperlink")
    hl.set(qn("w:anchor"), bm_name)
    hl.set(qn("w:history"), "1")

    def mk_run(txt: str | None = None) -> OxmlElement:
        r = OxmlElement("w:r")
        rPr = OxmlElement("w:rPr")
        rFonts = OxmlElement("w:rFonts")
        for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            rFonts.set(qn(attr), font_name)
        rPr.append(rFonts)
        col = OxmlElement("w:color")
        col.set(qn("w:val"), "000000")
        rPr.append(col)
        sz = OxmlElement("w:sz")
        sz.set(qn("w:val"), sz_half_pt)
        szCs = OxmlElement("w:szCs")
        szCs.set(qn("w:val"), sz_half_pt)
        rPr.append(sz)
        rPr.append(szCs)
        r.append(rPr)
        if txt is not None:
            t = OxmlElement("w:t")
            t.set(qn("xml:space"), "preserve")
            t.text = txt
            r.append(t)
        return r

    hl.append(mk_run(title))
    r_tab = mk_run()
    r_tab.append(OxmlElement("w:tab"))
    hl.append(r_tab)

    r_beg = mk_run()
    fc_b = OxmlElement("w:fldChar")
    fc_b.set(qn("w:fldCharType"), "begin")
    r_beg.append(fc_b)
    hl.append(r_beg)

    r_ins = mk_run()
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" PAGEREF {bm_name} \\h "
    r_ins.append(instr)
    hl.append(r_ins)

    r_sep = mk_run()
    fc_s = OxmlElement("w:fldChar")
    fc_s.set(qn("w:fldCharType"), "separate")
    r_sep.append(fc_s)
    hl.append(r_sep)

    hl.append(mk_run(str(page_num)))

    r_end = mk_run()
    fc_e = OxmlElement("w:fldChar")
    fc_e.set(qn("w:fldCharType"), "end")
    r_end.append(fc_e)
    hl.append(r_end)

    p._p.append(hl)
    return p


def set_cell_borders(
    cell: Any,
    *,
    top: str | None = None,
    bottom: str | None = None,
    left: str | None = None,
    right: str | None = None,
    sz: int = 4,
    color: str = "000000",
) -> None:
    """Настраивает границы отдельной ячейки таблицы (val='single' или 'none')."""
    tcPr = cell._tc.get_or_add_tcPr()
    existing = tcPr.find(qn("w:tcBorders"))
    if existing is not None:
        tcPr.remove(existing)
    parts = [f'<w:tcBorders {nsdecls("w")}>']
    for edge, val in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        if val == "single":
            parts.append(f'<w:{edge} w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>')
        elif val == "none":
            parts.append(f'<w:{edge} w:val="none" w:sz="0" w:space="0" w:color="auto"/>')
    parts.append("</w:tcBorders>")
    tcPr.append(parse_xml("".join(parts)))


def set_cell_margins(cell: Any, top_dxa: int = 40, bottom_dxa: int = 40, left_dxa: int = 80, right_dxa: int = 80) -> None:
    """Устанавливает внутренние отступы ячейки таблицы."""
    tcPr = cell._tc.get_or_add_tcPr()
    existing = tcPr.find(qn("w:tcMar"))
    if existing is not None:
        tcPr.remove(existing)
    mar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top_dxa}" w:type="dxa"/>'
        f'<w:left w:w="{left_dxa}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom_dxa}" w:type="dxa"/>'
        f'<w:right w:w="{right_dxa}" w:type="dxa"/>'
        "</w:tcMar>"
    )
    tcPr.append(mar)


def set_table_grid_borders(table: Any, sz: int = 4, color: str = "000000") -> None:
    """Задаёт чёрную сетку 0,25 мм для таблицы по СТО 2026 п. 4.9.7."""
    tblPr = table._tbl.tblPr
    existing = tblPr.find(qn("w:tblBorders"))
    if existing is not None:
        tblPr.remove(existing)
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        "</w:tblBorders>"
    )
    tblPr.append(borders)


def set_table_borderless(table: Any) -> None:
    """Убирает все видимые границы таблицы (для форм титульного листа и задания)."""
    tblPr = table._tbl.tblPr
    existing = tblPr.find(qn("w:tblBorders"))
    if existing is not None:
        tblPr.remove(existing)
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        "</w:tblBorders>"
    )
    tblPr.append(borders)


def set_row_repeat_header(row: Any) -> None:
    """Помечает строку как повторяющуюся шапку таблицы при переносе на новую страницу."""
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:tblHeader")) is None:
        trPr.append(OxmlElement("w:tblHeader"))


def set_row_cant_split(row: Any) -> None:
    """Запрещает разрыв строки таблицы между страницами."""
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:cantSplit")) is None:
        trPr.append(OxmlElement("w:cantSplit"))


def add_table_cell_text(
    cell: Any,
    text: str,
    *,
    width_cm: float | None = None,
    align: WD_ALIGN_PARAGRAPH = WD_ALIGN_PARAGRAPH.LEFT,
    valign: WD_ALIGN_VERTICAL = WD_ALIGN_VERTICAL.CENTER,
    bold: bool = False,
    italic: bool = False,
    size_pt: float = 10,
    font_name: str = "Times New Roman",
    line_spacing: float = 1.0,
    before_pt: float = 1,
    after_pt: float = 1,
) -> Any:
    """Заполняет ячейку таблицы текстом с нужными отступами и шрифтом."""
    if width_cm is not None:
        cell.width = Cm(width_cm)
    cell.vertical_alignment = valign
    p = cell.paragraphs[0]
    pf = p.paragraph_format
    pf.alignment = align
    pf.first_line_indent = Cm(0)
    pf.space_before = Pt(before_pt)
    pf.space_after = Pt(after_pt)
    pf.line_spacing = line_spacing
    for r in list(p.runs):
        r._r.getparent().remove(r._r)
    if text:
        r = p.add_run(text)
        set_run_font(r, font_name=font_name, size_pt=size_pt, bold=bold, italic=italic)
    return p
