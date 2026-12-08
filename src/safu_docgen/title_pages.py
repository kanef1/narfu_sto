"""Построение нативных титульных листов САФУ по СТО 2026 Приложение Б."""

from __future__ import annotations

from typing import Any

import docx
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt

from .ooxml import (
    add_paragraph,
    add_table_cell_text,
    set_cell_borders,
    set_cell_margins,
    set_run_font,
    set_table_borderless,
    usable_width_cm,
)


def _add_hint_row(cell: Any, hint: str, font_name: str, align: WD_ALIGN_PARAGRAPH = WD_ALIGN_PARAGRAPH.CENTER) -> None:
    """Добавляет мелкую подстрочную подсказку под линией формы титульного листа."""
    p = cell.add_paragraph()
    pf = p.paragraph_format
    pf.alignment = align
    pf.first_line_indent = Cm(0)
    pf.space_before = Pt(1)
    pf.space_after = Pt(2)
    pf.line_spacing = 1.0
    r = p.add_run(hint)
    set_run_font(r, font_name=font_name, size_pt=8)


def _add_underlined_field(
    doc: docx.Document,
    label: str,
    value: str,
    total_w: float,
    label_w: float,
    font_name: str,
    bold_value: bool = False,
) -> None:
    """Добавляет строку-таблицу вида `Метка   | Значение (подчёркнутое)`."""
    tbl = doc.add_table(rows=1, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borderless(tbl)

    c0, c1 = tbl.rows[0].cells[0], tbl.rows[0].cells[1]
    val_w = total_w - label_w
    set_cell_margins(c0, top_dxa=20, bottom_dxa=20, left_dxa=0, right_dxa=60)
    set_cell_margins(c1, top_dxa=20, bottom_dxa=20, left_dxa=40, right_dxa=0)

    add_table_cell_text(
        c0,
        label,
        width_cm=label_w,
        align=WD_ALIGN_PARAGRAPH.LEFT,
        valign=WD_ALIGN_VERTICAL.BOTTOM,
        size_pt=12,
        font_name=font_name,
        line_spacing=1.15,
    )
    add_table_cell_text(
        c1,
        value or " ",
        width_cm=val_w,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        valign=WD_ALIGN_VERTICAL.BOTTOM,
        bold=bold_value,
        size_pt=12,
        font_name=font_name,
        line_spacing=1.15,
    )
    set_cell_borders(c1, bottom="single", sz=4)


def _supervisor_short(supervisor: str) -> str:
    """Извлекает `И.О. Фамилия` для строки подписи из полной строки руководителя."""
    if not supervisor:
        return ""
    head = supervisor.split(",")[0].split("/")[0].strip()
    parts = head.split()
    if len(parts) >= 3:
        # "Деменков Максим Евгеньевич" -> "М.Е. Деменков"
        return f"{parts[1][0]}.{parts[2][0]}. {parts[0]}"
    return head


def build_title_page(doc: docx.Document, spec: dict[str, Any]) -> None:
    """Генерирует нативный титульный лист по СТО 2026 Приложение Б в разделе 0."""
    tp = spec["title_page"]
    settings = spec["settings"]
    wt = spec.get("work_type", "rgr")
    wt_def = spec["_work_defaults"]
    font_name = settings["font_name"]
    total_w = usable_width_cm(settings)

    # Шапка министерства и университета
    add_paragraph(
        doc,
        tp["university_ministry"],
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0,
        line_spacing=1.15,
        size_pt=12,
        font_name=font_name,
    )
    add_paragraph(
        doc,
        tp["university_org_type"],
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0,
        line_spacing=1.15,
        size_pt=12,
        font_name=font_name,
    )
    add_paragraph(
        doc,
        tp["university_level"],
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0,
        line_spacing=1.15,
        size_pt=12,
        font_name=font_name,
    )
    add_paragraph(
        doc,
        tp["university_name"],
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0,
        after_pt=10,
        line_spacing=1.15,
        bold=True,
        size_pt=12,
        font_name=font_name,
    )

    # Наименование высшей школы / института с подчёркиванием и подсказкой
    tbl_inst = doc.add_table(rows=2, cols=1)
    tbl_inst.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borderless(tbl_inst)
    c_i0 = tbl_inst.rows[0].cells[0]
    c_i1 = tbl_inst.rows[1].cells[0]
    set_cell_margins(c_i0, top_dxa=20, bottom_dxa=20, left_dxa=0, right_dxa=0)
    set_cell_margins(c_i1, top_dxa=10, bottom_dxa=20, left_dxa=0, right_dxa=0)
    add_table_cell_text(
        c_i0,
        tp.get("institute") or " ",
        width_cm=total_w,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        size_pt=12,
        font_name=font_name,
        line_spacing=1.15,
    )
    set_cell_borders(c_i0, bottom="single", sz=4)
    add_table_cell_text(
        c_i1,
        "(наименование высшей школы / филиала / института / колледжа)",
        width_cm=total_w,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        size_pt=8,
        font_name=font_name,
        line_spacing=1.0,
    )

    # Заголовок вида работы
    work_heading = tp.get("work_label_override") or wt_def["title_heading"]
    if wt == "practice":
        add_paragraph(
            doc,
            "ОТЧЕТ",
            align=WD_ALIGN_PARAGRAPH.CENTER,
            first_line_cm=0,
            before_pt=24,
            after_pt=2,
            line_spacing=1.15,
            bold=True,
            size_pt=14,
            font_name=font_name,
        )
        add_paragraph(
            doc,
            "о прохождении практики",
            align=WD_ALIGN_PARAGRAPH.CENTER,
            first_line_cm=0,
            before_pt=0,
            after_pt=14,
            line_spacing=1.15,
            bold=True,
            size_pt=12,
            font_name=font_name,
        )
    else:
        add_paragraph(
            doc,
            work_heading,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            first_line_cm=0,
            before_pt=24,
            after_pt=14,
            line_spacing=1.15,
            bold=True,
            size_pt=14,
            font_name=font_name,
        )

    # Блок дисциплины / темы или полей практики
    if wt == "practice":
        _add_underlined_field(doc, "Вид практики:", tp.get("practice_kind", ""), total_w, 4.0, font_name)
        _add_underlined_field(doc, "Тип практики:", tp.get("practice_type", ""), total_w, 4.0, font_name)
        _add_underlined_field(
            doc, "Место прохождения практики:", tp.get("practice_base", ""), total_w, 6.2, font_name
        )
        _add_underlined_field(
            doc, "Срок прохождения:", tp.get("practice_dates", "с «___» _______ 20__ г. по «___» _______ 20__ г."),
            total_w, 4.2, font_name,
        )
    else:
        disc_label = tp.get("discipline_label") or "По дисциплине/междисциплинарному курсу/модулю"
        _add_underlined_field(doc, disc_label, tp.get("discipline", ""), total_w, 5.2, font_name)
        if tp.get("topic"):
            _add_underlined_field(doc, "На тему", tp["topic"], total_w, 2.5, font_name, bold_value=True)

    add_paragraph(doc, "", first_line_cm=0, after_pt=14, line_spacing=1.0, font_name=font_name)

    # Правый блок сведений об обучающемся и руководителе
    left_empty_w = round(total_w * 0.40, 2)
    right_col_w = round(total_w - left_empty_w, 2)

    tbl_info = doc.add_table(rows=5, cols=2)
    tbl_info.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borderless(tbl_info)

    sup_label = "Руководитель практики от университета:" if wt == "practice" else "Руководитель:"
    info_entries = [
        ("Выполнил (-а) обучающийся (-аяся):", tp.get("student", ""), "(Ф.И.О.)"),
        (
            "Направление подготовки / специальность:",
            " ".join(x for x in (tp.get("direction", ""), tp.get("profile", "")) if x),
            "(код и наименование)",
        ),
        ("Курс:", str(tp.get("course", "")), None),
        ("Группа:", str(tp.get("group", "")), None),
        (sup_label, tp.get("supervisor", ""), "(Ф.И.О. руководителя, должность / уч. степень / звание)"),
    ]

    for row_idx, (lbl, val, hint) in enumerate(info_entries):
        c_l = tbl_info.rows[row_idx].cells[0]
        c_r = tbl_info.rows[row_idx].cells[1]
        set_cell_margins(c_l, top_dxa=20, bottom_dxa=20, left_dxa=0, right_dxa=40)
        set_cell_margins(c_r, top_dxa=20, bottom_dxa=20, left_dxa=40, right_dxa=0)
        add_table_cell_text(c_l, "", width_cm=left_empty_w, size_pt=12, font_name=font_name, line_spacing=1.0)
        if hint is None:
            # Курс: 3 / Группа: 151419 в одну строку
            add_table_cell_text(
                c_r,
                f"{lbl} {val}".strip(),
                width_cm=right_col_w,
                align=WD_ALIGN_PARAGRAPH.LEFT,
                size_pt=12,
                font_name=font_name,
                line_spacing=1.15,
            )
            set_cell_borders(c_r, bottom="single", sz=4)
        else:
            p = add_table_cell_text(
                c_r,
                lbl,
                width_cm=right_col_w,
                align=WD_ALIGN_PARAGRAPH.LEFT,
                size_pt=12,
                font_name=font_name,
                line_spacing=1.15,
            )
            p_val = c_r.add_paragraph()
            pf_v = p_val.paragraph_format
            pf_v.alignment = WD_ALIGN_PARAGRAPH.LEFT
            pf_v.first_line_indent = Cm(0)
            pf_v.space_before = Pt(1)
            pf_v.space_after = Pt(0)
            pf_v.line_spacing = 1.15
            r_v = p_val.add_run(val or " ")
            set_run_font(r_v, font_name=font_name, size_pt=12)
            # Нижняя граница только под значением: используем вложенную форму или нижнюю границу ячейки
            set_cell_borders(c_r, bottom="single", sz=4)
            # Пояснение (Ф.И.О.) выводим строкой ниже внутри отдельной логики? Проще: добавить hint в p_val не нужно,
            # граница будет аккуратно под строкой значения, а hint поставим прямо в следующую безграничную строку.
            # Чтобы граница была над hint, добавим hint не в эту же ячейку, а в текст после? Нет, добавим отдельный абзац с borderBottom только на p_val!
            from docx.oxml import parse_xml
            from docx.oxml.ns import nsdecls, qn

            # Убираем границу с ячейки и ставим нижнюю границу строго на абзац p_val!
            set_cell_borders(c_r, bottom="none")
            pPr = p_val._p.get_or_add_pPr()
            pPr.append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="4" w:space="1" w:color="000000"/></w:pBdr>'))
            _add_hint_row(c_r, hint, font_name)

    add_paragraph(doc, "", first_line_cm=0, after_pt=18, line_spacing=1.0, font_name=font_name)

    # Блок отметки о зачёте / защите
    tbl_grade = doc.add_table(rows=4, cols=3)
    tbl_grade.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borderless(tbl_grade)

    col_w = [round(total_w * 0.38, 2), round(total_w * 0.30, 2), round(total_w * 0.32, 2)]
    sup_short = tp.get("supervisor_short") or _supervisor_short(tp.get("supervisor", ""))
    grade_rows = [
        (wt_def["grade_label"], "", ""),
        ("", "(отметка прописью)", "(дата)"),
        ("Руководитель", "", sup_short),
        ("", "(подпись руководителя)", "(инициалы, фамилия)"),
    ]
    for ri, row_vals in enumerate(grade_rows):
        is_line_row = ri in (0, 2)
        for ci, txt in enumerate(row_vals):
            cell = tbl_grade.rows[ri].cells[ci]
            set_cell_margins(cell, top_dxa=20, bottom_dxa=10, left_dxa=40, right_dxa=40)
            add_table_cell_text(
                cell,
                txt,
                width_cm=col_w[ci],
                align=WD_ALIGN_PARAGRAPH.LEFT if ci == 0 else WD_ALIGN_PARAGRAPH.CENTER,
                valign=WD_ALIGN_VERTICAL.BOTTOM,
                size_pt=12 if is_line_row else 8,
                font_name=font_name,
                line_spacing=1.1,
            )
            if is_line_row and ci in (1, 2):
                set_cell_borders(cell, bottom="single", sz=4)

    # Город и год в самом низу 1-й страницы
    add_paragraph(
        doc,
        f"{tp.get('city', 'Архангельск')} {tp.get('year', 2026)}",
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0,
        before_pt=28,
        after_pt=0,
        line_spacing=1.0,
        size_pt=12,
        font_name=font_name,
    )
