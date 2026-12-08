"""Фронтальные и заключительные структурные элементы по СТО САФУ 2026."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import docx
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt

from .ooxml import (
    add_bookmark,
    add_paragraph,
    add_table_cell_text,
    set_cell_borders,
    set_cell_margins,
    set_outline_level,
    set_row_cant_split,
    set_row_repeat_header,
    set_run_font,
    set_table_borderless,
    set_table_grid_borders,
    usable_width_cm,
)
from .schema import resolve_path


def add_structural_heading(
    doc: docx.Document,
    title: str,
    bm_id: int,
    bm_name: str,
    settings: dict[str, Any],
    *,
    page_break: bool = True,
) -> Any:
    """Добавляет центрированный полужирный заголовок структурного элемента (СТО п. 4.2.1)."""
    p = add_paragraph(
        doc,
        text=title,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0.0,
        before_pt=0,
        after_pt=12,
        line_spacing=settings["line_spacing"],
        bold=True,
        size_pt=settings["font_size_pt"],
        font_name=settings["font_name"],
        page_break_before=page_break,
        keep_with_next=True,
    )
    set_outline_level(p, 0)
    add_bookmark(p, bm_id, bm_name)
    return p


def build_assignment_sheet(doc: docx.Document, spec: dict[str, Any], base_dir: Path) -> None:
    """Строит нативный лист задания в Word (или скан только при explicit mode='image')."""
    assign = spec.get("assignment_sheet")
    if not assign or assign.get("enabled") is False:
        return

    settings = spec["settings"]
    tp = spec["title_page"]
    wt_def = spec["_work_defaults"]
    font_name = settings["font_name"]
    total_w = usable_width_cm(settings)

    if assign.get("mode") == "image" and assign.get("image_path"):
        img_p = resolve_path(assign["image_path"], base_dir)
        p = add_paragraph(
            doc,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            first_line_cm=0,
            before_pt=0,
            after_pt=0,
            line_spacing=1.0,
            font_name=font_name,
        )
        p.add_run().add_picture(str(img_p), width=Cm(min(16.2, total_w)))
        return

    # Нативный лист задания по форме СТО 2026 Приложение Б (стр. 104-105)
    add_paragraph(
        doc,
        tp["university_ministry"],
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0,
        line_spacing=1.1,
        size_pt=11,
        font_name=font_name,
    )
    add_paragraph(
        doc,
        f"{tp['university_org_type']} {tp['university_level']}",
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0,
        line_spacing=1.1,
        size_pt=11,
        font_name=font_name,
    )
    add_paragraph(
        doc,
        tp["university_name"],
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0,
        after_pt=4,
        line_spacing=1.1,
        bold=True,
        size_pt=11,
        font_name=font_name,
    )

    sub_org = tp.get("department") or tp.get("institute") or ""
    if sub_org:
        add_paragraph(
            doc,
            sub_org,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            first_line_cm=0,
            after_pt=8,
            line_spacing=1.1,
            size_pt=11,
            font_name=font_name,
        )

    heading = assign.get("heading") or wt_def["assignment_heading"]
    add_paragraph(
        doc,
        heading,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0,
        before_pt=6,
        after_pt=8,
        line_spacing=1.15,
        bold=True,
        size_pt=12,
        font_name=font_name,
    )

    # Таблица основных реквизитов задания (органичный редактируемый вид без рамок)
    tbl_meta = doc.add_table(rows=0, cols=2)
    tbl_meta.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borderless(tbl_meta)

    meta_rows = [
        ("Дисциплина / модуль:", assign.get("discipline") or tp.get("discipline", "")),
        ("Обучающемуся:", f"{tp.get('student', '')}, {tp.get('course', '')} курс, группа {tp.get('group', '')}".strip(", ")),
        ("Направление подготовки:", " ".join(x for x in (tp.get("direction", ""), tp.get("profile", "")) if x)),
        ("Тема работы:", assign.get("topic") or tp.get("topic", "")),
    ]
    if assign.get("variant"):
        meta_rows.append(("Вариант:", str(assign["variant"])))

    w_lbl = 5.0
    w_val = total_w - w_lbl
    for lbl, val in meta_rows:
        if not val:
            continue
        row = tbl_meta.add_row()
        set_row_cant_split(row)
        set_cell_margins(row.cells[0], top_dxa=25, bottom_dxa=25, left_dxa=0, right_dxa=60)
        set_cell_margins(row.cells[1], top_dxa=25, bottom_dxa=25, left_dxa=40, right_dxa=0)
        add_table_cell_text(row.cells[0], lbl, width_cm=w_lbl, bold=True, size_pt=11, font_name=font_name, line_spacing=1.15)
        add_table_cell_text(row.cells[1], val, width_cm=w_val, size_pt=11, font_name=font_name, line_spacing=1.15)
        set_cell_borders(row.cells[1], bottom="single", sz=4)

    # Исходные данные (текст, список или таблица параметров варианта)
    source_data = assign.get("source_data")
    if source_data:
        add_paragraph(
            doc,
            "Исходные данные и параметры индивидуального варианта:",
            align=WD_ALIGN_PARAGRAPH.LEFT,
            first_line_cm=0,
            before_pt=8,
            after_pt=4,
            line_spacing=1.15,
            bold=True,
            size_pt=11,
            font_name=font_name,
        )
        if isinstance(source_data, dict):
            tbl_sd = doc.add_table(rows=1, cols=2)
            tbl_sd.alignment = WD_TABLE_ALIGNMENT.CENTER
            set_table_grid_borders(tbl_sd, sz=4)
            set_row_repeat_header(tbl_sd.rows[0])
            set_row_cant_split(tbl_sd.rows[0])
            c_w1, c_w2 = 6.2, total_w - 6.2
            add_table_cell_text(tbl_sd.rows[0].cells[0], "Параметр", width_cm=c_w1, align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size_pt=10, font_name=font_name)
            add_table_cell_text(tbl_sd.rows[0].cells[1], "Значение по варианту", width_cm=c_w2, align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size_pt=10, font_name=font_name)
            for k, v in source_data.items():
                r = tbl_sd.add_row()
                set_row_cant_split(r)
                set_cell_margins(r.cells[0], top_dxa=25, bottom_dxa=25, left_dxa=70, right_dxa=70)
                set_cell_margins(r.cells[1], top_dxa=25, bottom_dxa=25, left_dxa=70, right_dxa=70)
                add_table_cell_text(r.cells[0], str(k), width_cm=c_w1, size_pt=10, font_name=font_name)
                add_table_cell_text(r.cells[1], str(v), width_cm=c_w2, size_pt=10, font_name=font_name)
        elif isinstance(source_data, list):
            for item in source_data:
                add_paragraph(
                    doc,
                    f"- {item}",
                    align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                    first_line_cm=0.8,
                    before_pt=0,
                    after_pt=2,
                    line_spacing=1.15,
                    size_pt=11,
                    font_name=font_name,
                )
        else:
            add_paragraph(
                doc,
                str(source_data),
                align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                first_line_cm=0.8,
                before_pt=0,
                after_pt=4,
                line_spacing=1.15,
                size_pt=11,
                font_name=font_name,
            )

    # Основные разделы / вопросы задания
    tasks = assign.get("tasks")
    if tasks:
        add_paragraph(
            doc,
            "Основные разделы работы и перечень вопросов, подлежащих рассмотрению:",
            align=WD_ALIGN_PARAGRAPH.LEFT,
            first_line_cm=0,
            before_pt=8,
            after_pt=4,
            line_spacing=1.15,
            bold=True,
            size_pt=11,
            font_name=font_name,
        )
        for idx, task in enumerate(tasks, start=1):
            add_paragraph(
                doc,
                f"{idx}. {task}",
                align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                first_line_cm=0.8,
                before_pt=0,
                after_pt=2,
                line_spacing=1.15,
                size_pt=11,
                font_name=font_name,
            )

    # Сроки и подписи (приложение Б, стр. 105)
    date_issued = assign.get("date_issued", "")
    date_due = assign.get("date_due", "")
    if date_issued or date_due:
        period = f"Срок выполнения: с {date_issued or '«___» _______ 20__ г.'} по {date_due or '«___» _______ 20__ г.'}"
        add_paragraph(
            doc,
            period,
            align=WD_ALIGN_PARAGRAPH.LEFT,
            first_line_cm=0,
            before_pt=8,
            after_pt=6,
            line_spacing=1.15,
            size_pt=11,
            font_name=font_name,
        )

    tbl_sign = doc.add_table(rows=4, cols=3)
    tbl_sign.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borderless(tbl_sign)
    sw = [round(total_w * 0.36, 2), round(total_w * 0.28, 2), round(total_w * 0.36, 2)]
    sup_val = assign.get("supervisor") or tp.get("supervisor", "")
    stud_val = tp.get("student", "")
    sign_rows = [
        ("Руководитель работы", "", sup_val),
        ("", "(подпись)", "(Ф.И.О., должность)"),
        ("Задание принял к исполнению", "", stud_val),
        ("", "(подпись обучающегося)", "(Ф.И.О. обучающегося)"),
    ]
    for ri, rvals in enumerate(sign_rows):
        is_line = ri in (0, 2)
        for ci, txt in enumerate(rvals):
            cell = tbl_sign.rows[ri].cells[ci]
            set_cell_margins(cell, top_dxa=20, bottom_dxa=10, left_dxa=30, right_dxa=30)
            add_table_cell_text(
                cell,
                txt,
                width_cm=sw[ci],
                align=WD_ALIGN_PARAGRAPH.LEFT if ci == 0 else WD_ALIGN_PARAGRAPH.CENTER,
                valign=WD_ALIGN_VERTICAL.BOTTOM,
                size_pt=11 if is_line else 8,
                font_name=font_name,
                line_spacing=1.1,
            )
            if is_line and ci in (1, 2):
                set_cell_borders(cell, bottom="single", sz=4)


def build_review_sheet(doc: docx.Document, settings: dict[str, Any]) -> None:
    """Добавляет структурный лист «Лист для замечаний»."""
    add_paragraph(
        doc,
        "Лист для замечаний",
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0.0,
        before_pt=0,
        after_pt=12,
        line_spacing=settings["line_spacing"],
        bold=True,
        size_pt=settings["font_size_pt"],
        font_name=settings["font_name"],
        page_break_before=False,
        keep_with_next=True,
    )


def build_abstract(
    doc: docx.Document,
    spec: dict[str, Any],
    stats: dict[str, int] | None = None,
) -> None:
    """Строит раздел «Реферат» или «Аннотация» по СТО 2026 п. 3.2 и Приложению В."""
    ab = spec.get("abstract")
    if not ab:
        return
    settings = spec["settings"]
    tp = spec["title_page"]
    font_name = settings["font_name"]
    font_size = settings["font_size_pt"]
    ls = settings["line_spacing"]

    title = ab.get("title", "Реферат")
    add_paragraph(
        doc,
        title,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0.0,
        before_pt=0,
        after_pt=12,
        line_spacing=ls,
        bold=True,
        size_pt=font_size,
        font_name=font_name,
        keep_with_next=True,
    )

    if ab.get("include_author_header", True) and tp.get("student") and tp.get("topic"):
        add_paragraph(
            doc,
            f"{tp['student']}. {tp['topic']}.",
            first_line_cm=1.25,
            line_spacing=ls,
            size_pt=font_size,
            font_name=font_name,
        )
        if tp.get("supervisor"):
            add_paragraph(
                doc,
                f"Руководитель – {tp['supervisor']}.",
                first_line_cm=1.25,
                line_spacing=ls,
                size_pt=font_size,
                font_name=font_name,
            )

    if stats and ab.get("include_stats", True):
        parts = [f"{stats['pages']} с."]
        if stats.get("figures"):
            parts.append(f"{stats['figures']} рис.")
        if stats.get("tables"):
            parts.append(f"{stats['tables']} табл.")
        if stats.get("sources"):
            parts.append(f"{stats['sources']} источн.")
        if stats.get("appendices"):
            parts.append(f"{stats['appendices']} прил.")
        add_paragraph(
            doc,
            f"Работа состоит из {', '.join(parts)}.",
            first_line_cm=1.25,
            line_spacing=ls,
            size_pt=font_size,
            font_name=font_name,
        )

    if ab.get("keywords"):
        kw_str = ", ".join(k.lower() for k in ab["keywords"])
        add_paragraph(
            doc,
            f"Ключевые слова: {kw_str}.",
            first_line_cm=1.25,
            line_spacing=ls,
            size_pt=font_size,
            font_name=font_name,
        )

    text_blocks = ab.get("text", [])
    if isinstance(text_blocks, str):
        text_blocks = [p.strip() for p in text_blocks.split("\n\n") if p.strip()]
    for para in text_blocks:
        add_paragraph(
            doc,
            para,
            first_line_cm=1.25,
            line_spacing=ls,
            size_pt=font_size,
            font_name=font_name,
        )

    if ab.get("ai_note"):
        add_paragraph(
            doc,
            ab["ai_note"],
            first_line_cm=1.25,
            line_spacing=ls,
            size_pt=font_size,
            font_name=font_name,
        )


def _format_bib_item(item: str | dict[str, Any]) -> str:
    """Форматирует библиографическую запись из словаря по СТО 2026 Приложение М, либо возвращает строку."""
    if isinstance(item, str):
        return item.strip()

    btype = item.get("type", "web")
    author = item.get("author", "").strip()
    title = item.get("title", "").strip()
    resp = item.get("responsibility", "").strip()
    site = item.get("site", "").strip()
    city = item.get("city", "").strip()
    publisher = item.get("publisher", "").strip()
    year = str(item.get("year", "")).strip()
    pages = str(item.get("pages", "")).strip()
    journal = item.get("journal", "").strip()
    issue = item.get("issue", "").strip()
    doi = item.get("doi", "").strip()
    url = item.get("url", "").strip()
    accessed = item.get("accessed", "").strip()
    access_mode = item.get("access_mode", "").strip()

    def _end_dot(s: str) -> str:
        s = s.rstrip()
        return s if s.endswith(".") else f"{s}."

    if btype == "web":
        head = f"{author} {title}".strip() if author else title
        if site:
            if "[офиц." not in site and "[сайт]" not in site and "[информ." not in site:
                site_fmt = f"{site}: [офиц. сайт]"
            else:
                site_fmt = site
            res = _end_dot(f"{head} // {site_fmt}")
        elif publisher:
            res = _end_dot(f"{head}: [офиц. сайт] / {publisher}")
        else:
            res = f"{head}: [офиц. сайт]."
        if year:
            res += f" – {year.rstrip('.')}."
        if url:
            acc = f" (дата обращения: {accessed})" if accessed else ""
            res += f" – URL: {url}{acc}."
        if access_mode:
            res += f" – Режим доступа: {_end_dot(access_mode)}"
        return res

    if btype == "article":
        head = f"{author} {title}".strip() if author else title
        if resp:
            head += f" / {resp}"
        if doi:
            head += f". – DOI {doi}"
        res = _end_dot(f"{head} // {journal}")
        if year:
            res += f" – {year.rstrip('.')}."
        if issue:
            res += f" – № {issue}."
        if pages:
            res += f" – С. {pages}."
        if url:
            acc = f" (дата обращения: {accessed})" if accessed else ""
            res += f" – URL: {url}{acc}."
        return res

    # book / standard / law
    head = f"{author} {title}".strip() if author else title
    if resp:
        head += f" / {resp}"
    res = _end_dot(head)
    pub_parts = []
    if city and publisher:
        pub_parts.append(f"{city}: {publisher}")
    elif publisher:
        pub_parts.append(publisher)
    elif city:
        pub_parts.append(city)
    if year:
        pub_parts.append(year.rstrip("."))
    if pub_parts:
        res += f" – {_end_dot(', '.join(pub_parts))}"
    if pages:
        p_txt = pages if pages.endswith(("с.", "c.")) else f"{pages} с."
        res += f" – {p_txt}"
    if url:
        acc = f" (дата обращения: {accessed})" if accessed else ""
        res += f" – URL: {url}{acc}."
    return res


def _bib_sort_key(text: str) -> tuple[int, str]:
    """Ключ сортировки по СТО п. 4.13.4.1: кириллица по алфавиту, затем латиница по алфавиту."""
    clean = text.lstrip("0123456789. \t«\"(")
    if not clean:
        return (2, "")
    first = clean[0]
    is_cyr = ("а" <= first.lower() <= "я") or first.lower() == "ё"
    return (0 if is_cyr else 1, clean.lower())


def build_bibliography(
    doc: docx.Document,
    spec: dict[str, Any],
    bm_id: int,
    *,
    page_break: bool = True,
) -> int:
    """Строит список использованных источников по СТО п. 4.13.3–4.13.15."""
    bib = spec.get("bibliography")
    if not bib:
        return 0
    settings = spec["settings"]
    title = bib.get("title", "Список использованных источников")
    add_structural_heading(doc, title, bm_id, "_toc_refs", settings, page_break=page_break)

    formatted = [_format_bib_item(it) for it in bib.get("items", [])]
    if bib.get("sort", "alphabetical") == "alphabetical":
        formatted.sort(key=_bib_sort_key)

    for idx, entry in enumerate(formatted, start=1):
        # Удаляем случайную ручную нумерацию в начале, чтобы поставить корректную без точки
        clean = entry
        if len(clean) >= 2 and clean[0].isdigit():
            import re
            clean = re.sub(r"^\d+[\.\)]?\s+", "", clean)
        # СТО 2026 п. 4.13.3: арабская цифра БЕЗ точки, отступ 1,25 см, без полужирного и курсива
        add_paragraph(
            doc,
            f"{idx} {clean}",
            align=WD_ALIGN_PARAGRAPH.JUSTIFY,
            first_line_cm=1.25,
            line_spacing=settings["line_spacing"],
            bold=False,
            italic=False,
            size_pt=settings["font_size_pt"],
            font_name=settings["font_name"],
        )
    return len(formatted)


def build_independence_declaration(doc: docx.Document, spec: dict[str, Any]) -> None:
    """Строит последний лист «Сведения о самостоятельности выполнения работы» (Приложение А)."""
    ind = spec.get("independence_declaration")
    if not ind or not ind.get("enabled"):
        return
    settings = spec["settings"]
    tp = spec["title_page"]
    font_name = settings["font_name"]
    font_size = settings["font_size_pt"]
    ls = settings["line_spacing"]
    total_w = usable_width_cm(settings)

    add_paragraph(
        doc,
        "Приложение А",
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0,
        line_spacing=1.0,
        bold=True,
        size_pt=font_size,
        font_name=font_name,
        page_break_before=True,
    )
    add_paragraph(
        doc,
        "(обязательное)",
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0,
        line_spacing=1.0,
        size_pt=font_size,
        font_name=font_name,
    )
    add_paragraph(
        doc,
        "Сведения о самостоятельности выполнения работы",
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0,
        after_pt=12,
        line_spacing=ls,
        size_pt=font_size,
        font_name=font_name,
    )

    work_full = ind.get("work_title") or f"{spec['_work_defaults']['title_heading'].capitalize()} «{tp.get('topic', '')}»"
    delivery = ind.get("delivery", "загружен на платформу Sakai")
    add_paragraph(
        doc,
        f"Работа {work_full} выполнена мной самостоятельно.",
        first_line_cm=1.25,
        line_spacing=ls,
        size_pt=font_size,
        font_name=font_name,
    )
    add_paragraph(
        doc,
        "Используемые в работе материалы и концепции из публикуемой литературы и других источников имеют ссылки на них.",
        first_line_cm=1.25,
        line_spacing=ls,
        size_pt=font_size,
        font_name=font_name,
    )
    add_paragraph(
        doc,
        f"Электронный вариант работы передан мной на кафедру/отделение ({delivery}).",
        first_line_cm=1.25,
        after_pt=24,
        line_spacing=ls,
        size_pt=font_size,
        font_name=font_name,
    )

    tbl = doc.add_table(rows=2, cols=3)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borderless(tbl)
    cw = [round(total_w * 0.34, 2), round(total_w * 0.32, 2), round(total_w * 0.34, 2)]
    stud_short = ind.get("student_short") or tp.get("student", "")
    date_txt = ind.get("date") or "«___» __________ 20___ г."
    for ci, txt in enumerate((date_txt, "", stud_short)):
        c = tbl.rows[0].cells[ci]
        add_table_cell_text(c, txt, width_cm=cw[ci], align=WD_ALIGN_PARAGRAPH.CENTER, size_pt=11, font_name=font_name)
        if ci in (1, 2):
            set_cell_borders(c, bottom="single", sz=4)
    for ci, txt in enumerate(("", "(подпись)", "(инициалы, фамилия)")):
        add_table_cell_text(tbl.rows[1].cells[ci], txt, width_cm=cw[ci], align=WD_ALIGN_PARAGRAPH.CENTER, size_pt=8, font_name=font_name)
