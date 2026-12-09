"""CLI интерфейс для safu-docgen."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

import yaml

from .ansi_render import render_ansi_to_png
from .builder import build_document
from .linter import check_docx
from .schema import DEFAULT_PROFILE_PATH, load_spec


def _cmd_build(args: argparse.Namespace) -> int:
    spec, base_dir = load_spec(args.spec, profile_path=args.profile)
    out_path = Path(args.output) if args.output else Path(args.spec).with_suffix(".docx")
    result = build_document(spec, base_dir, out_path, export_pdf=args.pdf)
    print(f"[OK] Создан файл: {result['docx_path']}")
    if result["pdf_path"]:
        print(f"[OK] Создан PDF: {result['pdf_path']}")
    st = result["stats"]
    print(
        f"[STATS] Страниц: {st['pages']}, рисунков: {st['figures']}, "
        f"таблиц: {st['tables']}, листингов: {st['listings']}, "
        f"источников: {st['sources']}, приложений: {st['appendices']}"
    )
    if args.lint:
        lres = check_docx(out_path, check_pdf=True)
        for msg in lres.warnings:
            print(f"[WARN] {msg}")
        for msg in lres.errors:
            print(f"[ERROR] {msg}")
        if not lres.ok:
            return 2
        print("[LINT] Проверка СТО 2026 пройдена без ошибок.")
    return 0


def _cmd_check(args: argparse.Namespace) -> int:
    lres = check_docx(args.docx, check_pdf=not args.no_pdf)
    for msg in lres.info:
        print(f"[INFO] {msg}")
    for msg in lres.warnings:
        print(f"[WARN] {msg}")
    for msg in lres.errors:
        print(f"[ERROR] {msg}")
    if lres.ok:
        print("[OK] Ошибок соответствия СТО 2026 не обнаружено.")
        return 0
    return 2


def _cmd_ansi2png(args: argparse.Namespace) -> int:
    inp = Path(args.input)
    if inp.is_dir():
        out_dir = Path(args.output) if args.output else inp / "images"
        files = sorted(inp.glob("*.ansi"))
        if not files:
            print(f"[WARN] В {inp} не найдено файлов *.ansi")
            return 0
        for f in files:
            out_png = out_dir / f"{f.stem}.png"
            size = render_ansi_to_png(f.read_text(encoding="utf-8"), out_png, width_px=args.width)
            print(f"[RENDERED] {out_png} -> {size}")
    else:
        out_png = Path(args.output) if args.output else inp.with_suffix(".png")
        size = render_ansi_to_png(inp.read_text(encoding="utf-8"), out_png, width_px=args.width)
        print(f"[RENDERED] {out_png} -> {size}")
    return 0


def _cmd_init_profile(args: argparse.Namespace) -> int:
    out_p = Path(args.output) if args.output else DEFAULT_PROFILE_PATH
    out_p.parent.mkdir(parents=True, exist_ok=True)
    profile = {
        "title_page": {
            "institute": args.institute,
            "student": args.student,
            "direction": args.direction,
            "profile": args.profile_name,
            "course": args.course,
            "group": args.group,
            "city": "Архангельск",
        },
        "settings": {
            "font_name": "Times New Roman",
            "font_size_pt": 14,
            "line_spacing": 1.5,
            "margin_left_cm": 3.0,
            "margin_right_cm": 1.5,
            "margin_top_cm": 2.0,
            "margin_bottom_cm": 2.0,
        },
    }
    out_p.write_text(yaml.safe_dump(profile, allow_unicode=True, sort_keys=False), encoding="utf-8")
    print(f"[OK] Профиль сохранён: {out_p}")
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="safu-docgen", description="Генератор работ САФУ по СТО 2026")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_build = sub.add_parser("build", help="Собрать DOCX из YAML/JSON спецификации")
    p_build.add_argument("spec", help="Путь к файлу спецификации (.yaml / .json)")
    p_build.add_argument("-o", "--output", help="Путь к выходному .docx (по умолчанию рядом со спецификацией)")
    p_build.add_argument("--profile", help="Путь к profile.yaml (по умолчанию ~/.config/safu-docgen/profile.yaml)")
    p_build.add_argument("--pdf", action="store_true", help="Также сохранить PDF рядом с .docx")
    p_build.add_argument("--no-lint", dest="lint", action="store_false", help="Пропустить автопроверку СТО после сборки")
    p_build.set_defaults(func=_cmd_build, lint=True)

    p_check = sub.add_parser("check", help="Проверить готовый .docx на соответствие СТО 2026")
    p_check.add_argument("docx", help="Путь к файлу .docx")
    p_check.add_argument("--no-pdf", action="store_true", help="Не запускать LibreOffice для проверки пагинации")
    p_check.set_defaults(func=_cmd_check)

    p_ansi = sub.add_parser("ansi2png", help="Преобразовать .ansi файл или папку в PNG (300 DPI)")
    p_ansi.add_argument("input", help="Путь к .ansi файлу или каталогу")
    p_ansi.add_argument("-o", "--output", help="Выходной .png файл или каталог")
    p_ansi.add_argument("--width", type=int, default=1020, help="Ширина окна терминала в px")
    p_ansi.set_defaults(func=_cmd_ansi2png)

    p_prof = sub.add_parser("init-profile", help="Создать профиль студента ~/.config/safu-docgen/profile.yaml")
    p_prof.add_argument("-o", "--output", help="Путь сохранения profile.yaml")
    p_prof.add_argument("--student", default="Лукин Павел Викторович")
    p_prof.add_argument("--institute", default="Высшая школа информационных технологий и автоматизированных систем")
    p_prof.add_argument("--direction", default="09.03.01 Информатика и вычислительная техника")
    p_prof.add_argument("--profile-name", default="DevOps-инженер")
    p_prof.add_argument("--course", default="3")
    p_prof.add_argument("--group", default="151419")
    p_prof.set_defaults(func=_cmd_init_profile)

    args = parser.parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
