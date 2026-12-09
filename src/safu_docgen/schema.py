"""Загрузка, нормализация и валидация спецификации документа и профиля студента."""

from __future__ import annotations

import copy
import json
import os
from pathlib import Path
from typing import Any

import yaml

DEFAULT_PROFILE_PATH = Path.home() / ".config" / "safu-docgen" / "profile.yaml"

WORK_TYPE_DEFAULTS: dict[str, dict[str, Any]] = {
    "rgr": {
        "title_heading": "РАСЧЕТНО-ГРАФИЧЕСКАЯ РАБОТА",
        "assignment_heading": "ЗАДАНИЕ НА РАСЧЕТНО-ГРАФИЧЕСКУЮ РАБОТУ",
        "grade_label": "Отметка о зачете",
        "review_sheet": True,
        "toc": True,
        "numbering_mode": "per_section",
    },
    "coursework": {
        "title_heading": "КУРСОВАЯ РАБОТА",
        "assignment_heading": "ЗАДАНИЕ НА КУРСОВУЮ РАБОТУ",
        "grade_label": "Признать, что работа\nвыполнена и защищена\nс отметкой",
        "review_sheet": False,
        "toc": True,
        "numbering_mode": "per_section",
    },
    "course_project": {
        "title_heading": "КУРСОВОЙ ПРОЕКТ",
        "assignment_heading": "ЗАДАНИЕ НА КУРСОВОЙ ПРОЕКТ",
        "grade_label": "Признать, что работа\nвыполнена и защищена\nс отметкой",
        "review_sheet": True,
        "toc": True,
        "numbering_mode": "per_section",
    },
    "lab": {
        "title_heading": "ОТЧЕТ ПО ЛАБОРАТОРНОЙ РАБОТЕ",
        "assignment_heading": "ЗАДАНИЕ НА ЛАБОРАТОРНУЮ РАБОТУ",
        "grade_label": "Отметка о зачете",
        "review_sheet": False,
        "toc": False,
        "numbering_mode": "continuous",
    },
    "practice": {
        "title_heading": "ОТЧЕТ\nо прохождении практики",
        "assignment_heading": "ИНДИВИДУАЛЬНОЕ ЗАДАНИЕ НА ПРАКТИКУ",
        "grade_label": "Признать, что отчет выполнен\nи защищен с отметкой",
        "review_sheet": False,
        "toc": True,
        "numbering_mode": "continuous",
    },
}

DEFAULT_SETTINGS: dict[str, Any] = {
    "font_name": "Times New Roman",
    "font_size_pt": 14,
    "line_spacing": 1.5,
    "first_line_indent_cm": 1.25,
    "margin_left_cm": 3.0,
    "margin_right_cm": 1.5,
    "margin_top_cm": 2.0,
    "margin_bottom_cm": 2.0,
    "footer_distance_cm": 1.25,
    "auto_number_sections": True,
    "two_pass_pdf": True,
}


def deep_merge(base: dict[str, Any], override: dict[str, Any]) -> dict[str, Any]:
    """Рекурсивно объединяет словари конфигурации, не изменяя исходные."""
    out = copy.deepcopy(base)
    for k, v in override.items():
        if isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = deep_merge(out[k], v)
        else:
            out[k] = copy.deepcopy(v)
    return out


def load_data_file(path: str | Path) -> dict[str, Any]:
    """Загружает YAML или JSON файл."""
    p = Path(path)
    raw = p.read_text(encoding="utf-8")
    if p.suffix.lower() == ".json":
        data = json.loads(raw)
    else:
        data = yaml.safe_load(raw)
    if not isinstance(data, dict):
        raise ValueError(f"Файл {p} должен содержать объект (словарь) на верхнем уровне.")
    return data


def load_profile(profile_path: str | Path | None = None) -> dict[str, Any]:
    """Загружает профиль студента из ~/.config/safu-docgen/profile.yaml, если он существует."""
    p = Path(profile_path) if profile_path else DEFAULT_PROFILE_PATH
    if p.exists():
        return load_data_file(p)
    return {}


def resolve_path(path_str: str, base_dir: Path) -> Path:
    """Разрешает относительный путь относительно директории спецификации."""
    p = Path(os.path.expanduser(path_str))
    if not p.is_absolute():
        p = base_dir / p
    return p.resolve()


def load_spec(spec_path: str | Path, profile_path: str | Path | None = None) -> tuple[dict[str, Any], Path]:
    """Загружает спецификацию работы, объединяет с профилем и дефолтами СТО 2026."""
    sp = Path(spec_path).resolve()
    base_dir = sp.parent
    raw_spec = load_data_file(sp)
    profile = load_profile(profile_path)

    work_type = raw_spec.get("work_type", "rgr")
    if work_type not in WORK_TYPE_DEFAULTS:
        supported = ", ".join(sorted(WORK_TYPE_DEFAULTS))
        raise ValueError(f"Неизвестный work_type={work_type!r}. Поддерживаются: {supported}")

    wt_defaults = WORK_TYPE_DEFAULTS[work_type]

    spec = copy.deepcopy(raw_spec)

    # Объединение настроек СТО
    settings = deep_merge(DEFAULT_SETTINGS, profile.get("settings", {}))
    settings.setdefault("numbering_mode", wt_defaults["numbering_mode"])
    settings = deep_merge(settings, spec.get("settings", {}))
    spec["settings"] = settings

    # Объединение титульных данных с профилем студента
    profile_tp = profile.get("title_page", profile)
    tp = deep_merge(
        {
            "university_ministry": "МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ РОССИЙСКОЙ ФЕДЕРАЦИИ",
            "university_org_type": "федеральное государственное автономное образовательное учреждение",
            "university_level": "высшего образования",
            "university_name": "«Северный (Арктический) федеральный университет имени М.В. Ломоносова»",
            "institute": "",
            "department": "",
            "discipline_label": "По дисциплине",
            "discipline": "",
            "topic": "",
            "student": "",
            "direction": "",
            "profile": "",
            "course": "",
            "group": "",
            "supervisor": "",
            "city": "Архангельск",
            "year": 2026,
        },
        {k: v for k, v in profile_tp.items() if k not in ("settings",)},
    )
    tp = deep_merge(tp, spec.get("title_page", {}))
    spec["title_page"] = tp

    spec.setdefault("toc", wt_defaults["toc"])
    spec.setdefault("review_sheet", wt_defaults["review_sheet"])

    # Нормализация путей к медиа и внешним листингам относительно base_dir
    spec["_base_dir"] = str(base_dir)
    spec["_work_defaults"] = copy.deepcopy(wt_defaults)
    return spec, base_dir
