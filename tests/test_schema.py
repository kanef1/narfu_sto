"""Тесты загрузки спецификации и профиля."""

from pathlib import Path
import yaml

from safu_docgen.schema import load_spec


def test_profile_merge(tmp_path: Path):
    prof = tmp_path / "profile.yaml"
    prof.write_text(
        yaml.safe_dump(
            {
                "title_page": {
                    "student": "Лукин Павел Викторович",
                    "group": "151419",
                    "course": "3",
                },
                "settings": {"font_size_pt": 14},
            },
            allow_unicode=True,
        ),
        encoding="utf-8",
    )
    spec_file = tmp_path / "work.yaml"
    spec_file.write_text(
        yaml.safe_dump(
            {
                "work_type": "coursework",
                "title_page": {"topic": "Тестовая тема", "discipline": "Тест"},
                "settings": {"font_size_pt": 12},
            },
            allow_unicode=True,
        ),
        encoding="utf-8",
    )
    spec, base_dir = load_spec(spec_file, profile_path=prof)
    assert base_dir == tmp_path.resolve()
    assert spec["title_page"]["student"] == "Лукин Павел Викторович"
    assert spec["title_page"]["group"] == "151419"
    assert spec["title_page"]["topic"] == "Тестовая тема"
    assert spec["settings"]["font_size_pt"] == 12
    assert spec["work_type"] == "coursework"


def test_default_font_size_is_14(tmp_path: Path):
    empty_profile = tmp_path / "missing_profile.yaml"
    spec_file = tmp_path / "work.yaml"
    spec_file.write_text(
        yaml.safe_dump(
            {
                "work_type": "rgr",
                "title_page": {"topic": "Тема", "discipline": "Предмет"},
            },
            allow_unicode=True,
        ),
        encoding="utf-8",
    )
    spec, _ = load_spec(spec_file, profile_path=empty_profile)
    assert spec["settings"]["font_size_pt"] == 14
