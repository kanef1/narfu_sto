"""Тесты преобразования ANSI-вывода терминала."""

from safu_docgen.ansi_render import ansi_to_html, render_ansi_to_png


def test_ansi_to_html_preserves_colors():
    raw = "\x1b[0;32mok: [worker1]\x1b[0m\n\x1b[1;33mchanged: [worker2]\x1b[0m"
    html_out = ansi_to_html(raw)
    assert "#4E9A06" in html_out
    assert "#FCE94F" in html_out
    assert "font-weight:700" in html_out
    assert "ok: [worker1]" in html_out


def test_render_ansi_to_png(tmp_path):
    from PIL import Image

    out_png = tmp_path / "term.png"
    size = render_ansi_to_png("\x1b[0;32mworker1 | SUCCESS => pong\x1b[0m\n", out_png)
    assert out_png.exists()
    assert size[0] > 400 and size[1] > 40
    with Image.open(out_png) as im:
        assert im.getpixel((0, 0)) == (12, 12, 12)
