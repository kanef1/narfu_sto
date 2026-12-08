"""Рендеринг ANSI-вывода терминала в PNG (300 DPI) для отчётов по DevOps/ИТ."""

from __future__ import annotations

import html
import os
import re
import subprocess
import tempfile
from pathlib import Path
from PIL import Image

from .platform_tools import find_browser

ANSI_COLORS = {
    30: "#2E3436",
    31: "#CC0000",
    32: "#4E9A06",
    33: "#C4A000",
    34: "#3465A4",
    35: "#75507B",
    36: "#06989A",
    37: "#D3D7CF",
    90: "#555753",
    91: "#EF2929",
    92: "#8AE234",
    93: "#FCE94F",
    94: "#729FCF",
    95: "#AD7FA8",
    96: "#34E2E2",
    97: "#EEEEEC",
}

BRIGHT_COLORS = {
    30: "#555753",
    31: "#EF2929",
    32: "#8AE234",
    33: "#FCE94F",
    34: "#729FCF",
    35: "#AD7FA8",
    36: "#34E2E2",
    37: "#EEEEEC",
}

SGR_RE = re.compile(r"\x1b\[([0-9;]*)m")
NON_SGR_RE = re.compile(r"\x1b\[[0-9;]*[A-Za-ln-z]")


def ansi_to_html(ansi_text: str) -> str:
    """Преобразует ANSI SGR escape-последовательности в HTML-разметку."""
    cleaned = NON_SGR_RE.sub("", ansi_text).replace("\r\n", "\n").replace("\r", "\n")

    out: list[str] = []
    fg: str | None = None
    bold = False
    pos = 0
    span_open = False

    def _span() -> str:
        styles = []
        if fg:
            styles.append(f"color:{fg}")
        if bold:
            styles.append("font-weight:700")
        return f'<span style="{";".join(styles)}">' if styles else ""

    for m in SGR_RE.finditer(cleaned):
        chunk = cleaned[pos : m.start()]
        if chunk:
            out.append(html.escape(chunk))
        codes_str = m.group(1)
        codes = [int(c) for c in codes_str.split(";") if c] if codes_str else [0]
        if span_open:
            out.append("</span>")
            span_open = False
        for c in codes:
            if c == 0:
                fg = None
                bold = False
            elif c == 1:
                bold = True
            elif c == 22:
                bold = False
            elif c == 39:
                fg = None
            elif c in ANSI_COLORS:
                fg = BRIGHT_COLORS[c] if (bold and c in BRIGHT_COLORS) else ANSI_COLORS[c]
        s = _span()
        if s:
            out.append(s)
            span_open = True
        pos = m.end()

    tail = cleaned[pos:]
    if tail:
        out.append(html.escape(tail))
    if span_open:
        out.append("</span>")
    return "".join(out)


def render_ansi_to_png(
    ansi_text: str,
    out_png: str | Path,
    *,
    width_px: int = 1020,
    font_size_px: float = 13.5,
    dpi: int = 300,
) -> tuple[int, int]:
    """Рендерит сырой ANSI-текст терминала в обрезанный PNG-скриншот 300 DPI."""
    out_path = Path(out_png)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    body_html = ansi_to_html(ansi_text)
    html_doc = f"""<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  body {{ background: #FFFFFF; margin: 0; padding: 0; }}
  #term {{
    display: inline-block;
    width: {width_px}px;
    background: #0C0C0C;
    color: #E0E0E0;
    font-family: "Liberation Mono", "Noto Sans Mono", "DejaVu Sans Mono", "Consolas", "SF Mono", "Menlo", monospace;
    font-size: {font_size_px}px;
    line-height: 1.32;
    padding: 12px 14px;
    white-space: pre-wrap;
    overflow-wrap: anywhere;
    word-break: break-word;
    border: 1px solid #2A2A2A;
  }}
</style>
</head>
<body><div id="term">{body_html}</div></body>
</html>
"""
    plain_lines = SGR_RE.sub("", NON_SGR_RE.sub("", ansi_text)).splitlines() or [""]
    est_rows = sum(max(1, (len(line) // 110) + 1) for line in plain_lines) + 4
    win_h = max(400, min(8000, est_rows * 24 + 80))

    with tempfile.TemporaryDirectory(prefix="safu_ansi_") as tmp_dir:
        tmp_html = os.path.join(tmp_dir, "term.html")
        tmp_png = os.path.join(tmp_dir, "raw.png")
        with open(tmp_html, "w", encoding="utf-8") as f:
            f.write(html_doc)

        browser = find_browser()
        subprocess.run(
            [
                browser,
                "--headless",
                "--disable-gpu",
                "--no-sandbox",
                f"--window-size={width_px + 80},{win_h}",
                "--force-device-scale-factor=2",
                f"--screenshot={tmp_png}",
                Path(tmp_html).as_uri(),
            ],
            check=True,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )

        im = Image.open(tmp_png).convert("RGB")
        diff = im.point(lambda p: 255 if p < 250 else 0)
        bbox = diff.getbbox()
        if bbox:
            im = im.crop(bbox)
        im.save(out_path, dpi=(dpi, dpi))
        return im.size
