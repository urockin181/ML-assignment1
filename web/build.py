#!/usr/bin/env python3
"""Inline the libraries and the engine into one HTML file.

    python web/build.py      ->  betriebsstatus_generator.html (repo root)

The result works offline: open it in Edge or Chrome by double-click.
"""
from pathlib import Path

web = Path(__file__).resolve().parent
html = (web / "app.html").read_text(encoding="utf-8")
parts = {
    "/*__JSZIP__*/": web / "vendor" / "jszip.min.js",
    "/*__XLSX__*/": web / "vendor" / "xlsx.mini.min.js",
    "/*__ENGINE__*/": web / "engine.js",
}
for marker, path in parts.items():
    code = path.read_text(encoding="utf-8").replace("</script", "<\\/script")
    assert marker in html, marker
    html = html.replace(marker, code)
out = web.parent / "betriebsstatus_generator.html"
out.write_text(html, encoding="utf-8")
print(f"{out}  ({out.stat().st_size // 1024} KB)")
