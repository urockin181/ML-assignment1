#!/usr/bin/env python3
"""Inline the template, the PDF layer, the libraries and the engine into one
HTML file.

    python web/build.py      ->  betriebsstatus_generator.html (repo root)

The result works offline: open it in Edge or Chrome by double-click.

A Content-Security-Policy is added that lets the browser run only the exact
scripts and styles in the file (by SHA-256 hash) and blocks every network
connection, external file, form and image, so no data can leave the page.
The SHA-256 of the finished file is printed (and written next to it) so a
copy can be checked with:  Get-FileHash betriebsstatus_generator.html
"""
import base64
import hashlib
import re
from pathlib import Path

web = Path(__file__).resolve().parent
html = (web / "app.html").read_text(encoding="utf-8")
parts = {
    "/*__JSZIP__*/": web / "vendor" / "jszip.min.js",
    "/*__PDFLIB__*/": web / "vendor" / "pdf-lib.min.js",
    "/*__FONTKIT__*/": web / "vendor" / "fontkit.umd.min.js",
    "/*__ENGINE__*/": web / "engine.js",
    "/*__PDFJS__*/": web / "pdf.js",
}
# The PowerPoint template is built in: the one in the repo root whose name
# contains "Betriebsstatus" and "JJJJ" (same rule as the Python script).
templates = sorted(p for p in web.parent.glob("*.pptx")
                   if "betriebsstatus" in p.name.lower() and "jjjj" in p.name.lower()
                   and not p.name.startswith("~$"))
if not templates:
    raise SystemExit("No template (…Betriebsstatus…JJJJ….pptx) in " + str(web.parent))
tpl = templates[0]
html = html.replace("/*__TPLNAME__*/", tpl.name.replace("&", "&amp;").replace('"', "&quot;"))
html = html.replace("/*__TEMPLATE__*/", base64.b64encode(tpl.read_bytes()).decode())
print(f"Template: {tpl.name}")

# PDF export: static pages + measured layout (made by pdf_layer.py) + fonts
import json  # noqa: E402
layer = web / "pdf_layer"
layout = json.loads((layer / "layout.json").read_text(encoding="utf-8"))
if layout.get("template") != tpl.name:
    raise SystemExit(f"pdf_layer was made for '{layout.get('template')}', not '{tpl.name}': "
                     "run web/pdf_layer.py first")
html = html.replace("/*__PDFLAYOUT__*/", json.dumps(layout, separators=(",", ":")).replace("</", "<\\/"))
html = html.replace("/*__PDFSTATIC__*/", base64.b64encode((layer / "static.pdf").read_bytes()).decode())


def used_fonts(o):
    if isinstance(o, dict):
        if "font" in o:
            yield o["font"]
        for v in o.values():
            yield from used_fonts(v)
    elif isinstance(o, list):
        for v in o:
            yield from used_fonts(v)


font_tags = "\n".join(
    f'<script id="font-{name}" data-font="{name}" type="application/octet-stream">'
    f'{base64.b64encode((web / "fonts" / (name + ".ttf")).read_bytes()).decode()}</script>'
    for name in sorted(set(used_fonts(layout))))
html = html.replace("<!--__PDFFONTS__-->", font_tags)

for marker, path in parts.items():
    code = path.read_text(encoding="utf-8").replace("</script", "<\\/script")
    assert marker in html, marker
    html = html.replace(marker, code)


def hashes(tag):
    blocks = re.findall(rf"<{tag}>(.*?)</{tag}>", html, flags=re.S)   # plain <script> only
    return " ".join(
        "'sha256-" + base64.b64encode(hashlib.sha256(b.encode("utf-8")).digest()).decode() + "'"
        for b in blocks)


csp = ("default-src 'none'; "
       f"script-src {hashes('script')}; "
       f"style-src {hashes('style')}; "
       "img-src 'none'; font-src 'none'; connect-src 'none'; media-src 'none'; "
       "object-src 'none'; frame-src 'none'; worker-src 'none'; "
       "form-action 'none'; base-uri 'none'")
assert "<!--__CSP__-->" in html
html = html.replace("<!--__CSP__-->",
                    f'<meta http-equiv="Content-Security-Policy" content="{csp}">')

out = web.parent / "betriebsstatus_generator.html"
out.write_bytes(html.encode("utf-8"))
digest = hashlib.sha256(out.read_bytes()).hexdigest().upper()
(web.parent / "betriebsstatus_generator.sha256.txt").write_text(
    f"{digest}  {out.name}\n", encoding="utf-8")
print(f"{out}  ({out.stat().st_size // 1024} KB)\nSHA-256 {digest}")
