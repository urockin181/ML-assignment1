"""
Build Weekly_Service_Review_Generator.html: one self-contained page, made the
same way as the Betriebsstatus generator:

  - the deck template in <script id="builtin-template" type="application/octet-stream">
  - JSZip inlined (no network, no CDN)
  - a Content-Security-Policy with the sha256 of every inline script and of the
    style block, so the browser runs this file's own code and nothing else, and
    the page can make no network requests.

weekly_service_review_source.html is the code; it loads vendor/jszip.min.js and
has no deck. Keep the generated page out of public places: it holds the deck.

Usage:
    python embed_template.py TEMPLATE.pptx [OUTPUT.html]
    (default output: Weekly_Service_Review_Generator.html)
"""

import base64
import hashlib
import re
import sys
import zipfile
from pathlib import Path

HERE = Path(__file__).parent
PAGE = HERE / "weekly_service_review_source.html"
JSZIP = HERE / "vendor" / "jszip.min.js"
TEMPLATE_MARK = '<script id="builtin-template" type="application/octet-stream" data-name=""></script>'
JSZIP_MARK = '<script src="vendor/jszip.min.js"></script>'
CSP_MARK = re.compile(r"<!--CSP:.*?-->")


def sha(text):
    return "'sha256-" + base64.b64encode(hashlib.sha256(text.encode("utf-8")).digest()).decode() + "'"


def main():
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    template = Path(sys.argv[1])
    out = Path(sys.argv[2]) if len(sys.argv) > 2 else HERE / "Weekly_Service_Review_Generator.html"
    if not zipfile.is_zipfile(template):
        sys.exit(f"{template} is not a .pptx file")

    page = PAGE.read_text(encoding="utf-8")
    if page.count(TEMPLATE_MARK) != 1 or page.count(JSZIP_MARK) != 1 or len(CSP_MARK.findall(page)) != 1:
        sys.exit(f"Placeholders not found in {PAGE}")
    lib = JSZIP.read_text(encoding="utf-8")
    if "</script" in lib.lower():
        sys.exit("JSZip cannot be inlined (it contains </script>)")

    data = base64.b64encode(template.read_bytes()).decode("ascii")
    name = template.name.replace('"', "")
    page = page.replace(TEMPLATE_MARK,
                        f'<script id="builtin-template" type="application/octet-stream" data-name="{name}">{data}</script>')
    # wrapped so JSZip always sets window.JSZip, even where a module loader (define/module) exists
    page = page.replace(JSZIP_MARK, "<script>(function () { var define, module, exports;\n" + lib + "\n})();</script>")

    # hashes of the inline scripts that run (not the data blocks) and of the style block
    scripts = [m.group(2) for m in re.finditer(r"<script(\s[^>]*)?>(.*?)</script>", page, re.S)
               if not (m.group(1) and "type=" in m.group(1))]
    styles = re.findall(r"<style>(.*?)</style>", page, re.S)
    csp = ("default-src 'none'; "
           f"script-src {' '.join(sha(s) for s in scripts)}; "
           f"style-src {' '.join(sha(s) for s in styles)}; "
           "img-src 'none'; font-src 'none'; connect-src 'none'; media-src 'none'; object-src 'none'; "
           "frame-src 'none'; worker-src 'none'; form-action 'none'; base-uri 'none'")
    page = CSP_MARK.sub(lambda m: f'<meta http-equiv="Content-Security-Policy" content="{csp}">', page, count=1)

    out.write_text(page, encoding="utf-8")
    print(f"Saved {out} ({out.stat().st_size / 1e6:.1f} MB): {template.name} built in, "
          f"JSZip inlined, CSP with {len(scripts)} script and {len(styles)} style hashes")


if __name__ == "__main__":
    main()
