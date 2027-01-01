"""
Build Weekly_Service_Review_Builder.html: the weekly service review page
with the deck template and the JSZip library built in, so it works offline
and asks for no template.

weekly_service_review_source.html (the code) has these placeholders:
    <script id="builtin-template" type="application/octet-stream" data-name=""></script>
    <script src="vendor/jszip.min.js"></script>
    <script>window.WSR_COPY = "source";</script>
This script fills the first with the deck (base64), replaces the second
with the library itself (wrapped so that it always sets window.JSZip, even
in a viewer that provides its own module loader) and marks the copy as the
builder. Keep the result out of public places: it contains
the whole deck.

Usage:
    python embed_template.py TEMPLATE.pptx [OUTPUT.html]
    (default output: Weekly_Service_Review_Builder.html)
"""

import base64
import sys
import zipfile
from pathlib import Path

HERE = Path(__file__).parent
PAGE = HERE / "weekly_service_review_source.html"
JSZIP = HERE / "vendor" / "jszip.min.js"
TEMPLATE_MARK = '<script id="builtin-template" type="application/octet-stream" data-name=""></script>'
JSZIP_MARK = '<script src="vendor/jszip.min.js"></script>'
COPY_MARK = '<script>window.WSR_COPY = "source";</script>'


def main():
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    template = Path(sys.argv[1])
    out = Path(sys.argv[2]) if len(sys.argv) > 2 else HERE / "Weekly_Service_Review_Builder.html"
    if not zipfile.is_zipfile(template):
        sys.exit(f"{template} is not a .pptx file")

    page = PAGE.read_text(encoding="utf-8")
    for mark in (TEMPLATE_MARK, JSZIP_MARK, COPY_MARK):
        if page.count(mark) != 1:
            sys.exit(f"Placeholder not found in {PAGE}: {mark}")
    lib = JSZIP.read_text(encoding="utf-8")
    if "</script" in lib.lower():
        sys.exit("The JSZip file cannot be inlined (it contains </script>)")

    data = base64.b64encode(template.read_bytes()).decode("ascii")
    name = template.name.replace('"', "")
    page = page.replace(TEMPLATE_MARK,
                        f'<script id="builtin-template" type="application/octet-stream" data-name="{name}">{data}</script>')
    wrapped = ("<script>(function () { var define, module, exports;\n" + lib +
               "\n;window.WSR_JSZIP = window.JSZip; })();</script>")
    page = page.replace(JSZIP_MARK, wrapped)
    page = page.replace(COPY_MARK, '<script>window.WSR_COPY = "builder";</script>')
    out.write_text(page, encoding="utf-8")
    print(f"Saved {out} ({out.stat().st_size / 1e6:.1f} MB) with {template.name} and JSZip built in")


if __name__ == "__main__":
    main()
