"""
Build the standalone weekly_service_review page with the deck template built in.

The page weekly_service_review.html has an empty
<script type="text/plain" id="template-data"></script> block. This script
puts the template deck into it (base64), so the page needs no template
upload. Keep the result out of public places: it contains the whole deck.

Usage:
    python embed_template.py TEMPLATE.pptx [OUTPUT.html]
    (default output: weekly_service_review_standalone.html)

    python embed_template.py TEMPLATE.pptx --js template.js
    writes template.js instead, for hosting the page beside it
    (the page loads template.js when it has no deck built in).
"""

import base64
import sys
import zipfile
from pathlib import Path

PAGE = Path(__file__).with_name("weekly_service_review.html")
MARK = '<script type="text/plain" id="template-data"></script>'


def main():
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    template = Path(sys.argv[1])
    if len(sys.argv) > 3 and sys.argv[2] == "--js":
        data = base64.b64encode(template.read_bytes()).decode("ascii")
        Path(sys.argv[3]).write_text(f'window.WSR_TEMPLATE = "{data}";\n', encoding="ascii")
        print(f"Saved {sys.argv[3]} with {template.name}")
        return
    out = Path(sys.argv[2]) if len(sys.argv) > 2 else PAGE.with_name("weekly_service_review_standalone.html")
    if not zipfile.is_zipfile(template):
        sys.exit(f"{template} is not a .pptx file")
    page = PAGE.read_text(encoding="utf-8")
    if page.count(MARK) != 1:
        sys.exit(f"The empty template block was not found in {PAGE}")
    data = base64.b64encode(template.read_bytes()).decode("ascii")
    lines = "\n".join(data[i:i + 120] for i in range(0, len(data), 120))
    out.write_text(page.replace(MARK, f'<script type="text/plain" id="template-data">\n{lines}\n</script>'),
                   encoding="utf-8")
    print(f"Saved {out} ({out.stat().st_size / 1e6:.1f} MB) with {template.name} built in")


if __name__ == "__main__":
    main()
