"""
Build the standalone weekly_service_review page with the deck template built in.

The page weekly_service_review.html has an empty
<script type="text/plain" id="template-data"></script> block. This script
replaces it with a script that sets window.WSR_TEMPLATE to the deck
(base64), so the page needs no template upload. Keep the result out of public places: it contains the whole deck.

Usage:
    python embed_template.py TEMPLATE.pptx [OUTPUT.html]
    (default output: Weekly_Service_Review_Builder.html)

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
    out = Path(sys.argv[2]) if len(sys.argv) > 2 else PAGE.with_name("Weekly_Service_Review_Builder.html")
    if not zipfile.is_zipfile(template):
        sys.exit(f"{template} is not a .pptx file")
    page = PAGE.read_text(encoding="utf-8")
    if page.count(MARK) != 1:
        sys.exit(f"The empty template block was not found in {PAGE}")
    data = base64.b64encode(template.read_bytes()).decode("ascii")
    block = f'<script id="template-data">window.WSR_TEMPLATE = "{data}";</script>'
    out.write_text(page.replace(MARK, block), encoding="utf-8")
    print(f"Saved {out} ({out.stat().st_size / 1e6:.1f} MB) with {template.name} built in")


if __name__ == "__main__":
    main()
