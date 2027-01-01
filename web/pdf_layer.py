#!/usr/bin/env python3
"""Prepare the PDF export of the HTML generator (run once per template).

The browser cannot turn a .pptx into a PDF, so the PDF is assembled from
    1. static.pdf   - the built-in template's slides, laid out exactly like a
                      generated deck but without the values that change
                      (dates, gauges, bars, KSL cells, complaint rows),
                      rendered once here by LibreOffice with the Ubuntu font;
    2. layout.json  - where LibreOffice put each changing element (measured
                      on a sample deck), so the browser can draw today's
                      values on top in the same font, size, colour and place.

Needs LibreOffice, the Ubuntu font installed, python-pptx and pdfminer.six.
The outputs are committed, so build.py itself needs none of this.

    python web/pdf_layer.py        # then: python web/build.py

Set SOFFICE to the LibreOffice command if it is not "soffice".
"""
import copy
import json
import os
import shlex
import shutil
import subprocess
import sys
import tempfile
from datetime import date
from pathlib import Path

from lxml import etree
from pdfminer.high_level import extract_pages
from pdfminer.layout import LAParams, LTChar, LTCurve, LTTextContainer, LTTextLine
from pptx import Presentation
from pptx.oxml.ns import qn

WEB = Path(__file__).resolve().parent
REPO = WEB.parent
sys.path.insert(0, str(REPO))
import betriebsstatus_report as br  # noqa: E402

OUT = WEB / "pdf_layer"
EMU_PER_PT = 12700
SLIDE_H_PT = 540.0

# Sample values: distinct, and not found anywhere else on the slides
PROBE_DATE = date(2026, 11, 30)                      # Montag
PROBE = dict(answer=412, netto=307, mail=123, chat=156, selfservice=234,
             sc_volume=789, ksl2=97.5, ksl4=80.0, handled_in_sla=0,
             complaints=[("IR00000001", "2026-11-30 09:15",
                          "EHDD Sample Group AUDI Germany", "Resolved")])
BARS = {  # slide -> [(chart shape, probe values)] in column order
    2: [("Chart 39", [412, 307]), ("Chart 43", [123]), ("Chat Chart", [156]),
        ("Chart 45", [234]), ("Chart 9", [789])],
    3: [("Chart 24", [412, 307]), ("Chart 3", [123]), ("Chat Chart", [156]),
        ("Chart 30", [234]), ("Chart 34", [789])],
}
GAUGES = [("Chart 21", "TextBox 22", "ksl2"), ("Chart 25", "TextBox 26", "ksl4")]


def soffice_pdf(pptx, outdir):
    cmd = shlex.split(os.environ.get("SOFFICE", "soffice"))
    subprocess.run(cmd + ["--headless", "--convert-to", "pdf", "--outdir", str(outdir), str(pptx)],
                   check=True, capture_output=True, timeout=600)
    return Path(outdir) / (Path(pptx).stem + ".pdf")


def build_probe(template, path):
    prs = Presentation(template)
    s1, s2, s3 = prs.slides[0], prs.slides[1], prs.slides[2]
    br.build_slide1(s1, PROBE_DATE)
    br.build_slide2(s2, PROBE_DATE, PROBE)
    br.build_slide3(s3, PROBE_DATE, PROBE)
    br.fill_complaints(br.shape(s3, "Table 40"), PROBE["complaints"])
    prs.save(path)


def blank(sh, last_run_only=False):
    runs = [r for p in sh.text_frame.paragraphs for r in p.runs]
    for r in (runs[-1:] if last_run_only else runs):
        r.text = ""


def hide_bars(chart):
    """Keep the chart (category labels, plot geometry) but hide bars and
    value labels: the browser draws those."""
    cs = chart._chartSpace
    for sppr in cs.iter(qn("c:spPr")):
        parent = sppr.getparent()
        if parent.tag in (qn("c:dPt"), qn("c:ser")):
            for fill in list(sppr):
                if fill.tag in (qn("a:solidFill"), qn("a:gradFill"), qn("a:noFill")):
                    sppr.remove(fill)
            sppr.insert(0, etree.Element(qn("a:noFill")))
    for show in cs.iter(qn("c:showVal")):
        show.set("val", "0")


def build_static(probe, path):
    prs = Presentation(probe)
    s1, s2, s3 = prs.slides[0], prs.slides[1], prs.slides[2]
    blank(br.shape(s1, "Text Placeholder 17"))
    for s in (s2, s3):
        blank(br.shape(s, "TextBox 19"), last_run_only=True)
        blank(br.shape(s, "Footer Placeholder 17"))
    for chart, value, _ in GAUGES:
        el = br.shape(s2, chart)._element
        el.getparent().remove(el)
        blank(br.shape(s2, value))
    for n, s in ((2, s2), (3, s3)):
        for chart, _ in BARS[n]:
            hide_bars(br.shape(s, chart).chart)
    for cell in br.shape(s3, "Table 21").table.rows[1].cells:
        br.set_cell_text(cell, "")
        br.set_cell_fill(cell, "FFFFFF")
    tbl = br.shape(s3, "Table 40")
    rows = tbl.table._tbl.findall(qn("a:tr"))
    for tr in rows[1:]:
        tr.getparent().remove(tr)
    tbl.height = int(rows[0].get("h"))
    prs.save(path)


# --------------------------------------------------------------------------- #
# Measuring the sample PDF
# --------------------------------------------------------------------------- #
def pdf_items(pdf):
    pages = []
    for page in extract_pages(str(pdf), laparams=LAParams(char_margin=1.0, line_margin=0.2)):
        lines, shapes = [], []

        def walk(o):
            if isinstance(o, LTTextLine):
                chars = [c for c in o if isinstance(c, LTChar)]
                if chars:
                    lines.append((o.get_text().strip(), chars))
                return
            if isinstance(o, LTCurve):                      # rects and paths
                if o.fill:
                    shapes.append(o)
                return
            if isinstance(o, LTTextContainer) or hasattr(o, "__iter__"):
                for c in o:
                    walk(c)
        walk(page)
        pages.append((lines, shapes))
    return pages


def font_of(char):
    name = char.fontname.split("+", 1)[-1]
    return name


def color_of(obj, attr="ncolor"):
    col = getattr(obj.graphicstate, attr, None) if hasattr(obj, "graphicstate") else None
    if col is None:
        col = getattr(obj, "non_stroking_color", None)
    if isinstance(col, (int, float)):
        col = (col, col, col)
    return [round(float(c), 4) for c in col][:3]


def text_item(pages, page, text, nth=0):
    found = [chars for t, chars in pages[page - 1][0] if t == text]
    if len(found) <= nth:
        raise SystemExit(f"'{text}' not found on page {page} of the sample PDF")
    chars = found[nth]
    first, last = chars[0], chars[-1]
    return {
        "x": round(first.matrix[4], 3),                    # baseline origin
        "y": round(first.matrix[5], 3),
        "cx": round((first.x0 + last.x1) / 2, 3),          # centre of the text
        "font": font_of(first),
        "size": round(first.size * 2) / 2,
        "color": color_of(first),
    }


def shape_box(slide, name):
    sh = br.shape(slide, name)
    return (sh.left / EMU_PER_PT, SLIDE_H_PT - (sh.top + sh.height) / EMU_PER_PT,
            sh.width / EMU_PER_PT, sh.height / EMU_PER_PT)


def inside(o, box, pad=2):
    x, y, w, h = box
    return (o.x0 >= x - pad and o.x1 <= x + w + pad and o.y0 >= y - pad and o.y1 <= y + h + pad)


def hexcol(rgb):
    return "".join(f"{round(c * 255):02X}" for c in rgb)


def measure(probe_pptx, probe_pdf):
    prs = Presentation(probe_pptx)
    s2, s3 = prs.slides[1], prs.slides[2]
    pages = pdf_items(probe_pdf)
    L = {"page_size": [960, 540]}

    L["status"] = text_item(pages, 1, f"Status vom {PROBE_DATE:%d/%m/%Y}")
    day = f"{br.WEEKDAYS_DE[PROBE_DATE.weekday()]}, {PROBE_DATE:%d.%m.%Y}"
    for n in (2, 3):
        L[f"s{n}"] = {
            "date": text_item(pages, n, f"Betriebsstatus vom: {day}"),
            "footer": text_item(pages, n, f"Audi EHD | Betriebsstatus | {PROBE_DATE:%d.%m.%Y}"),
        }
        # the date follows the static "Betriebsstatus vom: " - store its own start
        line = [c for t, c in pages[n - 1][0] if t == f"Betriebsstatus vom: {day}"][0]
        start = len("Betriebsstatus vom: ")
        d0 = line[start]
        L[f"s{n}"]["date"].update(x=round(d0.matrix[4], 3), y=round(d0.matrix[5], 3),
                                  font=font_of(d0), size=round(d0.size * 2) / 2,
                                  color=color_of(d0))

    # Gauges (slide 2): circle from the union of the doughnut's pieces
    L["gauges"] = []
    for chart, value, key in GAUGES:
        box = shape_box(s2, chart)
        parts = [o for o in pages[1][1] if inside(o, box)]
        x0 = min(o.x0 for o in parts); x1 = max(o.x1 for o in parts)
        y1 = max(o.y1 for o in parts)
        r = (x1 - x0) / 2
        L["gauges"].append({
            "key": key, "cx": round((x0 + x1) / 2, 3), "cy": round(y1 - r, 3), "r": round(r, 3),
            "hole": 0.5, "value": text_item(pages, 2, br.fmt_pct(PROBE[key])),
        })

    # Bars: geometry of each bar + its value label
    for n, s in ((2, s2), (3, s3)):
        top = max(v for _, vals in BARS[n] for v in vals)
        axis_max = top * br.BAR_HEADROOM
        charts = []
        for chart, vals in BARS[n]:
            box = shape_box(s, chart)
            rects = sorted((o for o in pages[n - 1][1] if inside(o, box) and o.height > 0.5),
                           key=lambda o: o.x0)
            rects = [o for o in rects if hexcol(color_of(o, "ncolor")) in ("0058AB", "D9DADD")]
            if len(rects) != len(vals):
                raise SystemExit(f"slide {n} {chart}: {len(rects)} bars found, expected {len(vals)}")
            bars = []
            for o, v in zip(rects, vals):
                lab = text_item(pages, n, str(v))
                bars.append({"x": round(o.x0, 3), "w": round(o.width, 3), "y0": round(o.y0, 3),
                             "color": hexcol(color_of(o, "ncolor")),
                             "label_dy": round(lab["y"] - o.y1, 3),
                             "label_cx_off": round(lab["cx"] - (o.x0 + o.width / 2), 3),
                             "label": {k: lab[k] for k in ("font", "size", "color")}})
            plot_h = rects[0].height / (vals[0] / axis_max)
            charts.append({"bars": bars, "plot_h": round(plot_h, 3)})
        L[f"s{n}"]["charts"] = charts

    # Slide 3: KSL cells (filled rects) and the Beschwerden rows
    cells = []
    for key, colr in (("ksl2", "D6EFDA"), ("ksl4", "F8D7DC")):
        fill = [o for o in pages[2][1] if hexcol(color_of(o, "ncolor")) == colr]
        if not fill:
            raise SystemExit(f"KSL cell fill {colr} not found on slide 3")
        o = max(fill, key=lambda r: r.width * r.height)
        t = text_item(pages, 3, br.fmt_pct(PROBE[key]))
        cells.append({"key": key, "x": round(o.x0, 3), "y": round(o.y0, 3), "w": round(o.width, 3),
                      "h": round(o.height, 3), "text": t, "dy_center": round(t["y"] - (o.y0 + o.height / 2), 3)})
    L["s3"]["ksl_cells"] = cells

    tbl = br.shape(s3, "Table 40")
    tr = tbl.table._tbl.findall(qn("a:tr"))
    header_h = int(tr[0].get("h")) / EMU_PER_PT
    row_h = int(tr[1].get("h")) / EMU_PER_PT
    row_top = SLIDE_H_PT - tbl.top / EMU_PER_PT - header_h
    row_center = row_top - row_h / 2
    t = text_item(pages, 3, PROBE["complaints"][0][0])
    tc = tr[1].findall(qn("a:tc"))[0].find(qn("a:tcPr"))
    ln = tc.find(qn("a:lnL"))
    L["s3"]["complaints"] = {
        "font": t["font"], "size": t["size"], "color": t["color"],
        "dy_center": round(t["y"] - row_center, 3),
        "dx": round(t["x"] - tbl.left / EMU_PER_PT, 3),
        "mar_r": int(tc.get("marR", 91440)) / EMU_PER_PT,
        "border_w": int(ln.get("w")) / EMU_PER_PT,
        "border": ln.find(".//" + qn("a:srgbClr")).get("val"),
        "fill": tc.find(qn("a:solidFill")).find(qn("a:srgbClr")).get("val"),
    }
    return L


def main():
    template = br.find_template()
    OUT.mkdir(exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        probe, static = tmp / "probe.pptx", tmp / "static.pptx"
        build_probe(template, probe)
        build_static(probe, static)
        probe_pdf = soffice_pdf(probe, tmp)
        static_pdf = soffice_pdf(static, tmp)
        layout = measure(probe, probe_pdf)
        layout["template"] = template.name
        shutil.copy(static_pdf, OUT / "static.pdf")
        shutil.copy(probe_pdf, OUT / "probe.pdf")          # for checking only
        (OUT / "layout.json").write_text(json.dumps(layout, indent=1), encoding="utf-8")
    fonts = sorted({v["font"] for v in _walk(layout) if isinstance(v, dict) and "font" in v})
    print(f"Wrote {OUT / 'static.pdf'} and layout.json (fonts used: {', '.join(fonts)})")


def _walk(o):
    yield o
    if isinstance(o, dict):
        for v in o.values():
            yield from _walk(v)
    elif isinstance(o, list):
        for v in o:
            yield from _walk(v)


if __name__ == "__main__":
    main()
