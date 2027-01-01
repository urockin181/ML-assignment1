/* Audi EHD – Täglicher Betriebsstatus: PDF export (browser).
 *
 * The PDF is the built-in template's static pages (web/pdf_layer/static.pdf,
 * rendered once from the template) with today's values drawn on top at the
 * places measured in web/pdf_layer/layout.json. Needs PDFLib and fontkit.
 *
 *   const pdfBlob = await BSPDF.build(report, assets)
 *   // report: result of BS.buildReport; assets: {layout, staticPdf, fonts}
 */
(function (global) {
"use strict";

const EMU_PER_PT = 12700;
const PAGE_H = 540;

const rgbOf = (PDFLib, c) => Array.isArray(c)
  ? PDFLib.rgb(c[0], c[1], c[2])
  : PDFLib.rgb(parseInt(c.slice(0, 2), 16) / 255, parseInt(c.slice(2, 4), 16) / 255,
               parseInt(c.slice(4, 6), 16) / 255);

// Annular sector, angles in degrees clockwise from 12 o'clock, as an SVG path
// with its origin at the circle centre (SVG y grows downwards).
function sector(r, r0, a0, a1) {
  const pt = (rad, a) => {
    const t = a * Math.PI / 180;
    return [+(rad * Math.sin(t)).toFixed(3), +(-rad * Math.cos(t)).toFixed(3)];
  };
  const large = a1 - a0 > 180 ? 1 : 0;
  const [x0, y0] = pt(r, a0), [x1, y1] = pt(r, a1);
  const [x2, y2] = pt(r0, a1), [x3, y3] = pt(r0, a0);
  return `M ${x0} ${y0} A ${r} ${r} 0 ${large} 1 ${x1} ${y1} ` +
         `L ${x2} ${y2} A ${r0} ${r0} 0 ${large} 0 ${x3} ${y3} Z`;
}

// Same series as BS's replaceGauge: [value, colour] from 12 o'clock clockwise
function gaugeSegments(percent) {
  const r2 = x => Math.round(x * 100) / 100;
  const p = r2(Math.max(0, Math.min(100, percent)));
  const BLUE = "0058AB", GREY = "EDF1F4";
  return p >= 50
    ? [[r2(p - 50), BLUE], [r2(100 - p), GREY], [100, null], [50, BLUE]]
    : [[0, BLUE], [50, GREY], [100, null], [p, BLUE], [r2(50 - p), GREY]];
}

async function build(report, assets) {
  const PDFLib = global.PDFLib, fontkit = global.fontkit;
  const {PDFDocument} = PDFLib;
  const L = assets.layout, BS = global.BS, k = report.figures, info = report.pdfInfo;
  const col = c => rgbOf(PDFLib, c);

  const out = await PDFDocument.create();
  out.registerFontkit(fontkit);
  const base = await PDFDocument.load(assets.staticPdf);
  const pages = await out.copyPages(base, base.getPageIndices());
  pages.forEach(p => out.addPage(p));
  const title = report.fileName.replace(/\.pptx$/i, "");
  out.setTitle(title);
  out.setCreator("Betriebsstatus Generator");
  out.setProducer("Betriebsstatus Generator");

  const fonts = {};
  async function font(name) {
    if (!fonts[name]) {
      if (!assets.fonts[name]) throw new Error(`font ${name} missing`);
      fonts[name] = await out.embedFont(assets.fonts[name], {subset: true});
    }
    return fonts[name];
  }
  // Text at a baseline; align "left" (x = start) or "center" (x = centre)
  async function text(page, str, spec, x, y, align = "left", maxW = Infinity) {
    const f = await font(spec.font);
    let s = String(str);
    if (f.widthOfTextAtSize(s, spec.size) > maxW) {          // too long: shorten with …
      while (s.length > 1 && f.widthOfTextAtSize(s + "…", spec.size) > maxW) s = s.slice(0, -1);
      s += "…";
    }
    const w = f.widthOfTextAtSize(s, spec.size);
    page.drawText(s, {x: align === "center" ? x - w / 2 : x, y, size: spec.size,
                      font: f, color: col(spec.color)});
  }

  // Slide 1: Status vom dd/mm/yyyy
  await text(pages[0], info.status, L.status, L.status.x, L.status.y);

  // Slides 2 and 3: date line and footer
  for (const [i, key] of [[1, "s2"], [2, "s3"]]) {
    const S = L[key];
    await text(pages[i], info.dateText, S.date, S.date.x, S.date.y);
    await text(pages[i], info.footer[i - 1], S.footer, S.footer.x, S.footer.y);
  }

  // Slide 2: gauges
  for (const g of L.gauges) {
    const value = k[g.key];
    const segs = gaugeSegments(value);
    const total = segs.reduce((s, [v]) => s + v, 0);
    let a = 0;
    for (const [v, c] of segs) {
      const a1 = a + 360 * v / total;
      if (c && v > 0)
        pages[1].drawSvgPath(sector(g.r, g.r * g.hole, a, a1), {x: g.cx, y: g.cy, color: col(c), borderWidth: 0});
      a = a1;
    }
    await text(pages[1], BS.fmtPct(value), g.value, g.value.cx, g.value.y, "center");
  }

  // Bars: one scale per slide, as in the deck
  const columns = [[k.answer, k.netto], [k.mail], [k.chat], [k.selfservice], [k.sc_volume]];
  const top = Math.max(0, ...columns.flat());
  const axisMax = (top > 0 ? top : 1) * BS.CFG.BAR_HEADROOM;
  for (const [i, key] of [[1, "s2"], [2, "s3"]]) {
    const charts = L[key].charts;
    for (let c = 0; c < charts.length; c++) {
      charts[c].bars.forEach((b, j) => {
        const v = columns[c][j];
        const h = charts[c].plot_h * v / axisMax;
        if (h > 0) pages[i].drawRectangle({x: b.x, y: b.y0, width: b.w, height: h, color: col(b.color)});
      });
      for (let j = 0; j < charts[c].bars.length; j++) {
        const b = charts[c].bars[j], v = columns[c][j];
        const h = charts[c].plot_h * v / axisMax;
        await text(pages[i], String(v), b.label, b.x + b.w / 2 + b.label_cx_off, b.y0 + h + b.label_dy, "center");
      }
    }
  }

  // Slide 3: KSL cells with their traffic-light colour
  for (const cell of L.s3.ksl_cells) {
    const value = k[cell.key];
    const target = cell.key === "ksl2" ? BS.CFG.KSL2_TARGET : BS.CFG.KSL4_TARGET;
    const inset = 0.25;                                        // keep the cell borders
    pages[2].drawRectangle({x: cell.x + inset, y: cell.y + inset, width: cell.w - 2 * inset,
                            height: cell.h - 2 * inset, color: col(BS.kslFill(BS.roundPct(value), target))});
    await text(pages[2], BS.fmtPct(value), cell.text, cell.x + cell.w / 2,
               cell.y + cell.h / 2 + cell.dy_center, "center");
  }

  // Slide 3: Beschwerden rows (same geometry as in the deck)
  const C = L.s3.complaints, T = info.complaintsTable;
  if (k.complaints.length) {
    const xs = [T.x / EMU_PER_PT];
    for (const w of T.cols) xs.push(xs[xs.length - 1] + w / EMU_PER_PT);
    let yTop = PAGE_H - (T.y + T.headerH) / EMU_PER_PT;
    for (let r = 0; r < k.complaints.length; r++) {
      const h = (T.rowH[r] || T.rowH[0]) / EMU_PER_PT;
      for (let c = 0; c < T.cols.length; c++) {
        const x = xs[c], w = xs[c + 1] - xs[c];
        pages[2].drawRectangle({x, y: yTop - h, width: w, height: h, color: col(C.fill),
                                borderColor: col(C.border), borderWidth: C.border_w});
        const v = k.complaints[r][c];
        if (v) await text(pages[2], v, C, x + C.dx, yTop - h / 2 + C.dy_center, "left", w - C.dx - C.mar_r);
      }
      yTop -= h;
    }
  }

  const bytes = await out.save();
  return new Blob([bytes], {type: "application/pdf"});
}

global.BSPDF = {build, _test: {sector, gaugeSegments}};
})(typeof window !== "undefined" ? window : globalThis);
