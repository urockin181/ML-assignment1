/* Audi EHD – Täglicher Betriebsstatus: report engine (browser).
 *
 * Same rules as betriebsstatus_report.py; keep both in step when a rule
 * changes. Needs JSZip as a global; Excel files are read and written by
 * the small reader/writer below (no other library).
 *
 *   const r = await BS.buildReport({template, qmetrics, tickets, complaints, ksl4});
 *   // r.blob (the .pptx), r.fileName, r.figures, r.notes
 *
 * template / qmetrics / tickets / complaints: {name, data: ArrayBuffer};
 * complaints may be null.
 */
(function (global) {
"use strict";

// ------------------------------------------------------------------------- //
// Settings (same as the constants in betriebsstatus_report.py)
// ------------------------------------------------------------------------- //
const CFG = {
  KSL2_TARGET: 90.0,
  KSL4_TARGET: 95.0,
  OK_FILL: "D6EFDA",     // light green  : target met
  WARN_FILL: "FFE0B3",   // light orange : below target, >= WARN_LIMIT
  NOK_FILL: "F8D7DC",    // red          : below WARN_LIMIT
  WARN_LIMIT: 85.0,
  KSL_DECIMALS: 2,
  BAR_HEADROOM: 1.15,
  GAUGE_VALUE_PT: 12,
  DECIMAL_SEP: ",",
  CALL_CODE_RULES: {
    netto:       ["equals",   "Phone"],
    mail:        ["equals",   "E-Mail"],
    chat:        ["equals",   "Chat"],
    selfservice: ["contains", "myServe"],
  },
  FILTER_BY_OPEN_GROUP: true,
  OPEN_GROUPS: [
    "EHDD Backoffice Support AUDI Germany",
    "EHDD Clearing Support AUDI Germany",
    "EHDD TRAINING Support AUDI Germany",
    "EHDD 36565 Service Desk AUDI Germany",
    "Service Desk AUDI Germany EHDD 365565 Parallelbetrieb",
  ],
  SELF_SERVICE_CATEGORY: "myServe",
  CHAT_CATEGORY: "HCL Chats",
  SC_VOLUME_CATEGORY: "Audi",
  SLIDE_W_IN: 13.333,
  MARGIN_IN: 0.3,
};
const WEEKDAYS_DE = ["Montag", "Dienstag", "Mittwoch", "Donnerstag",
                     "Freitag", "Samstag", "Sonntag"];
const MONTHS = {jan: 1, feb: 2, mar: 3, "mär": 3, mrz: 3, apr: 4, may: 5, mai: 5,
                jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, okt: 10, nov: 11,
                dec: 12, dez: 12};

class ReportError extends Error {}

// ------------------------------------------------------------------------- //
// Small helpers
// ------------------------------------------------------------------------- //
const pad2 = n => String(n).padStart(2, "0");
// A calendar day without time zone trouble: {y, m, d}
const day = (y, m, d) => ({y, m, d});
const dayKey = t => `${t.y}-${pad2(t.m)}-${pad2(t.d)}`;
const sameDay = (a, b) => a && b && a.y === b.y && a.m === b.m && a.d === b.d;
const fmtDots = t => `${pad2(t.d)}.${pad2(t.m)}.${t.y}`;        // 16.12.2026
const fmtSlash = t => `${pad2(t.d)}/${pad2(t.m)}/${t.y}`;       // 16/12/2026
const fmtDash = t => `${pad2(t.d)}-${pad2(t.m)}-${t.y}`;        // 16-12-2026
function weekdayDe(t) {      // Monday = 0, as Python's date.weekday()
  const js = new Date(Date.UTC(t.y, t.m - 1, t.d)).getUTCDay();   // Sunday = 0
  return WEEKDAYS_DE[(js + 6) % 7];
}
function validDay(y, m, d) {
  const x = new Date(Date.UTC(y, m - 1, d));
  return x.getUTCFullYear() === y && x.getUTCMonth() === m - 1 && x.getUTCDate() === d;
}
const norm = s => String(s).replace(/\s+/g, " ").trim().toLowerCase();

function pct(num, den) { return den ? 100.0 * num / den : 0.0; }

// Round half-up on the decimal text of the number, like Python's
// Decimal(str(value)).quantize(..., ROUND_HALF_UP): 98.505 -> 98.51
function roundPctText(value, places = CFG.KSL_DECIMALS) {
  let s = String(value);
  if (/e/i.test(s)) s = value.toFixed(12);
  const neg = s.startsWith("-");
  if (neg) s = s.slice(1);
  let [ip, fp = ""] = s.split(".");
  fp = fp.padEnd(places + 1, "0");
  let digits = (ip + fp.slice(0, places)).split("").map(Number);
  if (Number(fp[places]) >= 5) {
    let i = digits.length - 1;
    while (i >= 0) {
      if (digits[i] === 9) { digits[i] = 0; i--; } else { digits[i]++; break; }
    }
    if (i < 0) digits.unshift(1);
  }
  const all = digits.join("");
  const intLen = all.length - places;
  const out = places ? `${all.slice(0, intLen) || "0"}.${all.slice(intLen)}` : all;
  return (neg ? "-" : "") + out.replace(/^0+(?=\d)/, "");
}
const roundPct = v => Number(roundPctText(v));
const fmtPct = v => roundPctText(v).replace(".", CFG.DECIMAL_SEP) + " %";

// A typed percentage: 98,50 / 98.5 / 98,5 %  (0 to 100)
function parsePercent(text) {
  const t = String(text ?? "").replace("%", "").replace(",", ".").trim();
  if (t === "" || !/^[+-]?(\d+\.?\d*|\.\d+)$/.test(t)) return null;
  const n = Number(t);
  return n >= 0 && n <= 100 ? n : null;
}

// ------------------------------------------------------------------------- //
// Reading the data files
// ------------------------------------------------------------------------- //
function decodeText(buf) {
  let text = new TextDecoder("utf-8", {fatal: false}).decode(buf);
  if (text.includes("\uFFFD")) text = new TextDecoder("windows-1252").decode(buf);
  return text.replace(/^\uFEFF/, "");
}

function parseCsv(text) {
  const rows = [];
  let row = [], cell = "", q = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (q) {
      if (c === '"') {
        if (text[i + 1] === '"') { cell += '"'; i++; } else q = false;
      } else cell += c;
    } else if (c === '"') q = true;
    else if (c === ",") { row.push(cell); cell = ""; }
    else if (c === "\n" || c === "\r") {
      if (c === "\r" && text[i + 1] === "\n") i++;
      row.push(cell); rows.push(row); row = []; cell = "";
    } else cell += c;
  }
  if (cell !== "" || row.length) { row.push(cell); rows.push(row); }
  return rows.filter(r => r.some(v => v.trim() !== ""));
}

// pandas to_numeric(errors="coerce").fillna(0)
function num(v) {
  if (v == null) return 0;
  const t = String(v).trim();
  if (t === "") return 0;
  const n = Number(t);
  return Number.isFinite(n) ? n : 0;
}

function loadQmetrics(file) {
  const rows = parseCsv(decodeText(file.data));
  if (!rows.length) throw new ReportError(`${file.name} is empty.`);
  const header = rows[0].map(c => c.trim().replace(/\*+$/, "").trim());
  const body = rows.slice(1);
  const col = name => header.indexOf(name);
  for (const name of ["Offer", "Answer", "Handled In SLA"]) {
    if (col(name) < 0) throw new ReportError(
      `${file.name} has no "${name}" column – is this the QMetrics export?`);
  }
  const total = name => body.reduce((s, r) => s + num(r[col(name)]), 0);
  const offer = total("Offer"), answer = total("Answer"), inSla = total("Handled In SLA");
  const starts = col("Interval Start") >= 0
    ? body.map(r => (r[col("Interval Start")] ?? "").trim()).filter(Boolean) : [];
  return {
    starts,
    figures: {offer: Math.trunc(offer), answer: Math.trunc(answer),
              handled_in_sla: Math.trunc(inSla), ksl2: pct(inSla, answer)},
  };
}

// "11/30/26 12:00 AM" (Genesys, month first)
function parseUsInterval(s) {
  const m = /^(\d{1,2})\/(\d{1,2})\/(\d{2})\s+(\d{1,2}):(\d{2})\s*([AaPp][Mm])$/.exec(s);
  if (!m) return null;
  const mo = +m[1], d = +m[2], y = 2000 + +m[3], h = +m[4];
  if (h < 1 || h > 12 || +m[5] > 59 || !validDay(y, mo, d)) return null;
  return day(y, mo, d);
}
// Other export settings: ISO or "30.11.2026"
function parseLooseDate(s) {
  let m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(s);
  if (m && validDay(+m[1], +m[2], +m[3])) return day(+m[1], +m[2], +m[3]);
  m = /^(\d{1,2})\.(\d{1,2})\.(\d{2,4})/.exec(s);
  if (m) {
    const y = +m[3] < 100 ? 2000 + +m[3] : +m[3];
    if (validDay(y, +m[2], +m[1])) return day(y, +m[2], +m[1]);
  }
  m = /^(\d{1,2})\/(\d{1,2})\/(\d{2,4})/.exec(s);          // month first
  if (m) {
    const y = +m[3] < 100 ? 2000 + +m[3] : +m[3];
    if (validDay(y, +m[1], +m[2])) return day(y, +m[1], +m[2]);
  }
  return null;
}

function dateFromName(name) {
  const stem = name.replace(/\.[^.]+$/, "");
  let m = /(\d{1,2})[\s._-]?([A-Za-zä]{3})[a-z]*[\s._-]?(\d{2,4})/.exec(stem);
  if (m && MONTHS[m[2].toLowerCase()]) {
    const y = +m[3] < 100 ? 2000 + +m[3] : +m[3];
    if (validDay(y, MONTHS[m[2].toLowerCase()], +m[1]))
      return day(y, MONTHS[m[2].toLowerCase()], +m[1]);
  }
  m = /(\d{1,2})[.\-_](\d{1,2})[.\-_](\d{2,4})/.exec(stem);
  if (m) {
    const y = +m[3] < 100 ? 2000 + +m[3] : +m[3];
    if (validDay(y, +m[2], +m[1])) return day(y, +m[2], +m[1]);
  }
  return null;
}

function reportDate(qmFile, starts, notes) {
  let days = starts.map(parseUsInterval);
  if (days.every(d => d === null)) days = starts.map(parseLooseDate);
  const counts = new Map();
  for (const d of days) if (d) {
    const k = dayKey(d);
    counts.set(k, {d, n: (counts.get(k)?.n || 0) + 1});
  }
  if (counts.size) {
    const sorted = [...counts.values()].sort((a, b) => b.n - a.n);
    if (sorted.length > 1) notes.push("Interval Start holds several dates: " +
      sorted.map(x => `${fmtDots(x.d)} (${x.n})`).join(", ") +
      `; using ${fmtDots(sorted[0].d)}.`);
    return sorted[0].d;
  }
  const fb = dateFromName(qmFile.name);
  if (!fb) throw new ReportError("Could not read the report date from the QMetrics " +
    "'Interval Start' column or the file name.");
  notes.push("'Interval Start' not readable; date taken from the file name.");
  return fb;
}

// Excel cell -> calendar day (+ minutes). Numbers are Excel serial dates.
function excelSerialParts(serial, date1904) {
  let secs = Math.round(serial * 86400);
  let days = Math.floor(secs / 86400);
  secs -= days * 86400;
  const base = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30);
  const x = new Date(base + days * 86400000);
  return {t: day(x.getUTCFullYear(), x.getUTCMonth() + 1, x.getUTCDate()),
          h: Math.floor(secs / 3600), mi: Math.floor(secs % 3600 / 60)};
}
// Text dates in the ticket export: day first (pandas dayfirst=True)
function parseTextDateTime(s, dayFirst) {
  s = String(s).trim();
  let m = /^(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T](\d{1,2}):(\d{2}))?/.exec(s);
  let y, mo, d, h = 0, mi = 0;
  if (m) { y = +m[1]; mo = +m[2]; d = +m[3]; h = +(m[4] || 0); mi = +(m[5] || 0); }
  else {
    m = /^(\d{1,2})[./-](\d{1,2})[./-](\d{2,4})(?:,?\s+(\d{1,2}):(\d{2})(?::\d{2})?\s*([AaPp][Mm])?)?/.exec(s);
    if (!m) return null;
    const a = +m[1], b = +m[2];
    y = +m[3] < 100 ? 2000 + +m[3] : +m[3];
    const sep = s[m[1].length];
    const dFirst = sep === "." ? true : dayFirst;
    [d, mo] = dFirst ? [a, b] : [b, a];
    if (!validDay(y, mo, d)) [d, mo] = [mo, d];     // 12/31/2026 with day first
    h = +(m[4] || 0); mi = +(m[5] || 0);
    if (m[6]) { h = h % 12 + (/p/i.test(m[6]) ? 12 : 0); }
  }
  if (!validDay(y, mo, d)) return null;
  return {t: day(y, mo, d), h, mi};
}
function cellDateTime(v, date1904, dayFirst) {
  if (v == null || v === "") return null;
  if (typeof v === "number") return excelSerialParts(v, date1904);
  if (v instanceof Date) return {t: day(v.getFullYear(), v.getMonth() + 1, v.getDate()),
                                 h: v.getHours(), mi: v.getMinutes()};
  return parseTextDateTime(v, dayFirst);
}

// ---- Minimal .xlsx reader (an .xlsx is a ZIP of XML parts) ----
// Reads cell values only: shared / inline strings, numbers (dates stay Excel
// serial numbers), booleans, cached formula results. No macros, no external
// links, nothing is executed.
const XNS = "*";
const xByTag = (el, local) => Array.from(el.getElementsByTagNameNS(XNS, local));
const xKid = (el, local) => Array.from(el.children).find(e => e.localName === local) || null;
function xParse(text, what) {
  const doc = new DOMParser().parseFromString(text, "application/xml");
  if (doc.getElementsByTagName("parsererror").length) throw new Error(`broken XML in ${what}`);
  return doc;
}
function colIndex(ref) {                    // "AB12" -> 27
  let n = 0;
  for (const ch of ref) {
    const c = ch.charCodeAt(0);
    if (c < 65 || c > 90) break;
    n = n * 26 + (c - 64);
  }
  return n - 1;
}
// Text of a shared/inline string: all <t> except phonetic runs (<rPh>)
function stringItem(si) {
  const inPhonetic = t => {
    for (let e = t.parentElement; e && e !== si; e = e.parentElement) if (e.localName === "rPh") return true;
    return false;
  };
  return xByTag(si, "t").filter(t => !inPhonetic(t)).map(t => t.textContent).join("");
}

async function readWorkbook(file) {
  try {
    const zip = await JSZip.loadAsync(file.data);
    const text = async path => {
      const f = zip.file(path);
      return f ? f.async("string") : null;
    };
    const wbText = await text("xl/workbook.xml");
    if (!wbText) throw new Error("no xl/workbook.xml");
    const wbDoc = xParse(wbText, "workbook");
    const pr = xByTag(wbDoc, "workbookPr")[0];
    const date1904 = !!pr && ["1", "true"].includes(pr.getAttribute("date1904"));

    const rels = {};
    const relText = await text("xl/_rels/workbook.xml.rels");
    if (relText) for (const r of xByTag(xParse(relText, "workbook rels"), "Relationship")) {
      const t = r.getAttribute("Target");
      rels[r.getAttribute("Id")] = t.startsWith("/") ? t.slice(1) : "xl/" + t.replace(/^\.\//, "");
    }
    const shared = [];
    const ssText = await text("xl/sharedStrings.xml");
    if (ssText) for (const si of xByTag(xParse(ssText, "shared strings"), "si")) shared.push(stringItem(si));

    const sheets = [];
    for (const sh of xByTag(wbDoc, "sheet")) {
      const rid = Array.from(sh.attributes).find(a => a.localName === "id" && a.prefix)?.value;
      const path = rels[rid];
      const xml = path && await text(path);
      if (!xml) continue;                                   // chart sheet etc.
      sheets.push({name: sh.getAttribute("name"), rows: sheetRowsFrom(xParse(xml, path), shared)});
    }
    return {date1904, sheets};
  } catch (e) {
    throw new ReportError(`${file.name} could not be read as an Excel (.xlsx) file (${e.message}).`);
  }
}

// Rows as arrays, row 1 = index 0; empty cells are null
function sheetRowsFrom(doc, shared) {
  const rows = [];
  let nextRow = 0;
  for (const row of xByTag(doc, "row")) {
    const rAttr = row.getAttribute("r");
    const ri = rAttr ? +rAttr - 1 : nextRow;
    nextRow = ri + 1;
    const cells = [];
    let nextCol = 0;
    for (const c of Array.from(row.children).filter(e => e.localName === "c")) {
      const ref = c.getAttribute("r");
      const ci = ref ? colIndex(ref) : nextCol;
      nextCol = ci + 1;
      const t = c.getAttribute("t") || "n";
      const v = xKid(c, "v");
      let val = null;
      if (t === "inlineStr") { const is = xKid(c, "is"); val = is ? stringItem(is) : ""; }
      else if (v) {
        const raw = v.textContent;
        if (t === "s") val = shared[+raw] ?? "";
        else if (t === "b") val = raw === "1";
        else if (t === "str" || t === "e" || t === "d") val = raw;
        else { const n = Number(raw); val = Number.isFinite(n) ? n : raw; }
      }
      cells[ci] = val;
    }
    for (let i = 0; i < cells.length; i++) if (cells[i] === undefined) cells[i] = null;
    rows[ri] = cells;
  }
  for (let i = 0; i < rows.length; i++) if (!rows[i]) rows[i] = [];
  return rows;
}

// ---- Minimal .xlsx writer for the chart data behind each chart ----
const xEsc = s => String(s).replace(/[&<>"]/g, c => ({"&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;"}[c]));
async function chartWorkbook(rows) {
  const ref = (r, c) => String.fromCharCode(65 + c) + (r + 1);
  const sheetRows = rows.map((row, r) => `<row r="${r + 1}">` + row.map((v, c) => {
    if (v == null) return "";
    if (typeof v === "number") return `<c r="${ref(r, c)}"><v>${v}</v></c>`;
    return `<c r="${ref(r, c)}" t="inlineStr"><is><t>${xEsc(v)}</t></is></c>`;
  }).join("") + "</row>").join("");
  const X = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  const zip = new JSZip();
  const put = (p, t) => zip.file(p, X + t, {createFolders: false});
  put("[Content_Types].xml",
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
    '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
    '</Types>');
  put("_rels/.rels",
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
    '</Relationships>');
  put("xl/workbook.xml",
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>');
  put("xl/_rels/workbook.xml.rels",
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
    '</Relationships>');
  put("xl/styles.xml",
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts>' +
    '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>' +
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
    '</styleSheet>');
  put("xl/worksheets/sheet1.xml",
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    `<dimension ref="A1:B${rows.length}"/><sheetData>${sheetRows}</sheetData></worksheet>`);
  return zip.generateAsync({type: "uint8array", compression: "DEFLATE"});
}

// Position of the first column whose header starts with `wanted`
function column(header, wanted) {
  for (let i = 0; i < header.length; i++)
    if (norm(header[i] ?? "nan").startsWith(wanted)) return i;
  return null;
}

function codeMatches(code, [how, text]) {
  if (how === "equals") return code.toLowerCase() === text.toLowerCase();
  if (how === "contains") return code.toLowerCase().includes(text.toLowerCase());
  throw new Error(`Unknown Call Code rule ${how}`);
}

async function loadTickets(file, rdate, notes) {
  const wb = await readWorkbook(file), d1904 = wb.date1904;
  const groups = new Set(CFG.OPEN_GROUPS.map(norm));
  const needed = ["open time", "call code"].concat(CFG.FILTER_BY_OPEN_GROUP ? ["open group"] : []);
  const keys = Object.keys(CFG.CALL_CODE_RULES);
  const result = Object.fromEntries(keys.map(k => [k, 0]));
  result.per_sheet = {};
  let used = 0;
  for (const {name, rows: raw} of wb.sheets) {
    let hr = null;
    for (let i = 0; i < Math.min(25, raw.length); i++) {
      if (needed.every(k => column(raw[i] || [], k) !== null)) { hr = i; break; }
    }
    if (hr === null) { notes.push(`Sheet '${name}' skipped: no Open Time / Call Code header.`); continue; }
    const cols = Object.fromEntries(needed.map(k => [k, column(raw[hr], k)]));
    const counts = Object.fromEntries(keys.map(k => [k, 0]));
    for (const row of raw.slice(hr + 1)) {
      if (!row || row.every(v => v == null || v === "")) continue;
      const opened = cellDateTime(row[cols["open time"]], d1904, true);
      if (!opened || !sameDay(opened.t, rdate)) continue;
      if (CFG.FILTER_BY_OPEN_GROUP && !groups.has(norm(row[cols["open group"]] ?? "nan"))) continue;
      const code = String(row[cols["call code"]] ?? "").trim();
      for (const k of keys) if (codeMatches(code, CFG.CALL_CODE_RULES[k])) counts[k]++;
    }
    for (const k of keys) result[k] += counts[k];
    result.per_sheet[name] = counts;
    used++;
  }
  if (!used) throw new ReportError(`No sheet with 'Open Time' and 'Call Code' columns found in ${file.name} – is this the IM Raw Data Report?`);
  return result;
}

async function loadComplaints(file, rdate) {
  const wb = await readWorkbook(file), d1904 = wb.date1904;
  const wanted = {"complaint ticket": "ticket", "opened at": "opened",
                  "responsible group": "group", "complaint status": "status"};
  for (const {rows: raw} of wb.sheets) {
    for (let i = 0; i < Math.min(25, raw.length); i++) {
      const header = (raw[i] || []).map(v => norm(v ?? "nan"));
      if (!Object.keys(wanted).every(k => header.includes(k))) continue;
      const cols = {};
      for (const [k, v] of Object.entries(wanted)) cols[v] = header.indexOf(k);
      const text = (row, key) => {
        const v = row[cols[key]];
        return v == null ? "" : String(v).trim();
      };
      const out = [];
      for (const row of raw.slice(i + 1)) {
        if (!row) continue;
        const o = cellDateTime(row[cols.opened], d1904, false);
        if (!o || !sameDay(o.t, rdate)) continue;
        out.push({sort: o.h * 60 + o.mi,
                  values: [text(row, "ticket"),
                           `${o.t.y}-${pad2(o.t.m)}-${pad2(o.t.d)} ${pad2(o.h)}:${pad2(o.mi)}`,
                           text(row, "group"), text(row, "status")]});
      }
      return out.sort((a, b) => a.sort - b.sort).map(x => x.values);
    }
  }
  throw new ReportError(`No sheet in ${file.name} has the columns Complaint Ticket, ` +
                        "Opened At, Responsible Group and Complaint Status.");
}

// ------------------------------------------------------------------------- //
// OOXML helpers
// ------------------------------------------------------------------------- //
const NS = {
  p: "http://schemas.openxmlformats.org/presentationml/2006/main",
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  c: "http://schemas.openxmlformats.org/drawingml/2006/chart",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  pr: "http://schemas.openxmlformats.org/package/2006/relationships",
  ct: "http://schemas.openxmlformats.org/package/2006/content-types",
};
const EMU_PER_IN = 914400;
const inches = x => Math.trunc(x * EMU_PER_IN);

const kids = (el, ns, local) => Array.from(el.children).filter(
  e => e.namespaceURI === NS[ns] && e.localName === local);
const kid = (el, ns, local) => kids(el, ns, local)[0] || null;
const all = (el, ns, local) => Array.from(el.getElementsByTagNameNS(NS[ns], local));
const first = (el, ns, local) => el.getElementsByTagNameNS(NS[ns], local)[0] || null;
function mk(doc, ns, local, attrs = {}) {
  const e = doc.createElementNS(NS[ns], `${ns}:${local}`);
  for (const [k, v] of Object.entries(attrs)) e.setAttribute(k, v);
  return e;
}
function addFirst(parent, child) { parent.insertBefore(child, parent.firstChild); return child; }

class Pkg {
  constructor(zip) { this.zip = zip; this.docs = new Map(); }
  static async open(buf) { return new Pkg(await JSZip.loadAsync(buf)); }
  has(path) { return !!this.zip.file(path); }
  async xml(path) {
    if (!this.docs.has(path)) {
      const f = this.zip.file(path);
      if (!f) throw new ReportError(`The template has no part ${path}.`);
      this.docs.set(path, new DOMParser().parseFromString(await f.async("string"), "application/xml"));
    }
    return this.docs.get(path);
  }
  newXml(path, text) {
    this.docs.set(path, new DOMParser().parseFromString(text, "application/xml"));
  }
  async bytes(path) { return this.zip.file(path).async("uint8array"); }
  putBytes(path, data) { this.zip.file(path, data, {createFolders: false}); }
  async save() {
    const ser = new XMLSerializer();
    for (const [path, doc] of this.docs) {
      let text = ser.serializeToString(doc);
      if (!text.startsWith("<?xml"))
        text = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + text;
      this.zip.file(path, text, {createFolders: false});
    }
    return this.zip.generateAsync({
      type: "blob", compression: "DEFLATE",
      mimeType: "application/vnd.openxmlformats-officedocument.presentationml.presentation"});
  }
  // Relationships of a part: {id: absolute target path}
  relsPath(part) { const i = part.lastIndexOf("/"); return `${part.slice(0, i)}/_rels/${part.slice(i + 1)}.rels`; }
  async rels(part) {
    const doc = await this.xml(this.relsPath(part));
    const out = {};
    for (const r of kids(doc.documentElement, "pr", "Relationship")) {
      out[r.getAttribute("Id")] = {el: r, type: r.getAttribute("Type"),
                                   target: resolvePath(part, r.getAttribute("Target"))};
    }
    return out;
  }
}
function resolvePath(base, target) {
  if (target.startsWith("/")) return target.slice(1);
  const parts = base.split("/").slice(0, -1);
  for (const s of target.split("/")) {
    if (s === "..") parts.pop(); else if (s !== ".") parts.push(s);
  }
  return parts.join("/");
}

// A slide with its shapes by name
class Slide {
  constructor(pkg, path, doc, rels) { Object.assign(this, {pkg, path, doc, rels}); }
  static async load(pkg, path) { return new Slide(pkg, path, await pkg.xml(path), await pkg.rels(path)); }
  get spTree() { return first(this.doc, "p", "spTree"); }
  shapes() { return Array.from(this.spTree.children).filter(e => first(e, "p", "cNvPr")); }
  shape(name) {
    const el = this.shapes().find(e => first(e, "p", "cNvPr").getAttribute("name") === name);
    if (!el) throw new ReportError(`Shape '${name}' not found in ${this.path} – is this the right template?`);
    return new Shape(this, el);
  }
  nextShapeId() {
    return Math.max(0, ...all(this.spTree, "p", "cNvPr").map(e => +e.getAttribute("id") || 0)) + 1;
  }
  append(el) {
    const ext = kid(this.spTree, "p", "extLst");
    this.spTree.insertBefore(el, ext);
  }
  async chartPath(shape) {
    const c = first(shape.el, "c", "chart");
    return this.rels[c.getAttributeNS(NS.r, "id")].target;
  }
}

class Shape {
  constructor(slide, el) { this.slide = slide; this.el = el; this.doc = slide.doc; }
  xfrm(create = true) {
    let x = kid(this.el, "p", "xfrm");                                   // graphicFrame
    if (x) return x;
    const spPr = kid(this.el, "p", "spPr");
    x = spPr && kid(spPr, "a", "xfrm");
    if (!x && create && spPr) {
      x = addFirst(spPr, mk(this.doc, "a", "xfrm"));
    }
    return x;
  }
  part(name, attrs) {
    const x = this.xfrm();
    let e = kid(x, "a", name);
    if (!e) {
      e = mk(this.doc, "a", name, attrs);
      if (name === "off") addFirst(x, e); else x.appendChild(e);
    }
    return e;
  }
  get left() { return +this.part("off", {x: 0, y: 0}).getAttribute("x"); }
  get top() { return +this.part("off", {x: 0, y: 0}).getAttribute("y"); }
  get width() { return +this.part("ext", {cx: 0, cy: 0}).getAttribute("cx"); }
  get height() { return +this.part("ext", {cx: 0, cy: 0}).getAttribute("cy"); }
  set left(v) { this.part("off", {x: 0, y: 0}).setAttribute("x", String(Math.trunc(v))); }
  set top(v) { this.part("off", {x: 0, y: 0}).setAttribute("y", String(Math.trunc(v))); }
  set width(v) { this.part("ext", {cx: 0, cy: 0}).setAttribute("cx", String(Math.trunc(v))); }
  set height(v) { this.part("ext", {cx: 0, cy: 0}).setAttribute("cy", String(Math.trunc(v))); }
  place({x, y, w, h}) {
    if (x != null) this.left = inches(x);
    if (y != null) this.top = inches(y);
    if (w != null) this.width = inches(w);
    if (h != null) this.height = inches(h);
  }
  centerX(cx) { this.left = Math.trunc(inches(cx) - this.width / 2); }
  paragraphs() { const tb = kid(this.el, "p", "txBody"); return tb ? kids(tb, "a", "p") : []; }
  runs() { return this.paragraphs().flatMap(p => kids(p, "a", "r")); }
  get name() { return first(this.el, "p", "cNvPr").getAttribute("name"); }
}

function runText(r, text) {
  let t = kid(r, "a", "t");
  if (!t) { t = mk(r.ownerDocument, "a", "t"); r.appendChild(t); }
  t.textContent = text;
}
const getRunText = r => (kid(r, "a", "t") || {}).textContent || "";
function setSingleText(runs, text) {
  if (!runs.length) throw new ReportError("Text box without text runs in the template.");
  runText(runs[0], text);
  for (const r of runs.slice(1)) runText(r, "");
}
function runRPr(r) {
  let rpr = kid(r, "a", "rPr");
  if (!rpr) rpr = addFirst(r, mk(r.ownerDocument, "a", "rPr", {lang: "de-DE"}));
  return rpr;
}
function paraPPr(p) {
  let ppr = kid(p, "a", "pPr");
  if (!ppr) ppr = addFirst(p, mk(p.ownerDocument, "a", "pPr"));
  return ppr;
}

// ------------------------------------------------------------------------- //
// Charts
// ------------------------------------------------------------------------- //
function colLetterRef(col, r1, r2) { return `Sheet1!$${col}$${r1}:$${col}$${r2}`; }

async function writeChartData(pkg, chartPath, seriesName, categories, values) {
  const doc = await pkg.xml(chartPath);
  const ser = first(doc, "c", "ser");
  const n = categories.length;

  // Series name
  const tx = kid(ser, "c", "tx");
  if (tx) {
    while (tx.firstChild) tx.removeChild(tx.firstChild);
    const sr = tx.appendChild(mk(doc, "c", "strRef"));
    sr.appendChild(mk(doc, "c", "f")).textContent = "Sheet1!$B$1";
    const sc = sr.appendChild(mk(doc, "c", "strCache"));
    sc.appendChild(mk(doc, "c", "ptCount", {val: 1}));
    const pt = sc.appendChild(mk(doc, "c", "pt", {idx: 0}));
    pt.appendChild(mk(doc, "c", "v")).textContent = seriesName;
  }
  // Categories
  const cat = kid(ser, "c", "cat");
  while (cat.firstChild) cat.removeChild(cat.firstChild);
  const sr = cat.appendChild(mk(doc, "c", "strRef"));
  sr.appendChild(mk(doc, "c", "f")).textContent = colLetterRef("A", 2, n + 1);
  const sc = sr.appendChild(mk(doc, "c", "strCache"));
  sc.appendChild(mk(doc, "c", "ptCount", {val: n}));
  categories.forEach((c, i) => {
    const pt = sc.appendChild(mk(doc, "c", "pt", {idx: i}));
    pt.appendChild(mk(doc, "c", "v")).textContent = c;
  });
  // Values
  const val = kid(ser, "c", "val");
  while (val.firstChild) val.removeChild(val.firstChild);
  const nr = val.appendChild(mk(doc, "c", "numRef"));
  nr.appendChild(mk(doc, "c", "f")).textContent = colLetterRef("B", 2, n + 1);
  const nc = nr.appendChild(mk(doc, "c", "numCache"));
  nc.appendChild(mk(doc, "c", "formatCode")).textContent = "General";
  nc.appendChild(mk(doc, "c", "ptCount", {val: n}));
  values.forEach((v, i) => {
    const pt = nc.appendChild(mk(doc, "c", "pt", {idx: i}));
    pt.appendChild(mk(doc, "c", "v")).textContent = String(v);
  });

  // Embedded workbook (what "Edit Data" in PowerPoint opens)
  const rels = await pkg.rels(chartPath);
  const ext = first(doc, "c", "externalData");
  const wbPath = ext && rels[ext.getAttributeNS(NS.r, "id")]?.target;
  if (wbPath) {
    pkg.putBytes(wbPath, await chartWorkbook([[null, seriesName], ...categories.map((c, i) => [c, values[i]])]));
  }
  return doc;
}

async function replaceBar(pkg, chartPath, categories, values, labelPt, axisMax) {
  const doc = await writeChartData(pkg, chartPath, "Volumen", categories, values);
  // One value-axis maximum for all bars on the slide
  const valAx = first(doc, "c", "valAx");
  const scaling = kid(valAx, "c", "scaling");
  let mx = kid(scaling, "c", "max");
  if (!mx) {
    mx = mk(doc, "c", "max");
    scaling.insertBefore(mx, kid(scaling, "c", "min"));
  }
  mx.setAttribute("val", String(axisMax));
  // Same plot geometry and category-label size for every bar chart
  const plotArea = first(doc, "c", "plotArea");
  const layout = plotArea && kid(plotArea, "c", "layout");
  if (layout) while (layout.firstChild) layout.removeChild(layout.firstChild);
  for (const catAx of all(doc, "c", "catAx"))
    for (const rpr of all(catAx, "a", "defRPr")) rpr.setAttribute("sz", String(Math.trunc(labelPt * 100)));
}

const r2 = x => Math.round(x * 100) / 100;
async function replaceGauge(pkg, chartPath, percent) {
  const p = r2(Math.max(0, Math.min(100, percent)));
  let cats, vals;
  if (p >= 50) {
    cats = ["Ist rechts", "Rest", "Ausgeblendet", "Ist links"];
    vals = [r2(p - 50), r2(100 - p), 100, 50];
  } else {
    cats = ["Ist rechts", "Rest", "Ausgeblendet", "Ist links", "Rest links"];
    vals = [0, 50, 100, p, r2(50 - p)];
  }
  const doc = await writeChartData(pkg, chartPath, "KSL", cats, vals);
  const ser = first(doc, "c", "ser");
  const dpts = kids(ser, "c", "dPt");
  if (p < 50 && dpts.length === 4) {
    const grey = dpts[1].cloneNode(true);          // same look as "Rest"
    kid(grey, "c", "idx").setAttribute("val", "4");
    const ext = kid(grey, "c", "extLst");
    if (ext) grey.removeChild(ext);
    dpts[3].after(grey);
  }
}

function sharedAxisMax(columns) {
  const top = Math.max(0, ...columns.flatMap(c => c[3]));
  return (top > 0 ? top : 1) * CFG.BAR_HEADROOM;
}

// ------------------------------------------------------------------------- //
// Cloning (the Chat column is a copy of the Mail column)
// ------------------------------------------------------------------------- //
function cloneLabel(slide, src, name, text) {
  const el = src.el.cloneNode(true);
  const cnv = first(el, "p", "cNvPr");
  cnv.setAttribute("id", String(slide.nextShapeId()));
  cnv.setAttribute("name", name);
  slide.append(el);
  const sh = new Shape(slide, el);
  setSingleText(sh.runs(), text);
  return sh;
}

function nextFree(pkg, pattern, start = 1) {
  for (let i = start; ; i++) if (!pkg.has(pattern(i))) return i;
}

async function cloneChart(slide, src, name) {
  const pkg = slide.pkg;
  const srcPath = await slide.chartPath(src);
  const n = nextFree(pkg, i => `ppt/charts/chart${i}.xml`);
  const newPath = `ppt/charts/chart${n}.xml`;
  const w = nextFree(pkg, i => `ppt/embeddings/Microsoft_Excel_Sheet${i}.xlsx`);
  const wbPath = `ppt/embeddings/Microsoft_Excel_Sheet${w}.xlsx`;

  // Chart part: a copy of the source chart, its own workbook
  const srcDoc = await pkg.xml(srcPath);
  const text = new XMLSerializer().serializeToString(srcDoc);
  pkg.putBytes(newPath, text);                 // reserve the name
  pkg.newXml(newPath, text);
  pkg.putBytes(wbPath, await pkg.bytes((await pkg.rels(srcPath))[
    first(srcDoc, "c", "externalData").getAttributeNS(NS.r, "id")].target));
  const doc = await pkg.xml(newPath);
  const ext = first(doc, "c", "externalData");
  ext.setAttributeNS(NS.r, "r:id", "rId1");
  pkg.newXml(pkg.relsPath(newPath),
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<Relationships xmlns="${NS.pr}"><Relationship Id="rId1" ` +
    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" ' +
    `Target="../embeddings/Microsoft_Excel_Sheet${w}.xlsx"/></Relationships>`);
  pkg.putBytes(pkg.relsPath(newPath), "");     // reserve the name

  // Content types
  const ct = await pkg.xml("[Content_Types].xml");
  const root = ct.documentElement;
  const o = ct.createElementNS(NS.ct, "Override");
  o.setAttribute("PartName", "/" + newPath);
  o.setAttribute("ContentType", "application/vnd.openxmlformats-officedocument.drawingml.chart+xml");
  root.appendChild(o);
  if (!kids(root, "ct", "Default").some(d => d.getAttribute("Extension").toLowerCase() === "xlsx")) {
    const d = ct.createElementNS(NS.ct, "Default");
    d.setAttribute("Extension", "xlsx");
    d.setAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
    root.insertBefore(d, root.firstChild);
  }

  // Slide relationship
  const relsDoc = await pkg.xml(pkg.relsPath(slide.path));
  const ids = kids(relsDoc.documentElement, "pr", "Relationship")
    .map(r => +(/^rId(\d+)$/.exec(r.getAttribute("Id")) || [0, 0])[1]);
  const rid = `rId${Math.max(0, ...ids) + 1}`;
  const rel = relsDoc.createElementNS(NS.pr, "Relationship");
  rel.setAttribute("Id", rid);
  rel.setAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart");
  rel.setAttribute("Target", `../charts/chart${n}.xml`);
  relsDoc.documentElement.appendChild(rel);
  slide.rels[rid] = {el: rel, type: rel.getAttribute("Type"), target: newPath};

  // Graphic frame on the slide
  const el = src.el.cloneNode(true);
  const cnv = first(el, "p", "cNvPr");
  cnv.setAttribute("id", String(slide.nextShapeId()));
  cnv.setAttribute("name", name);
  first(el, "c", "chart").setAttributeNS(NS.r, "r:id", rid);
  slide.append(el);
  return new Shape(slide, el);
}

// ------------------------------------------------------------------------- //
// Tables
// ------------------------------------------------------------------------- //
function tableOf(shape) { return first(shape.el, "a", "tbl"); }
function setTableWidth(shape, widthIn) {
  const cols = kids(kid(tableOf(shape), "a", "tblGrid"), "a", "gridCol");
  const widths = cols.map(c => +c.getAttribute("w"));
  const total = widths.reduce((a, b) => a + b, 0);
  const target = inches(widthIn);
  let acc = 0;
  cols.forEach((c, i) => {
    const w = i === cols.length - 1 ? target - acc : Math.trunc(widths[i] * target / total);
    c.setAttribute("w", String(w));
    acc += w;
  });
  shape.width = target;
}
function tableRows(shape) { return kids(tableOf(shape), "a", "tr"); }
function cellRuns(tc) {
  const tb = kid(tc, "a", "txBody");
  return kids(tb, "a", "p").flatMap(p => kids(p, "a", "r"));
}
function setCellFill(tc, hex) {
  const doc = tc.ownerDocument;
  let tcPr = kid(tc, "a", "tcPr");
  if (!tcPr) tcPr = tc.appendChild(mk(doc, "a", "tcPr"));
  let fill = kid(tcPr, "a", "solidFill");
  if (!fill) {
    fill = mk(doc, "a", "solidFill");
    const after = ["noFill", "gradFill", "blipFill", "pattFill", "grpFill", "headers", "extLst"]
      .map(n => kid(tcPr, "a", n)).find(Boolean);
    for (const n of ["noFill", "gradFill", "blipFill", "pattFill", "grpFill"]) {
      const e = kid(tcPr, "a", n); if (e) tcPr.removeChild(e);
    }
    tcPr.insertBefore(fill, after && after.parentNode ? after : null);
  }
  while (fill.firstChild) fill.removeChild(fill.firstChild);
  fill.appendChild(mk(doc, "a", "srgbClr", {val: hex}));
}
function kslFill(value, target) {
  if (value >= target) return CFG.OK_FILL;
  if (value >= CFG.WARN_LIMIT) return CFG.WARN_FILL;
  return CFG.NOK_FILL;
}

function fillComplaints(shape, complaints, notes) {
  const tbl = tableOf(shape);
  const rows = kids(tbl, "a", "tr");
  const headerTr = rows[0], bodyTr = rows[1];
  const runStyle = first(headerTr, "a", "rPr");
  for (let i = 0; i < complaints.length - 1; i++) tbl.appendChild(bodyTr.cloneNode(true));
  const body = kids(tbl, "a", "tr").slice(1);
  const freeIn = 7.20 - shape.top / EMU_PER_IN - +headerTr.getAttribute("h") / EMU_PER_IN;
  const rowIn = Math.min(0.42, Math.max(0.22, freeIn / Math.max(1, body.length)));
  body.forEach((tr, ri) => {
    const values = complaints[ri];
    if (!values) return;
    tr.setAttribute("h", String(inches(rowIn)));
    kids(tr, "a", "tc").forEach((tc, ci) => {
      if (ci >= values.length) return;
      const para = first(tc, "a", "p");
      for (const r of kids(para, "a", "r")) para.removeChild(r);
      const run = mk(tc.ownerDocument, "a", "r");
      if (runStyle) run.appendChild(runStyle.cloneNode(true));
      run.appendChild(mk(tc.ownerDocument, "a", "t")).textContent = values[ci];
      para.appendChild(run);
      const end = kid(para, "a", "endParaRPr");
      if (end) { para.removeChild(end); para.appendChild(end); }
    });
  });
  const total = +headerTr.getAttribute("h") + body.reduce((s, tr) => s + +tr.getAttribute("h"), 0);
  shape.height = total;
  if (shape.top / EMU_PER_IN + total / EMU_PER_IN > 7.25)
    notes.push(`${complaints.length} complaints – the Beschwerden table reaches the footer; check slide 3.`);
}

// ------------------------------------------------------------------------- //
// Slides
// ------------------------------------------------------------------------- //
function buildSlide1(slide, d) {
  for (const r of slide.shape("Text Placeholder 17").runs()) {
    const t = getRunText(r);
    if (t.includes("DD/MM/YYYY")) runText(r, t.split("DD/MM/YYYY").join(fmtSlash(d)));
  }
}

function headerCommon(slide, d) {
  const tb = slide.shape("TextBox 19");
  const runs = kids(tb.paragraphs()[0], "a", "r");
  runText(runs[runs.length - 1], `${weekdayDe(d)}, ${fmtDots(d)}`);
  const footer = slide.shape("Footer Placeholder 17");
  for (const r of kids(footer.paragraphs()[0], "a", "r"))
    runText(r, getRunText(r).replace(/\d{2}\.\d{2}\.\d{4}/g, fmtDots(d)));
  slide.shape("Title 4").place({x: CFG.MARGIN_IN, w: CFG.SLIDE_W_IN - 2 * CFG.MARGIN_IN});
  tb.place({x: CFG.MARGIN_IN});
}

async function buildSlide2(slide, d, k) {
  headerCommon(slide, d);
  const contentW = CFG.SLIDE_W_IN - 2 * CFG.MARGIN_IN;
  const pkg = slide.pkg;

  const gauges = [["TextBox 20", "Chart 21", "TextBox 22", "TextBox 23", k.ksl2],
                  ["TextBox 24", "Chart 25", "TextBox 26", "TextBox 27", k.ksl4]];
  for (let i = 0; i < gauges.length; i++) {
    const [lbl, ch, val, goal, value] = gauges[i];
    const cx = CFG.MARGIN_IN + contentW * (i === 0 ? 0.25 : 0.75);
    const [l, c, v, g] = [lbl, ch, val, goal].map(n => slide.shape(n));
    l.place({y: 1.36, w: 3.0, h: 0.3});
    c.place({y: 1.57, w: 2.08, h: 2.08});
    v.place({y: 2.31, w: 1.6, h: 0.3});
    g.place({y: 2.74, w: 2.0, h: 0.3});
    for (const s of [l, c, v, g]) s.centerX(cx);
    await replaceGauge(pkg, await slide.chartPath(c), value);
    setSingleText(v.runs(), fmtPct(value));
    for (const r of kids(v.paragraphs()[0], "a", "r"))
      runRPr(r).setAttribute("sz", String(CFG.GAUGE_VALUE_PT * 100));
  }

  cloneLabel(slide, slide.shape("TextBox 42"), "Chat Label", "Chat");
  await cloneChart(slide, slide.shape("Chart 43"), "Chat Chart");
  const gap = 0.3;
  const colW = (contentW - 4 * gap) / 5;
  const colX = [0, 1, 2, 3, 4].map(i => CFG.MARGIN_IN + i * (colW + gap));
  slide.shape("TextBox 36").place({x: colX[0], y: 3.35, w: 4 * colW + 3 * gap, h: 0.35});
  slide.shape("TextBox 37").place({x: colX[4], y: 3.35, w: colW, h: 0.35});

  const columns = [
    ["TextBox 38", "Chart 39", ["Brutto", "Netto"], [k.answer, k.netto]],
    ["TextBox 42", "Chart 43", ["Netto"], [k.mail]],
    ["Chat Label", "Chat Chart", [CFG.CHAT_CATEGORY], [k.chat]],
    ["TextBox 44", "Chart 45", [CFG.SELF_SERVICE_CATEGORY], [k.selfservice]],
    ["TextBox 48", "Chart 9", [CFG.SC_VOLUME_CATEGORY], [k.sc_volume]],
  ];
  const axisMax = sharedAxisMax(columns);
  for (let i = 0; i < columns.length; i++) {
    const [lbl, ch, cats, vals] = columns[i];
    const l = slide.shape(lbl), c = slide.shape(ch);
    l.place({x: colX[i], y: 3.80, w: colW, h: 0.27});
    c.place({y: 4.05, w: Math.min(1.8, colW), h: 1.25});
    c.centerX(colX[i] + colW / 2);
    await replaceBar(pkg, await slide.chartPath(c), cats, vals, 9, axisMax);
  }

  const pairs = [["TextBox 51", "TextBox 52"], ["TextBox 53", "TextBox 54"],
                 ["TextBox 55", "TextBox 56"], ["TextBox 57", "TextBox 58"],
                 ["TextBox 59", "TextBox 60"], ["TextBox 61", "TextBox 62"],
                 ["TextBox 63", "TextBox 64"]];
  pairs.forEach(([a, b], i) => {
    const y = 5.76 + i * 0.195;
    const h = i < pairs.length - 1 ? 0.18 : 0.54;
    slide.shape(a).place({x: CFG.MARGIN_IN, y, w: 3.05, h});
    slide.shape(b).place({x: 3.4, y, w: CFG.SLIDE_W_IN - CFG.MARGIN_IN - 3.4, h});
  });
  slide.shape("TextBox 50").place({x: CFG.MARGIN_IN, w: contentW});
}

async function buildSlide3(slide, d, k) {
  headerCommon(slide, d);
  const pkg = slide.pkg;
  const leftW = 9.1, rightW = 3.4, gap = 0.3;
  const margin = (CFG.SLIDE_W_IN - leftW - rightW - gap) / 2;
  const leftX = margin, rightX = margin + leftW + gap;

  for (const name of ["Table 20", "Table 21", "Table 22", "Table 37",
                      "Table 38", "Table 39", "Table 40"]) {
    const t = slide.shape(name);
    setTableWidth(t, leftW);
    t.place({x: leftX});
  }
  slide.shape("Table 41").place({x: rightX});
  setTableWidth(slide.shape("Table 41"), rightW);
  slide.shape("TextBox 42").place({x: rightX + 0.04, w: rightW - 0.08});

  const cells = kids(tableRows(slide.shape("Table 21"))[1], "a", "tc");
  for (const [tc, value, target] of [[cells[0], k.ksl2, CFG.KSL2_TARGET],
                                     [cells[1], k.ksl4, CFG.KSL4_TARGET]]) {
    setSingleText(cellRuns(tc), fmtPct(value));
    setCellFill(tc, kslFill(roundPct(value), target));
  }

  cloneLabel(slide, slide.shape("TextBox 27"), "Chat Label", "Chat");
  await cloneChart(slide, slide.shape("Chart 3"), "Chat Chart");
  const colW = leftW / 5;
  const columns = [
    ["TextBox 23", "Chart 24", ["Brutto", "Netto"], [k.answer, k.netto]],
    ["TextBox 27", "Chart 3", ["Netto"], [k.mail]],
    ["Chat Label", "Chat Chart", [CFG.CHAT_CATEGORY], [k.chat]],
    ["TextBox 29", "Chart 30", [CFG.SELF_SERVICE_CATEGORY], [k.selfservice]],
    ["TextBox 33", "Chart 34", [CFG.SC_VOLUME_CATEGORY], [k.sc_volume]],
  ];
  const axisMax = sharedAxisMax(columns);
  for (let i = 0; i < columns.length; i++) {
    const [lbl, ch, cats, vals] = columns[i];
    const x0 = leftX + i * colW;
    const l = slide.shape(lbl), c = slide.shape(ch);
    l.place({x: x0, y: 3.17, w: colW, h: 0.28});
    for (const p of l.paragraphs()) paraPPr(p).setAttribute("algn", "ctr");
    c.place({y: 3.45, w: Math.min(1.65, colW - 0.1), h: 1.28});
    c.centerX(x0 + colW / 2);
    await replaceBar(pkg, await slide.chartPath(c), cats, vals, 8, axisMax);
  }
}

async function setNotes(slide, text) {
  const rel = Object.values(slide.rels).find(r => r.type.endsWith("/notesSlide"));
  if (!rel) return;                     // no notes page in the template
  const doc = await slide.pkg.xml(rel.target);
  for (const sp of all(doc, "p", "sp")) {
    const ph = first(sp, "p", "ph");
    if (!ph || ph.getAttribute("type") !== "body") continue;
    const tb = kid(sp, "p", "txBody");
    for (const p of kids(tb, "a", "p")) tb.removeChild(p);
    const p = tb.appendChild(mk(doc, "a", "p"));
    const r = p.appendChild(mk(doc, "a", "r"));
    r.appendChild(mk(doc, "a", "t")).textContent = text;
    return;
  }
}

async function slidePaths(pkg) {
  const pres = await pkg.xml("ppt/presentation.xml");
  const rels = await pkg.rels("ppt/presentation.xml");
  return all(pres, "p", "sldId").map(s => rels[s.getAttributeNS(NS.r, "id")].target);
}

function outputName(templateName, d) {
  let name = templateName;
  for (const tok of ["TT-MM-JJJJ", "TTMMJJJJ"]) name = name.split(tok).join(fmtDash(d));
  if (name === templateName) name = `Audi_EHD_Betriebsstatus_${fmtDash(d)}_-_Capgemini.pptx`;
  return name;
}

function nowStamp() {
  const n = new Date();
  return `${pad2(n.getDate())}.${pad2(n.getMonth() + 1)}.${n.getFullYear()} ${pad2(n.getHours())}:${pad2(n.getMinutes())}`;
}

// ------------------------------------------------------------------------- //
// Entry points
// ------------------------------------------------------------------------- //
// Step 1: read the data (no template needed) – used for the preview
async function analyse({qmetrics, tickets, complaints}) {
  const notes = [];
  const qm = loadQmetrics(qmetrics);
  const d = reportDate(qmetrics, qm.starts, notes);
  const k = Object.assign({}, qm.figures, await loadTickets(tickets, d, notes));
  k.complaints = complaints ? await loadComplaints(complaints, d) : [];
  if (!complaints) notes.push("No Beschwerde file – the Beschwerden table stays empty.");
  k.sc_volume = k.netto + k.mail + k.chat + k.selfservice;
  return {date: d, figures: k, notes};
}

// Step 2: build the deck
async function buildReport({template, qmetrics, tickets, complaints, ksl4}) {
  const a = await analyse({qmetrics, tickets, complaints});
  const k = a.figures, d = a.date;
  const kv = typeof ksl4 === "number" ? ksl4 : parsePercent(ksl4);
  if (kv == null) throw new ReportError("Please enter KSL 4 as a percentage between 0 and 100, e.g. 98,50");
  k.ksl4 = kv;

  let pkg;
  try { pkg = await Pkg.open(template.data); }
  catch (e) { throw new ReportError(`${template.name} could not be opened as a PowerPoint file.`); }
  const paths = await slidePaths(pkg);
  if (paths.length < 3) throw new ReportError("The template needs at least 3 slides.");
  const [s1, s2, s3] = await Promise.all(paths.slice(0, 3).map(p => Slide.load(pkg, p)));
  buildSlide1(s1, d);
  await buildSlide2(s2, d, k);
  await buildSlide3(s3, d, k);
  if (k.complaints.length) fillComplaints(s3.shape("Table 40"), k.complaints, a.notes);

  const src = `Quellen: ${qmetrics.name} (KSL, Anrufe Brutto), ${tickets.name} ` +
    "(Anrufe Netto, Mail, Chat, SelfService); KSL 4 manuell eingegeben; " +
    "SC Volumen = Netto + Mail + Chat + SelfService. " +
    `Generiert am ${nowStamp()}.`;
  await setNotes(s2, src);
  await setNotes(s3, src);
  // What the PDF export needs: final texts and the Beschwerden table geometry
  const joined = sh => sh.runs().map(getRunText).join("");
  const t40 = s3.shape("Table 40");
  const rows = tableRows(t40);
  const pdfInfo = {
    status: joined(s1.shape("Text Placeholder 17")),
    dateText: `${weekdayDe(d)}, ${fmtDots(d)}`,
    footer: [joined(s2.shape("Footer Placeholder 17")), joined(s3.shape("Footer Placeholder 17"))],
    complaintsTable: {
      x: t40.left, y: t40.top,
      cols: kids(kid(tableOf(t40), "a", "tblGrid"), "a", "gridCol").map(c => +c.getAttribute("w")),
      headerH: +rows[0].getAttribute("h"),
      rowH: rows.slice(1).map(r => +r.getAttribute("h")),
    },
  };
  const blob = await pkg.save();
  return {blob, fileName: outputName(template.name, d), date: d, figures: k, notes: a.notes,
          pdfInfo, builtinTemplate: !!template.builtin};
}

global.BS = {CFG, analyse, readWorkbook, buildReport, parsePercent, fmtPct, roundPct,
             fmtDots, weekdayDe, ReportError, kslFill,
             _test: {roundPctText, parseUsInterval, parseTextDateTime, dateFromName}};
})(typeof window !== "undefined" ? window : globalThis);
