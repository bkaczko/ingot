/** Minimal SpreadsheetML reader (port of xlsx2echarts/workbook.py — keep in sync). */
import { El, parseXML, unesc } from "./xml.js";
import { Evaluator, FormulaError, Val, col2num, num2col, shiftFormula } from "./formula.js";
import { openZip } from "./zip.js";
import { formatNumber as ingotFormat } from "../format";
import { BUILTIN_FORMATS as INGOT_BUILTIN } from "../styles";

export const NS = {
  m: "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  pr: "http://schemas.openxmlformats.org/package/2006/relationships",
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  c: "http://schemas.openxmlformats.org/drawingml/2006/chart",
  xdr: "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
};
export const R_ID = `{${NS.r}}id`;
const M = `{${NS.m}}`;

const BUILTIN_FMT: Record<number, string> = {
  0: "General", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 9: "0%", 10: "0.00%", 11: "0.00E+00", 14: "yyyy/m/d", 15: "d-mmm-yy",
  16: "d-mmm", 17: "mmm-yy", 18: "h:mm AM/PM", 19: "h:mm:ss AM/PM", 20: "h:mm", 21: "h:mm:ss", 22: "yyyy/m/d h:mm",
  37: "#,##0 ;(#,##0)", 38: "#,##0 ;[Red](#,##0)", 39: "#,##0.00;(#,##0.00)", 40: "#,##0.00;[Red](#,##0.00)", 45: "mm:ss",
  46: "[h]:mm:ss", 47: "mmss.0", 48: "##0.0E+0", 49: "@",
  27: 'yyyy"年"m"月"', 28: 'm"月"d"日"', 29: 'm"月"d"日"', 30: "m-d-yy", 31: 'yyyy"年"m"月"d"日"', 32: 'h"时"mm"分"',
  33: 'h"时"mm"分"ss"秒"', 34: '上午/下午h"时"mm"分"', 35: '上午/下午h"时"mm"分"ss"秒"', 36: 'yyyy"年"m"月"',
  50: 'yyyy"年"m"月"', 51: 'm"月"d"日"', 52: 'yyyy"年"m"月"', 53: 'm"月"d"日"', 56: '上午/下午h"时"mm"分"ss"秒"',
  57: 'yyyy"年"m"月"', 58: 'm"月"d"日"',
  // Ingot: the built-in formats as Ingot's grid shows them (dates, and Excel's Comma, Currency and Accounting styles,
  // which files use without writing out).
  ...INGOT_BUILTIN,
};

export function jnum(x: number): string { return String(x); }
export function jstr(v: Val): string {
  if (v === null || v === undefined) return "";
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  return String(v);
}

export function isDateFormat(code: string | null | undefined): boolean {
  if (!code || code === "General") return false;
  const s = code.split(";")[0].replace(/"[^"]*"|\\.|\[(?!h\]|m\]|s\])[^\]]*\]/g, "");
  return /[dmyhs]/i.test(s) && !/[0#?]/.test(s);
}
export function serialToDate(v: number, date1904 = false): Date {
  const base = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30);
  if (!date1904 && v < 60) v += 1;
  return new Date(base + Math.round(v * 86400000000) / 1000);
}
const pad = (n: number) => (n < 10 ? "0" : "") + n;
const WD = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
const MO = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
export function isoLocal(d: Date) {
  return `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}T${pad(d.getUTCHours())}:${pad(d.getUTCMinutes())}:${pad(d.getUTCSeconds())}`;
}

export function formatDate(v: number, code: string, date1904 = false): string {
  const d = serialToDate(v, date1904);
  const c = (code || "").split(";")[0].replace(/\[[^\]]*\]/g, "");
  const noq = c.replace(/"[^"]*"/g, "");
  const hasTime = /h|s/i.test(noq);
  const hasDate = /[dy]/i.test(noq) || (c.toLowerCase().includes("m") && !hasTime);
  const out: string[] = []; let i = 0, prevH = false; const lc = c;
  while (i < lc.length) {
    const ch = lc[i];
    if (ch === '"') { let j = lc.indexOf('"', i + 1); if (j < 0) j = lc.length; out.push(lc.slice(i + 1, j)); i = j + 1; continue; }
    if (ch === "\\" && i + 1 < lc.length) { out.push(lc[i + 1]); i += 2; continue; }
    const m = /^(y+|m+|d+|h+|s+|AM\/PM|上午\/下午)/i.exec(lc.slice(i));
    if (m) {
      const t = m[0], tl = t.toLowerCase(); i += t.length;
      if (tl[0] === "y") out.push(t.length > 2 ? String(d.getUTCFullYear()) : pad(d.getUTCFullYear() % 100));
      else if (tl[0] === "d") out.push(t.length === 1 ? String(d.getUTCDate()) : t.length === 2 ? pad(d.getUTCDate()) : t.length === 3 ? WD[d.getUTCDay()].slice(0, 3) : WD[d.getUTCDay()]);
      else if (tl[0] === "h") { prevH = true; let h = d.getUTCHours(); if (/AM\/PM|上午\/下午/i.test(lc)) h = h % 12 || 12; out.push(t.length === 1 ? String(h) : pad(h)); }
      else if (tl[0] === "s") out.push(t.length === 1 ? String(d.getUTCSeconds()) : pad(d.getUTCSeconds()));
      else if (tl[0] === "m") {
        const rest = lc.slice(i);
        const minute = prevH || (/^[^dy]*s/i.test(rest) && !/[dy]/i.test(lc.slice(i, i + 3)));
        if (minute && t.length <= 2) out.push(t.length === 1 ? String(d.getUTCMinutes()) : pad(d.getUTCMinutes()));
        else out.push(t.length === 1 ? String(d.getUTCMonth() + 1) : t.length === 2 ? pad(d.getUTCMonth() + 1) : t.length === 3 ? MO[d.getUTCMonth()].slice(0, 3) : MO[d.getUTCMonth()]);
        prevH = false;
      } else if (tl === "am/pm") out.push(d.getUTCHours() < 12 ? "AM" : "PM");
      else out.push(d.getUTCHours() < 12 ? "上午" : "下午");
      continue;
    }
    if (ch !== "_" && ch !== "*") out.push(ch); else i += 1;
    i += 1;
  }
  let s = out.join("").trim();
  if (!s || !(hasDate || hasTime)) {
    const midnight = d.getUTCHours() === 0 && d.getUTCMinutes() === 0 && d.getUTCSeconds() === 0 && d.getUTCMilliseconds() === 0;
    s = `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}` + (midnight ? "" : ` ${pad(d.getUTCHours())}:${pad(d.getUTCMinutes())}`);
  }
  return s;
}

/** Excel-style rounding (half away from zero) on the shortest decimal repr — same as the Python port. */
export function fixedHalfUp(x: number, dec: number): string {
  const a = Math.abs(x);
  let r: number;
  const s = String(a);
  if (s.includes("e")) r = Number(a.toFixed(dec));
  else { const [ip, fp = ""] = s.split("."); const digits = ip + fp.padEnd(dec + 1, "0").slice(0, dec + 1);
    let n = BigInt(digits.slice(0, digits.length - 1) || "0"); if (+digits[digits.length - 1] >= 5) n += 1n;
    let t = n.toString().padStart(dec + 1, "0"); return (x < 0 && /[1-9]/.test(t) ? "-" : "") + (dec ? t.slice(0, -dec) + "." + t.slice(-dec) : t); }
  let body = r.toFixed(dec);
  return (x < 0 && /[1-9]/.test(body) ? "-" : "") + body;
}

// Ingot: numbers are formatted by Ingot's own formatter, as in its cells (the original showed "?" and "#" padding as is).
export function formatNumber(v: Val, code: string | null | undefined, date1904 = false): string {
  if (typeof v !== "number") return jstr(v);
  return ingotFormat(v, code || "General", date1904).trim();
}

function normPath(p: string) {
  const out: string[] = [];
  for (const s of p.split("/")) { if (s === "" || s === ".") continue; if (s === "..") out.pop(); else out.push(s); }
  return out.join("/");
}
const dirname = (p: string) => (p.includes("/") ? p.slice(0, p.lastIndexOf("/")) : "");
const basename = (p: string) => p.slice(p.lastIndexOf("/") + 1);

type Cell = [Val, string | null, number];

export class Sheet {
  private _cells: Map<string, Cell> | null = null;
  colWidths = new Map<number, number>(); rowHeights = new Map<number, number>();
  /** Ingot: the error each error cell saved ("row,col"), and the hidden rows and columns, for charts reading their cells. */
  errors = new Map<string, string>(); hiddenRows = new Set<number>(); hiddenCols = new Set<number>();
  defaultColWidth = 8.43; defaultRowHeight = 15.0; kind = "worksheet"; state = "visible";
  constructor(public wb: Workbook, public name: string, public part: string) {}
  get cells(): { get(key: string): Cell | undefined } {
    if (!this._cells) this.load();
    const scan = this.scan;
    if (!scan) return this._cells!;
    const cells = this._cells!;
    return { get: (key: string) => { scan.row(parseInt(key, 10)); return cells.get(key); } };
  }
  /** Ingot: every cell, read: for tests. */
  allCells(): Map<string, Cell> {
    if (!this._cells) this.load();
    this.scan?.readAll();
    return this._cells!;
  }
  private scan: SheetScan | null = null;
  /** Ingot: forgets the cells read so far, for the scan to read them all again in order. */
  clearCells() { this._cells?.clear(); this.errors.clear(); }
  /** Ingot: sheets bigger than this (in characters of XML) have their cells read by scanning the text, not by building a
   *  tree of every cell, which took hundreds of megabytes for a sheet of 100,000 rows. */
  static scanAt = 2_000_000;
  private load() {
    const src = this.wb.files.get(this.part);
    if (src !== undefined && src.length > Sheet.scanAt) { this.loadScan(src); return; }
    this.loadTree(this.wb.xml(this.part));
  }
  private loadScan(src: string) {
    // The sheet without its rows, for its column widths and default sizes; then the rows, scanned in the text.
    const open = /<(?:[\w.-]+:)?sheetData\b(?:[^>"']|"[^"]*"|'[^']*')*?(\/?)>/.exec(src);
    if (!open || open[1]) { this.loadTree(this.wb.xml(this.part)); return; }
    const from = open.index + open[0].length;
    const close = /<\/(?:[\w.-]+:)?sheetData\s*>/g; close.lastIndex = from;
    const end = close.exec(src);
    if (!end) { this.loadTree(parseXML(src.slice(0, from))); return; }
    this.loadTree(parseXML(src.slice(0, from) + src.slice(end.index)));
    this.scan = new SheetScan(src, from, end.index, this);
  }
  /** Ingot: notes one cell, as read from the sheet. */
  setCell(rn: number, cn: number, t: string, s: number, v: string | null, hasV: boolean, inline: string | null, f: { text: string | null; shared: string | null } | null, shared: Map<string, [string, number, number]>) {
    let val: Val = null;
    if (t === "inlineStr") val = inline ?? "";
    else if (hasV && v === null && t === "str") val = "";
    else if (v !== null) {
      if (t === "s") { const k = Number(v); val = Number.isInteger(k) && k >= 0 && k < this.wb.sharedStrings.length ? this.wb.sharedStrings[k] : null; }
      else if (t === "str" || t === "e") { val = t === "str" ? v : null; if (t === "e") this.errors.set(`${rn},${cn}`, v); }
      else if (t === "b") val = v === "1";
      else { const x = v.trim() === "" ? NaN : Number(v); val = isNaN(x) ? v : x; }
    }
    let formula: string | null = null;
    if (f) {
      if (f.shared !== null) {
        if (f.text) { shared.set(f.shared, [f.text, rn, cn]); formula = f.text; }
        else if (shared.has(f.shared)) { const [f0, r0, c0] = shared.get(f.shared)!; formula = shiftFormula(f0, rn - r0, cn - c0); }
      } else if (f.text) formula = f.text;
    }
    const hasCache = (hasV && (v !== null || t === "str")) || t === "inlineStr";
    this._cells!.set(`${rn},${cn}`, [val, hasCache ? null : formula, s]);
  }
  private loadTree(root: El) {
    this._cells = new Map();
    const fmt = root.find(M + "sheetFormatPr");
    if (fmt) {
      if (fmt.get("defaultColWidth")) this.defaultColWidth = parseFloat(fmt.get("defaultColWidth")!);
      else if (fmt.get("baseColWidth")) this.defaultColWidth = parseFloat(fmt.get("baseColWidth")!) + 0.71;
      if (fmt.get("defaultRowHeight")) this.defaultRowHeight = parseFloat(fmt.get("defaultRowHeight")!);
    }
    for (const col of root.iter(M + "col")) {
      if (col.get("hidden") === "1" || col.get("hidden") === "true") for (let i = parseInt(col.get("min")!, 10); i <= Math.min(parseInt(col.get("max")!, 10), 16384); i++) this.hiddenCols.add(i);
      if (col.get("width")) for (let i = parseInt(col.get("min")!, 10); i <= Math.min(parseInt(col.get("max")!, 10), 300); i++) this.colWidths.set(i, parseFloat(col.get("width")!));
    }
    const shared = new Map<string, [string, number, number]>();
    const sd = root.find(M + "sheetData");
    if (!sd) return;
    for (const row of sd.findall(M + "row")) {
      let rn = parseInt(row.get("r", "0") || "0", 10) || 0;
      if (row.get("ht")) this.rowHeights.set(rn, parseFloat(row.get("ht")!));
      if (row.get("hidden") === "1" || row.get("hidden") === "true") this.hiddenRows.add(rn);
      let cn = 0;
      for (const c of row.findall(M + "c")) {
        const ref = c.get("r"), mm = ref ? /([A-Z]+)(\d+)/.exec(ref) : null;
        if (mm) { cn = col2num(mm[1]); rn = parseInt(mm[2], 10); } else cn += 1;
        const t = c.get("t", "n")!;
        const st = parseInt(c.get("s", "0") || "0", 10) || 0;
        const ve = c.find(M + "v"), fe = c.find(M + "f"), ie = c.find(M + "is");
        const inline = ie ? [...ie.iter(M + "t")].map((x) => x.text ?? "").join("") : null;
        const f = fe ? { text: fe.text, shared: fe.get("t") === "shared" && fe.get("si") !== undefined ? fe.get("si")! : null } : null;
        this.setCell(rn, cn, t, st, ve ? ve.text : null, ve !== null, inline, f, shared);
      }
    }
  }
  colPx(c: number) { const w = this.colWidths.get(c) ?? this.defaultColWidth; return w > 0 ? Math.trunc(w * 7 + 5) : 0; }
  rowPx(r: number) { return (this.rowHeights.get(r) ?? this.defaultRowHeight) * 4 / 3; }
}

/** Ingot: a sheet's rows, read straight from its text (between `from` and `to`, its <sheetData>) with the same results
 *  as reading them through the XML tree. Only the rows asked for are read; the whole sheet is read in order when a row
 *  can't be read on its own (a row with no number, a cell outside its row, or a shared formula whose first cell is in
 *  a row not read yet). */
const P = "(?:[\\w.-]+:)?", ATTRS = "((?:[^>\"']|\"[^\"]*\"|'[^']*')*?)";
const ROW_OR_CELL = new RegExp(`<${P}(row|c)\\b${ATTRS}(\\/?)>`, "g");
const CELL_END = new RegExp(`<\\/${P}c\\s*>`, "g");
const childRe = (name: string, g = "") => new RegExp(`<${P}${name}\\b${ATTRS}(?:\\/>|>([\\s\\S]*?)<\\/${P}${name}\\s*>)`, g);
const V = childRe("v"), F = childRe("f"), IS = childRe("is");
function attrsOf(a: string) {
  const out: Record<string, string> = {};
  const re = /([^\s=]+)\s*=\s*("([^"]*)"|'([^']*)')/g; let m: RegExpExecArray | null;
  while ((m = re.exec(a))) { const k = m[1].includes(":") ? m[1].slice(m[1].indexOf(":") + 1) : m[1]; if (!(k in out)) out[k] = unesc(m[3] ?? m[4] ?? ""); }
  return out;
}
function textOf(inner: string): string | null {
  const t = inner.includes("<![CDATA[") ? inner.replace(/<!\[CDATA\[([\s\S]*?)\]\]>|([^<]+)/g, (_, cd: string | undefined, plain: string | undefined) => cd ?? unesc(plain ?? "")) : unesc(inner);
  return t === "" ? null : t;
}
function child(inner: string, re: RegExp): { attrs: Record<string, string>; text: string | null } | null {
  const m = re.exec(inner);
  return m ? { attrs: attrsOf(m[1]), text: m[2] === undefined ? null : textOf(m[2]) } : null;
}

export class SheetScan {
  /** Where each row's cells are in the text, by row number; null when rows have to be read in order. */
  private spans: Map<number, [number, number]> | null = new Map();
  private read = new Set<number>(); private all = false;
  private shared = new Map<string, [string, number, number]>();
  constructor(private src: string, private from: number, private to: number, private sheet: Sheet) {
    const tag = new RegExp(ROW_OR_CELL.source, "g"); tag.lastIndex = from;
    let m: RegExpExecArray | null, rn = 0, start = 0;
    while ((m = tag.exec(src)) && m.index < to) {
      if (m[1] === "c") {
        // Each cell has to be in its own row (by its reference) for a row to be read on its own.
        const ref = /(?:^|\s)r\s*=\s*["'][A-Z]+(\d+)["']/.exec(m[2]);
        if (this.spans && (!ref || parseInt(ref[1], 10) !== rn)) this.spans = null;
        continue;
      }
      if (this.spans && rn) this.spans.set(rn, [start, m.index]);
      const a = attrsOf(m[2]);
      rn = parseInt(a.r || "0", 10) || 0; start = tag.lastIndex;
      if (a.ht) sheet.rowHeights.set(rn, parseFloat(a.ht));
      if (a.hidden === "1" || a.hidden === "true") sheet.hiddenRows.add(rn);
      if (this.spans && (!rn || this.spans.has(rn))) this.spans = null;
    }
    if (this.spans && rn) this.spans.set(rn, [start, to]);
  }
  /** Reads row `rn`, if it isn't read yet. */
  row(rn: number) {
    if (this.all || this.read.has(rn)) return;
    if (!this.spans) { this.readAll(); return; }
    this.read.add(rn);
    const span = this.spans.get(rn);
    if (span && !this.cells(span[0], span[1], rn)) this.readAll();
  }
  readAll() {
    if (this.all) return;
    this.all = true;
    this.sheet.clearCells(); this.shared.clear();
    this.cells(this.from, this.to, null);
  }
  /** The cells between `from` and `to`: of one row (`only`), or of every row in order. False when one row's cells can't
   *  be read on their own. */
  private cells(from: number, to: number, only: number | null): boolean {
    const src = this.src, tag = new RegExp(ROW_OR_CELL.source, "g");
    tag.lastIndex = from;
    let rn = only ?? 0, cn = 0, m: RegExpExecArray | null;
    while ((m = tag.exec(src)) && m.index < to) {
      const a = attrsOf(m[2]);
      if (m[1] === "row") { rn = parseInt(a.r || "0", 10) || 0; cn = 0; continue; }
      let inner = "";
      if (!m[3]) {
        CELL_END.lastIndex = tag.lastIndex;
        const e = CELL_END.exec(src);
        if (!e || e.index > to) break;
        inner = src.slice(tag.lastIndex, e.index); tag.lastIndex = e.index + e[0].length;
      }
      const mm = a.r ? /([A-Z]+)(\d+)/.exec(a.r) : null;
      if (mm) { cn = col2num(mm[1]); rn = parseInt(mm[2], 10); } else cn += 1;
      if (only !== null && rn !== only) return false;
      const t = a.t ?? "n", st = parseInt(a.s || "0", 10) || 0;
      const ve = child(inner, V), fe = child(inner, F);
      let inline: string | null = null;
      const is = IS.exec(inner);
      if (is) {
        inline = "";
        const tre = childRe("t", "g"); let tm: RegExpExecArray | null;
        while ((tm = tre.exec(is[2] ?? ""))) inline += tm[2] === undefined ? "" : (textOf(tm[2]) ?? "");
      }
      const f = fe ? { text: fe.text, shared: fe.attrs.t === "shared" && fe.attrs.si !== undefined ? fe.attrs.si : null } : null;
      const v = ve ? ve.text : null;
      const hasCache = (ve !== null && (v !== null || t === "str")) || t === "inlineStr";
      if (only !== null && f?.shared != null && !f.text && !hasCache && !this.shared.has(f.shared)) return false;
      this.sheet.setCell(rn, cn, t, st, v, ve !== null, inline, f, this.shared);
    }
    return true;
  }
}

export class Workbook {
  names: string[] = []; files = new Map<string, string>(); sizes = new Map<string, number>();
  /** Ingot: read chart data from the cells first, before the values saved with the chart. */
  preferCells = false;
  sharedStrings: string[] = []; numfmts: Record<number, string> = {}; xfFmt: number[] = [];
  theme: Record<string, string> = {}; sheets = new Map<string, Sheet>(); sheetOrder: Sheet[] = [];
  date1904 = false; definedNames = new Map<string, string>();
  private evaluating = new Set<string>(); private memo = new Map<string, Val>();
  evaluatedFormulas = 0; failedFormulas: string[] = [];
  private xmlCache = new Map<string, El>();

  static async open(buf: Uint8Array): Promise<Workbook> {
    const wb = new Workbook();
    const z = await openZip(buf);
    wb.names = z.names; wb.files = z.files; wb.sizes = z.sizes;
    wb.sharedStrings = wb.loadSst(); [wb.numfmts, wb.xfFmt] = wb.loadStyles(); wb.theme = wb.loadTheme(); wb.loadWorkbook();
    return wb;
  }
  has(name: string) { return this.files.has(name); }
  xml(part: string): El {
    let e = this.xmlCache.get(part);
    if (!e) { const s = this.files.get(part); if (s === undefined) throw new Error(`missing part ${part}`); e = parseXML(s); if (!part.includes("worksheets/")) this.xmlCache.set(part, e); }
    return e;
  }
  raw(part: string) { return this.files.get(part) ?? ""; }
  rels(part: string): Map<string, [string, string]> {
    const d = dirname(part), b = basename(part);
    const rp = (d ? d + "/" : "") + "_rels/" + b + ".rels";
    const out = new Map<string, [string, string]>();
    if (!this.files.has(rp)) return out;
    for (const rel of this.xml(rp).findall(`{${NS.pr}}Relationship`)) {
      const tgt = rel.get("Target", "")!;
      if (rel.get("TargetMode") === "External") continue;
      const full = tgt.startsWith("/") ? tgt.replace(/^\/+/, "") : normPath((d ? d + "/" : "") + tgt);
      const typ = rel.get("Type", "")!;
      out.set(rel.get("Id")!, [full, typ.slice(typ.lastIndexOf("/") + 1)]);
    }
    return out;
  }
  private loadSst(): string[] {
    const p = "xl/sharedStrings.xml";
    if (!this.files.has(p)) return [];
    const out: string[] = [];
    for (const si of this.xml(p).findall(M + "si")) {
      const skip = new Set<El>();
      for (const rph of si.findall(M + "rPh")) for (const x of rph.iter()) skip.add(x);
      out.push([...si.iter(M + "t")].filter((t) => !skip.has(t)).map((t) => t.text ?? "").join(""));
    }
    return out;
  }
  private loadStyles(): [Record<number, string>, number[]] {
    const fmts: Record<number, string> = { ...BUILTIN_FMT }; let xf: number[] = [];
    const p = "xl/styles.xml";
    if (this.files.has(p)) {
      const root = this.xml(p);
      const nf = root.find(M + "numFmts");
      if (nf) for (const f of nf.findall(M + "numFmt")) fmts[parseInt(f.get("numFmtId")!, 10)] = f.get("formatCode")!;
      const cx = root.find(M + "cellXfs");
      if (cx) xf = cx.findall(M + "xf").map((x) => parseInt(x.get("numFmtId", "0") || "0", 10) || 0);
    }
    return [fmts, xf];
  }
  private loadTheme() {
    const colors: Record<string, string> = { dk1: "000000", lt1: "FFFFFF", dk2: "44546A", lt2: "E7E6E6", accent1: "4472C4", accent2: "ED7D31", accent3: "A5A5A5", accent4: "FFC000", accent5: "5B9BD5", accent6: "70AD47", hlink: "0563C1", folHlink: "954F72" };
    for (const name of this.names) {
      if (/^xl\/theme\/theme\d*\.xml$/.test(name) && this.files.has(name)) {
        const cs = this.xml(name).find(`.//{${NS.a}}clrScheme`);
        if (cs) for (const el of cs.children) {
          const tag = el.tag.slice(el.tag.indexOf("}") + 1);
          for (const sub of el.children) { const v = sub.tag.endsWith("srgbClr") ? sub.get("val") : sub.get("lastClr"); if (v) colors[tag] = v; }
        }
        break;
      }
    }
    return colors;
  }
  private loadWorkbook() {
    const root = this.xml("xl/workbook.xml");
    const rels = this.rels("xl/workbook.xml");
    const pr = root.find(M + "workbookPr");
    if (pr && (pr.get("date1904") === "1" || pr.get("date1904") === "true")) this.date1904 = true;
    for (const s of root.findall(`${M}sheets/${M}sheet`)) {
      const rid = s.get(R_ID)!;
      if (rels.has(rid)) {
        const [part, typ] = rels.get(rid)!;
        const sh = new Sheet(this, s.get("name")!, part); sh.kind = typ; sh.state = s.get("state", "visible")!;
        this.sheets.set(sh.name, sh); this.sheetOrder.push(sh);
      }
    }
    for (const dn of root.findall(`${M}definedNames/${M}definedName`)) if (dn.text && dn.get("localSheetId") === undefined) this.definedNames.set(dn.get("name")!, dn.text);
  }
  numfmt(i: number) { const id = this.xfFmt[i]; return id === undefined ? "General" : (this.numfmts[id] ?? "General"); }
  sheet(name: string): Sheet | undefined {
    if (this.sheets.has(name)) return this.sheets.get(name);
    for (const [k, v] of this.sheets) if (k.toLowerCase() === (name || "").toLowerCase()) return v;
    return undefined;
  }
  value = (sheetName: string, r: number, c: number): Val => {
    const sh = this.sheet(sheetName);
    if (!sh || sh.kind !== "worksheet") return null;
    const cell = sh.cells.get(`${r},${c}`);
    if (!cell) return null;
    const [val, formula] = cell;
    if (formula === null) return val;
    const key = `${sh.name}\u0000${r},${c}`;
    if (this.memo.has(key)) return this.memo.get(key)!;
    if (this.evaluating.has(key) || this.evaluating.size > 200) throw new FormulaError("#CIRC!");
    this.evaluating.add(key);
    let v: Val;
    try { v = new Evaluator(this.value).evaluate(formula, sh.name); this.evaluatedFormulas++; }
    catch (e: any) {
      if (e instanceof RangeError) e = new FormulaError("maximum recursion depth exceeded");
      this.failedFormulas.push(`${sh.name}!${num2col(c)}${r}: =${formula} (${e instanceof FormulaError ? e.message : "#VALUE!"})`);
      v = null;
    } finally { this.evaluating.delete(key); }
    if (typeof v === "number" && !isFinite(v)) v = null;
    this.memo.set(key, v);
    return v;
  };
  style(sheetName: string, r: number, c: number) {
    const sh = this.sheet(sheetName); if (!sh) return "General";
    const cell = sh.cells.get(`${r},${c}`); return cell ? this.numfmt(cell[2]) : "General";
  }
}
