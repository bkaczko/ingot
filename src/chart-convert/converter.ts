/** DrawingML chart → ECharts option (port of xlsx2echarts/converter.py — keep both in sync; see tests/parity). */
import { MAX_POINTS, lastIdx, maxOf, minOf, pushAll } from "./safe.js";
import { El } from "./xml.js";
import { A, fillColor, lineProps, local, noFill, pyRound, resolveColor } from "./colors.js";
import { FormulaError, Val, num2col, splitRef } from "./formula.js";
import { CXNS, ChartEx } from "./chartex.js";
import { fsum, linreg, mean, polyfit, polyval, sig, stdev } from "./stats.js";
import { NS, R_ID, Sheet, Workbook, formatDate, formatNumber, isDateFormat, isoLocal, jnum, jstr, serialToDate } from "./workbook.js";

const C15 = "{http://schemas.microsoft.com/office/drawing/2012/chart}";
const C = `{${NS.c}}`, XDR = `{${NS.xdr}}`, EMU_PX = 9525;
const GROUP_TAGS = ["barChart", "bar3DChart", "lineChart", "line3DChart", "areaChart", "area3DChart", "pieChart", "pie3DChart", "doughnutChart", "ofPieChart", "scatterChart", "radarChart", "bubbleChart", "stockChart", "surfaceChart", "surface3DChart"];
const AX_TAGS = ["catAx", "valAx", "dateAx", "serAx"];
const SYMBOLS: Record<string, string> = { circle: "circle", square: "rect", diamond: "diamond", triangle: "triangle", x: "path://M0,0L10,10M10,0L0,10", star: "path://M5,0L5,10M0,5L10,5M1.5,1.5L8.5,8.5M8.5,1.5L1.5,8.5", plus: "path://M5,0L5,10M0,5L10,5", dash: "path://M0,4h10v2h-10z", dot: "circle", picture: "rect" };
const LEGACY_MARKERS = ["diamond", "rect", "triangle", SYMBOLS.x, SYMBOLS.star, "circle", SYMBOLS.plus];
const ALIAS_FN: Record<string, string> = { surface3DChart: "surfaceChart", bar3DChart: "barChart", line3DChart: "lineChart", area3DChart: "areaChart", pie3DChart: "pieChart", ofPieChart: "pieChart" };

type Obj = Record<string, any>;
const isNum = (x: any): x is number => typeof x === "number";
const INT = /^[+-]?\d+$/;
function _v<T = string>(el: El | null | undefined, path: string | null, def: T, cast: "str" | "int" | "float" = "str"): T | any {
  if (!el) return def;
  const x = path ? el.find(path) : el;
  if (!x || x.get("val") === undefined) return def;
  const s = x.get("val")!;
  if (cast === "int") return INT.test(s.trim()) ? parseInt(s, 10) : def;
  if (cast === "float") { const f = s.trim() === "" ? NaN : Number(s); return isNaN(f) ? def : f; }
  return s;
}
function _bool(el: El | null | undefined, path: string, def = false) {
  if (!el) return def;
  const x = el.find(path);
  if (!x) return def;
  const v = x.get("val", "1");
  return v === "1" || v === "true";
}
const pct = (x: number) => `${jnum(pyRound(x, 2))}%`;

/** Ingot: a corner of a chart's place on its sheet: a cell (from 1) and how far into it, in pixels. */
export interface AnchorCorner { col: number; row: number; x: number; y: number; }
export interface ChartResult { index?: number; id: string; part: string; sheet: string | null; anchor: string | null; from?: AnchorCorner; to?: AnchorCorner; name: string | null; title: string | null; width: number; height: number; types: string[]; usedFormulaFallback?: boolean; warnings: string[]; option: Obj | null; }
export interface ConvertResult { charts: ChartResult[]; warnings: string[]; sheets: string[]; evaluatedFormulas: number; }

class ChartConverter {
  root: El; theme: Record<string, string>; warnings: string[] = []; formats: Obj[] = []; chartEl: El; modern: boolean; baseFont: Obj;
  size: [number, number] = [600, 360]; // Ingot: chart size in px, for Excel's default bubble size
  axes = new Map<string | null, [string, El]>(); dispBlanks = "gap"; option: Obj = {}; xaxes: Obj[] = []; yaxes: Obj[] = [];
  axmap = new Map<string | null, [string, number]>(); pieLike = false; surface = 0; usedFormulaFallback = false;
  errPending: [Obj, Obj | null][] = []; tipFmt = new Map<Obj, string | [string, string]>(); autoAxes: [string, number, number | null, number | null, number | null][] = []; dateAxes = new Map<string, string>(); autoNames = new Set<string>(); trendPending: Obj[] = []; levelAxes = new Map<string, { inner: string[]; outer: string[][] }>(); barDim = new Map<Obj, string>();
  constructor(public wb: Workbook, public part: string, public excelCompat = true) {
    this.root = wb.xml(part); this.theme = wb.theme; this.chartEl = this.root.find(C + "chart")!;
    const raw = wb.raw(part);
    this.modern = raw.includes("c14:style") || raw.slice(0, 4000).includes("<c:txPr") || !!this.root.find(C + "txPr");
    this.baseFont = this.font(this.root.find(C + "txPr"), this.modern ? 9.0 : 10.0);
  }
  font(txPr: El | null, defPt: number, bold = false): Obj {
    let sz = defPt, color: string | null = null, b = bold;
    if (txPr) {
      for (const e of [txPr.find(`.//${A}defRPr`), txPr.find(`.//${A}rPr`)]) {
        if (!e) continue;
        if (e.get("sz")) sz = parseInt(e.get("sz")!, 10) / 100;
        if (e.get("b") !== undefined) b = e.get("b") === "1" || e.get("b") === "true";
        const sf = e.find(A + "solidFill");
        if (sf && sf.length) color = resolveColor(sf.children[0], this.theme);
      }
    }
    return { fontSize: pyRound(sz * 4 / 3, 1), color: color || "#595959", fontWeight: b ? "bold" : "normal" };
  }
  richText(tx: El | null): [string | null, El | null] {
    const rich = tx ? tx.find(C + "rich") : null;
    if (rich) return [rich.findall(A + "p").map((p) => [...p.iter(A + "t")].map((t) => t.text || "").join("")).join("\n"), rich];
    if (tx) {
      if (tx.find(C + "strRef")) { const [vals] = this.readData(tx); return [vals.filter((v) => v !== null).map(jstr).join(" "), null]; }
      if (tx.find(C + "v")) return [tx.find(C + "v")!.text || "", null];
    }
    return [null, null];
  }
  title(el: El | null, defPt: number, auto: string | null): [string, Obj] | null {
    if (!el) return null;
    let [text, rich] = this.richText(el.find(C + "tx"));
    if (text === null) text = auto;
    if (!text) return null;
    let f = this.font(el.find(C + "txPr"), defPt, !this.modern || defPt > 12);
    if (rich) f = this.font(rich, defPt, f.fontWeight === "bold");
    return [text, f];
  }
  readData(el: El | null): [Val[], string | null, boolean] {
    if (!el) return [[], null, false];
    for (const kind of ["numRef", "strRef", "multiLvlStrRef", "numLit", "strLit"]) {
      const src = el.find(C + kind);
      if (!src) continue;
      // Ingot: labels in several columns or rows, read from their cells, each outer one going on until the next.
      const deep = kind === "multiLvlStrRef" ? this.levels(el) : null;
      if (deep) return [deep.inner.map((t, i) => [...[...deep.outer].reverse().map((o) => o[i]), t].filter((x) => x).join(" ")), null, true];
      // Ingot: a chart reads its cells, as Excel redraws it, so it shows edits. The values saved with the chart are kept
      // when its cells can't all be read as saved: another workbook, a name that's gone, a block of labels in several
      // rows and columns, or formulas with no value saved (Ingot shows those as Excel last saved them, too).
      const ref = kind.endsWith("Ref") ? src.findtext(C + "f") : null;
      // A pivot chart draws its pivot table, which Ingot doesn't recalculate: it keeps the values saved with it.
      const cells = ref && this.wb.preferCells && !this.root.find(C + "pivotSource") ? this.savedCells(ref) : null;
      if (cells && cells.some((c) => (c.v !== null && c.v !== "") || c.err)) {
        const numeric = kind === "numRef";
        // Text (a series name, category labels) is what the cells show: numbers in their own format, errors as such.
        // As in Excel, text or an error in a series of numbers is drawn as 0, and an empty cell or #N/A is left out.
        const d1904 = this.wb.date1904;
        const vals = cells.map(({ v, fmt, err }) => numeric
          ? (err ? (err === "#N/A" ? null : 0) : typeof v === "number" ? v : v === null ? null : 0)
          : err ?? (v === null ? null : typeof v === "number" ? formatNumber(v, fmt, d1904) : jstr(v)));
        const cache = src.find(C + ({ numRef: "numCache", strRef: "strCache", multiLvlStrRef: "multiLvlStrCache" } as Obj)[kind]);
        // The series' format is its numbers' (a text cell's format doesn't count).
        const fmt = cells.find((c) => typeof c.v === "number" && c.fmt !== "General")?.fmt ?? cache?.findtext(C + "formatCode") ?? null;
        // Text among the numbers (not an error) makes Excel number a scatter chart's x values 1, 2, 3...
        return [vals, fmt, !numeric || cells.some((c) => typeof c.v === "string" && c.v !== "" && !c.err)];
      }
      const cache = kind.endsWith("Ref") ? src.find(C + ({ numRef: "numCache", strRef: "strCache", multiLvlStrRef: "multiLvlStrCache" } as Obj)[kind]) : src;
      let fmt: string | null = null; let vals: Val[] = [];
      if (cache && (cache.find(C + "ptCount") || cache.findall(C + "pt").length)) {
        let n = Math.min(_v(cache, C + "ptCount", 0, "int"), MAX_POINTS);
        const pts = cache.findall(C + "pt");
        if (n === 0 && pts.length) n = Math.min(lastIdx(pts) + 1, MAX_POINTS);
        if (pts.length || n) {
          fmt = cache.findtext(C + "formatCode");
          const arr: Val[] = new Array(n).fill(null);
          for (const pt of pts) {
            const i = parseInt(pt.get("idx")!, 10); if (i >= n) continue;
            const t = pt.findtext(C + "v");
            if (kind === "numRef" || kind === "numLit") { const x = t === null || t.trim() === "" ? NaN : Number(t); arr[i] = isNaN(x) ? null : x; }
            else arr[i] = t;
            if (pt.get("formatCode")) fmt = fmt || pt.get("formatCode")!;
          }
          if (pts.length) {
            if ((fmt === null || fmt === "General") && src.findtext(C + "f")) fmt = this.refFormat(src.findtext(C + "f")!) || fmt;
            return [arr, fmt, !(kind === "numRef" || kind === "numLit")];
          }
        }
      }
      const f = src.findtext(C + "f");
      if (f) { const [v2, f2] = this.resolveRef(f, kind === "multiLvlStrRef" || el.tag === C + "cat"); return [v2, f2, !(kind === "numRef" || kind === "numLit") || v2.some((v) => typeof v === "string")]; }
      return [vals, fmt, !(kind === "numRef" || kind === "numLit")];
    }
    return [[], null, false];
  }
  /** Ingot: labels in several levels (columns, or rows across), each level's texts with the innermost first; the outer
   *  ones filled in down to the next. From the cells when they can be read, else as saved with the chart. */
  levels(el: El | null): { inner: string[]; outer: string[][] } | null {
    const src = el?.find(C + "multiLvlStrRef") ?? el?.find(C + "strRef");
    if (!src) return null;
    const cache = src.find(C + "multiLvlStrCache"), saved = cache?.findall(C + "lvl") ?? [];
    const n = cache ? Math.min(_v(cache, C + "ptCount", 0, "int"), MAX_POINTS) : 0;
    let lvls: string[][] | null = null;
    const f = src.findtext(C + "f");
    let sp: ReturnType<typeof splitRef> | null = null;
    if (f && this.parts(f).length === 1) { try { sp = splitRef(this.parts(f)[0].trim()); } catch (e) { if (!(e instanceof FormulaError)) throw e; } }
    const sheet = sp && sp[0] !== null ? this.wb.sheet(sp[0]) : undefined;
    // A pivot chart draws its pivot table as saved with it.
    if (sp && sheet?.kind === "worksheet" && (!saved.length || (this.wb.preferCells && !this.root.find(C + "pivotSource")))) {
      const [, r1, c1, r2, c2] = sp, rows = r2 - r1 + 1, cols = c2 - c1 + 1;
      if (rows * cols <= 100000 && (rows > 1 && cols > 1 || saved.length > 1)) {
        // Which way the levels run: as saved, else the long way holds the points.
        const down = saved.length ? saved.length === cols && (rows !== cols || n === rows) : rows >= cols;
        const visibleOnly = _bool(this.chartEl, C + "plotVisOnly", true);
        const points: number[] = [], level: number[] = [];
        for (let k = down ? r1 : c1; k <= (down ? r2 : c2); k++) if (!visibleOnly || !(down ? sheet.hiddenRows : sheet.hiddenCols).has(k)) points.push(k);
        for (let k = down ? c2 : r2; k >= (down ? c1 : r1); k--) level.push(k);
        const text = (k: number, l: number) => {
          const r = down ? k : l, c = down ? l : k, v = this.wb.value(sheet.name, r, c);
          return sheet.errors.get(`${r},${c}`) ?? (v === null ? "" : typeof v === "number" ? formatNumber(v, this.wb.style(sheet.name, r, c), this.wb.date1904) : jstr(v));
        };
        const all = level.map((l) => points.map((k) => text(k, l)));
        if (all.some((l) => l.some((t) => t))) lvls = all;
      }
    }
    if (!lvls && saved.length && n) lvls = saved.map((lvl) => { const arr: string[] = new Array(n).fill(""); for (const pt of lvl.findall(C + "pt")) { const i = parseInt(pt.get("idx")!, 10); if (i < n) arr[i] = pt.findtext(C + "v") ?? ""; } return arr; });
    if (!lvls || !lvls.length) return null;
    const [inner, ...outer] = lvls;
    for (const o of outer) for (let i = 1; i < o.length; i++) if (!o[i]) o[i] = o[i - 1];
    return { inner, outer };
  }
  parts(f: string): string[] {
    f = f.trim();
    if (f.startsWith("(") && f.endsWith(")")) f = f.slice(1, -1);
    if (this.wb.definedNames.has(f)) f = this.wb.definedNames.get(f)!;
    return f.match(/(?:'(?:[^']|'')+'|[^,'])+/g) || [];
  }
  refFormat(f: string): string | null {
    for (const part of this.parts(f)) {
      let sp; try { sp = splitRef(part.trim()); } catch (e) { if (e instanceof FormulaError) continue; throw e; }
      const [sheet, r1, c1, r2, c2] = sp;
      if (sheet === null || (r2 - r1 + 1) * (c2 - c1 + 1) > 100000) continue;
      for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) { const st = this.wb.style(sheet, r, c); if (st !== "General") return st; }
    }
    return null;
  }
  /** Ingot: the values a reference's cells have saved, with each one's number format; null when they can't all be read
   *  that way. */
  savedCells(f: string): { v: Val; fmt: string; err?: string }[] | null {
    const out: { v: Val; fmt: string; err?: string }[] = [];
    // As Excel does by default, values in rows and columns that are hidden (or filtered out) aren't drawn.
    const visibleOnly = _bool(this.chartEl, C + "plotVisOnly", true);
    for (const part of this.parts(f)) {
      let sp;
      try { sp = splitRef(part.trim()); } catch (e) { if (e instanceof FormulaError) return null; throw e; }
      const [name, r1, c1, r2, c2] = sp;
      const sheet = name === null ? undefined : this.wb.sheet(name);
      if (!sheet || sheet.kind !== "worksheet" || (r2 > r1 && c2 > c1) || (r2 - r1 + 1) * (c2 - c1 + 1) > 100000) return null;
      for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) {
        // Down a column, a hidden row's value is left out; across a row, a hidden column's. A single cell (a series'
        // name) still shows.
        if (visibleOnly && ((r2 > r1 && sheet.hiddenRows.has(r)) || (c2 > c1 && sheet.hiddenCols.has(c)))) continue;
        const cell = sheet.cells.get(`${r},${c}`);
        if (cell && cell[1] !== null) return null; // a formula with no value saved
        const err = sheet.errors.get(`${r},${c}`);
        out.push({ v: cell ? cell[0] : null, fmt: this.wb.style(sheet.name, r, c), ...(err ? { err } : {}) });
      }
    }
    return out.length ? out : null;
  }
  resolveRef(f: string, multi = false): [Val[], string | null] {
    const parts = this.parts(f);
    if (multi && parts.length === 1) {
      let sp: ReturnType<typeof splitRef> | null = null;
      try { sp = splitRef(parts[0].trim()); } catch (e) { if (!(e instanceof FormulaError)) throw e; }
      if (sp && sp[0] !== null && sp[3] > sp[1] && sp[4] > sp[2] && (sp[3] - sp[1] + 1) * (sp[4] - sp[2] + 1) <= 100000) {
        const [sheet, r1, c1, r2, c2] = sp as [string, number, number, number, number];
        let rows: Val[][] = [];
        for (let r = r1; r <= r2; r++) { const row: Val[] = []; for (let c = c1; c <= c2; c++) row.push(this.wb.value(sheet, r, c)); rows.push(row); }
        if (r2 - r1 < c2 - c1) rows = rows[0].map((_, k) => rows.map((row) => row[k]));
        for (let lvl = 0; lvl < rows[0].length - 1; lvl++) { let last: Val = null; for (const row of rows) { if (row[lvl] === null || row[lvl] === "") row[lvl] = last; last = row[lvl]; } }
        this.usedFormulaFallback = true;
        return [rows.map((row) => row.map(jstr).filter((x) => x).join(" ")), null];
      }
    }
    const vals: Val[] = []; let fmt: string | null = null;
    for (const part of parts) {
      let sp;
      try { sp = splitRef(part.trim()); } catch (e) { if (!(e instanceof FormulaError)) throw e; this.warnings.push(`cannot resolve reference ${pyrepr(part)}`); continue; }
      const [sheet, r1, c1, r2, c2] = sp;
      if (sheet === null) { this.warnings.push(`reference without sheet ${pyrepr(part)}`); continue; }
      if ((r2 - r1 + 1) * (c2 - c1 + 1) > 100000) { this.warnings.push(`reference too large ${pyrepr(part)}`); continue; }
      for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) {
        vals.push(this.wb.value(sheet, r, c));
        if (fmt === null) { const st = this.wb.style(sheet, r, c); if (st !== "General") fmt = st; }
      }
    }
    this.usedFormulaFallback = true;
    return [vals, fmt];
  }

  convert(): { types: string[]; option: Obj; warnings: string[] } {
    const ch = this.chartEl, pa = ch.find(C + "plotArea")!;
    const groups = pa.children.filter((g) => GROUP_TAGS.includes(local(g.tag)));
    for (const ax of pa.children) { const t = local(ax.tag); if (AX_TAGS.includes(t)) this.axes.set(ax.findtext(C + "axId") || _v(ax, C + "axId", null), [t, ax]); }
    this.dispBlanks = _v(ch, C + "dispBlanksAs", "gap");
    this.option = { backgroundColor: this.chartBg(), textStyle: { fontFamily: "Calibri, 'Microsoft YaHei', 'PingFang SC', sans-serif" }, tooltip: { trigger: "item" }, series: [] };
    const types: string[] = [], allSeries: El[] = [];
    for (const g of groups) {
      const t = local(g.tag); types.push(t);
      const sers = g.findall(C + "ser").map((s, i) => [s, i] as [El, number]).sort((a, b) => (_v(a[0], C + "order", 0, "int") - _v(b[0], C + "order", 0, "int")) || a[1] - b[1]).map((x) => x[0]);
      pushAll(allSeries, sers);
      const name = "g_" + (ALIAS_FN[t] ?? t);
      let fn = (this as any)[name];
      if (!fn) { this.warnings.push(`${t} is not supported — rendered as line chart`); fn = this.g_lineChart; }
      if (t.endsWith("3DChart")) this.warnings.push(`${t}: 3-D rendered as 2-D`);
      fn.call(this, g, sers);
    }
    this.finalizeErrbars();
    pushAll(this.option.series, this.trendPending);
    this.autoScale();
    let auto: string | null = null;
    if (allSeries.length === 1) auto = this.seriesName(allSeries[0], 0); else if (allSeries.length) auto = "Chart Title";
    const t = _bool(ch, C + "autoTitleDeleted") ? null : this.title(ch.find(C + "title"), this.modern ? 14.0 : 18.0, auto);
    if (t) {
      this.option.title = { text: t[0], left: "center", top: 6, textStyle: t[1] };
      const mxy = manualXY(ch.find(C + "title"));
      if (mxy) [this.option.title.left, this.option.title.top] = mxy;
    }
    this.legend(ch.find(C + "legend"));
    // Ingot: a surface chart's legend is its value bands (the visual map), not its series.
    if (this.surface) this.option.legend = { show: false };
    // Ingot: a 3-D chart keeps its flat drawing, for where 3-D can't be drawn, and says how Excel views it.
    const solid = groups.map((g) => local(g.tag)).filter((t) => t.endsWith("3DChart"));
    if (solid.length === groups.length && solid.length) {
      const v = ch.find(C + "view3D"), g = groups[0];
      const kind = solid[0].replace("3DChart", "");
      this.option["x-3d"] = {
        kind, rotX: _v(v, C + "rotX", kind === "pie" ? 30 : 15, "int"), rotY: _v(v, C + "rotY", kind === "pie" ? 0 : 20, "int"),
        perspective: _v(v, C + "perspective", 30, "int"), rAngAx: _bool(v, C + "rAngAx", kind === "bar"), depth: _v(v, C + "depthPercent", 100, "int"),
        grouping: _v(g, C + "grouping", "standard"), bar: _v(g, C + "barDir", "col"), shape: _v(g, C + "shape", "box"),
        wireframe: _bool(g, C + "wireframe", false), gapDepth: _v(g, C + "gapDepth", 150, "int"), gapWidth: _v(g, C + "gapWidth", 150, "int"),
        series: g.findall(C + "axId").length > 2,
      };
    }
    if (!this.option.legend.show && this.autoNames.size) {
      for (const s of this.option.series) {
        if (this.autoNames.has(s.name)) s.name = "";
        if (s.type === "radar") for (const d of s.data || []) if (this.autoNames.has(d.name)) d.name = "";
      }
    }
    this.option.series.forEach((s: Obj, i: number) => {
      const code = this.tipFmt.get(s);
      if (Array.isArray(code)) this.formats.push({ path: `series.${i}.tooltip`, formatCode: code[1], tooltip: true, date: true, serial: this.wb.date1904 ? 1904 : 1900 });
      else if (code) this.formats.push({ path: `series.${i}.tooltip`, formatCode: code, tooltip: true });
    });
    if (!groups.some((g) => local(g.tag).endsWith("3DChart"))) this.drawLevels();
    if (this.xaxes.length) this.option.xAxis = this.xaxes.length > 1 ? this.xaxes : this.xaxes[0];
    if (this.yaxes.length) this.option.yAxis = this.yaxes.length > 1 ? this.yaxes : this.yaxes[0];
    if (this.xaxes.length || this.yaxes.length) {
      const top = "title" in this.option ? 50 : 24;
      const leg = this.option.legend || {};
      const grid: Obj = { left: 16, right: 24, top, bottom: 16, containLabel: true };
      if (leg.show) {
        const pos = leg._pos;
        if (pos === "b") grid.bottom = 40; else if (pos === "t") grid.top = top + 28; else if (pos === "r" || pos === "tr") grid.right = 130; else if (pos === "l") grid.left = 130;
      }
      for (const ax of this.yaxes) if (ax.name) grid[ax.position === "right" ? "right" : "left"] += 28;
      if (this.xaxes.some((ax) => ax.name)) grid.bottom += 24;
      this.option.grid = grid;
      this.option.tooltip = { trigger: "axis", axisPointer: { type: types.some((x) => x.includes("bar")) ? "shadow" : "line" } };
      if (types.some((x) => x === "scatterChart" || x === "bubbleChart" || x.startsWith("surface"))) this.option.tooltip = { trigger: "item" };
      if (this.surface) grid.right = this.surface;
    }
    if ("legend" in this.option) delete this.option.legend._pos;
    if (this.formats.length) this.option["x-numFmt"] = this.formats;
    return { types, option: this.option, warnings: this.warnings };
  }
  /** Ingot: notes that an axis's categories have several levels, for drawLevels. */
  noteLevels(sers: El[], catId: string | null, dim: "x" | "y", idx: number) {
    const ax = this.axes.get(catId)?.[1] ?? null;
    if (this.levelAxes.has(`${dim}${idx}`) || _bool(ax, C + "noMultiLvlLbl")) return;
    const cat = sers.map((s) => s.find(C + "cat")).find((c) => c);
    const deep = cat ? this.levels(cat) : null;
    if (deep?.outer.length) this.levelAxes.set(`${dim}${idx}`, deep);
  }
  /** Ingot: categories in several levels, as Excel draws them: the innermost along the axis, and each outer one in a row of
   *  its own past it, once for all the categories it covers, with lines between them. Each row is an axis of its own,
   *  with no series; `prepare` gives it its places and texts. Turned labels, and an axis at the top or right, keep each
   *  category's levels in one text. */
  drawLevels() {
    for (const [key, { inner, outer }] of this.levelAxes) {
      const dim = key[0] as "x" | "y", lst = dim === "x" ? this.xaxes : this.yaxes, ax = lst[Number(key.slice(1))];
      const n = ax?.data?.length ?? 0;
      if (!ax || ax.type !== "category" || !n || !ax.axisLabel.show || ax.axisLabel.rotate || ax.position === "top" || ax.position === "right") continue;
      ax["x-inner"] = Array.from({ length: n }, (_, i) => inner[i] ?? "");
      const size = ax.axisLabel.fontSize, row = pyRound(size * 1.3 + 6, 1);
      let offset = dim === "x" ? row + 4 : pyRound(maxOf(inner.map((t) => t.length), 1) * size * 0.6 + 14, 1);
      // Bars stand between the axis's ends; an area's first and last points are on them.
      const span = ax.boundaryGap === false ? [0, Math.max(n - 1, 1)] : [0, n], half = ax.boundaryGap === false ? 0.5 : 0;
      let last = ax;
      outer.forEach((texts, level) => {
        const groups: [number, number, string][] = [];
        // A new one starts where its text changes, or where one further out does.
        const same = (a: number, b: number) => outer.slice(level).every((o) => o[a] === o[b]);
        for (let i = 0; i < n; i++) {
          if (i && same(i, i - 1)) groups[groups.length - 1][1] = i + 1;
          else groups.push([i, i + 1, texts[i] ?? ""]);
        }
        const at = (v: number) => Math.min(Math.max(v - half, span[0]), span[1]);
        last = { type: "value", min: span[0], max: span[1], position: dim === "x" ? "bottom" : "left", offset, silent: true, ...(ax.inverse ? { inverse: true } : {}),
          axisLine: { show: false }, splitLine: { show: false }, axisTick: { show: true, length: dim === "x" ? row : pyRound(size * 1.6, 1), lineStyle: { color: ax.axisLine.lineStyle.color } },
          axisLabel: { show: true, color: ax.axisLabel.color, fontSize: size, margin: 4, hideOverlap: true, ...(dim === "y" ? { rotate: 90 } : {}) },
          "x-groups": groups.map(([a, b, t]) => [at(a), at(b), t]) };
        lst.push(last);
        offset = pyRound(offset + row, 1);
      });
      // The axis's title goes past them all.
      for (const k of ["name", "nameLocation", "nameTextStyle", "nameGap", "nameMoveOverlap"]) if (k in ax) { last[k] = ax[k]; delete ax[k]; }
    }
  }
  chartBg() { const sp = this.root.find(C + "spPr"); if (noFill(sp)) return "transparent"; return fillColor(sp, this.theme) || "#FFFFFF"; }
  autoColor(i: number): string {
    const acc = ["accent1", "accent2", "accent3", "accent4", "accent5", "accent6"];
    const base = this.theme[acc[i % 6]] ?? "4472C4"; const r = Math.floor(i / 6);
    if (r === 0) return "#" + base.toUpperCase();
    const e = new El(A + "srgbClr", { val: base });
    if (r % 2 === 1) e.children.push(new El(A + "lumMod", { val: "60000" }));
    else { e.children.push(new El(A + "lumMod", { val: "80000" })); e.children.push(new El(A + "lumOff", { val: "20000" })); }
    return resolveColor(e, this.theme)!;
  }
  seriesColor(ser: El): string { const sp = ser.find(C + "spPr"); return fillColor(sp, this.theme) || this.autoColor(_v(ser, C + "idx", 0, "int")); }
  seriesLine(ser: El): [string, number | null, boolean, string | null] {
    const [col, w, nol, dash] = lineProps(ser.find(C + "spPr"), this.theme);
    return [col || this.autoColor(_v(ser, C + "idx", 0, "int")), w, nol, dash];
  }
  seriesName(ser: El, i: number) {
    const tx = ser.find(C + "tx");
    if (tx) { const [text] = this.richText(tx); if (text) return text; }
    const nm = `Series${_v(ser, C + "idx", i, "int") + 1}`;
    this.autoNames.add(nm);
    return nm;
  }
  // Ingot: ECharts hangs a line's labels on its point symbols, so a line or area with no markers keeps tiny ones.
  labelPoints(e: Obj) {
    if (e.symbol === "none") Object.assign(e, { symbol: "circle", symbolSize: 0.1, showSymbol: true, showAllSymbol: true });
  }
  tip(e: Obj, lab: Obj | null, fmt: string | null, axisFmt: string | null, skip: boolean) {
    if (skip) return;
    const ok = (c: string | null | undefined) => (c && c !== "General" ? c : null);
    const code = (lab && lab._fmt) || ok(fmt) || ok(axisFmt);
    if (code && !isDateFormat(code)) this.tipFmt.set(e, code);
  }
  axisFor(axId: string | null, dim: "x" | "y", kind: string, o: { categories?: string[]; catFmt?: string | null; valFmt?: string | null; percent?: boolean; boundaryGap?: boolean } = {}): number {
    if (this.axmap.has(axId)) return this.axmap.get(axId)![1];
    const lst = dim === "x" ? this.xaxes : this.yaxes;
    const ent = this.axes.get(axId); const ax = ent ? ent[1] : null;
    // openpyxl ≥3.1 writes neither <c:delete> nor <c:tickLblPos>; Excel then hides the axis (XlsxWriter writes tickLblPos → shown).
    const implicitHide = !!ax && this.excelCompat && !ax.find(C + "delete") && !ax.find(C + "tickLblPos");
    const deleted = ax ? _bool(ax, C + "delete", implicitHide) : true;
    if (implicitHide)
      this.warnings.push(`axis ${axId}: no <c:delete> element — Excel hides such axes (typical openpyxl ≥3.1 output); labels hidden to match Excel`);
    const e: Obj = {};
    const font = this.font(ax ? ax.find(C + "txPr") : null, this.baseFont.fontSize * 3 / 4);
    e.axisLabel = { show: !deleted && _v(ax, C + "tickLblPos", "nextTo") !== "none", color: font.color, fontSize: font.fontSize };
    let rot: number | null = null;
    if (ax) { const bp = ax.find(`${C}txPr/${A}bodyPr`); if (bp && bp.get("rot") !== undefined && bp.get("rot") !== "-60000000") { rot = -parseInt(bp.get("rot")!, 10) / 60000; if (rot) e.axisLabel.rotate = rot; } }
    let lineCol = this.modern ? "#D9D9D9" : "#868686"; let axisLineShow = false;
    let lineW: number | null = null;
    if (ax) { const [c, w, nol] = lineProps(ax.find(C + "spPr"), this.theme); lineW = w; if (c) lineCol = c; axisLineShow = !nol && !deleted; }
    e.axisLine = { show: axisLineShow, lineStyle: { color: lineCol, ...(lineW && lineW > 1.5 ? { width: lineW } : {}) } };
    const majorTick = _v(ax, C + "majorTickMark", this.modern ? "none" : "out");
    e.axisTick = { show: !deleted && majorTick !== "none", inside: majorTick === "in", lineStyle: { color: lineCol } };
    if (kind === "category") e.axisTick.alignWithLabel = true;
    const mg = ax ? ax.find(C + "majorGridlines") : null; const gcol = this.modern ? "#D9D9D9" : "#878787";
    if (mg) { const [c, w, , dash] = lineProps(mg.find(C + "spPr"), this.theme); e.splitLine = { show: true, lineStyle: { color: c || gcol, ...(w ? { width: w } : {}), ...(dash ? { type: dash } : {}) } }; }
    else e.splitLine = { show: false };
    if (ax && ax.find(C + "minorGridlines")) { e.minorSplitLine = { show: true, lineStyle: { color: "#F2F2F2" } }; e.minorTick = { show: false }; }
    const title = ax ? this.title(ax.find(C + "title"), 10.0, null) : null;
    if (title) { e.name = title[0]; e.nameLocation = "middle"; e.nameTextStyle = { ...title[1] }; e.nameGap = 8; e.nameMoveOverlap = true; } // Ingot: keep the title clear of wide labels like "$500,000.00"
    const scaling = ax ? ax.find(C + "scaling") : null;
    if (_v(scaling, C + "orientation", "minMax") === "maxMin") e.inverse = true;
    const pos = _v(ax, C + "axPos", null);
    if (kind === "category") {
      e.type = "category"; e.data = o.categories || []; e.boundaryGap = o.boundaryGap ?? true;
      const skip = _v(ax, C + "tickLblSkip", null, "int");
      if (skip) e.axisLabel.interval = skip - 1; else if (o.categories && o.categories.length && !rot) e.axisLabel.interval = "auto";
    } else if (kind === "time") {
      e.type = "time"; e.boundaryGap = false; e.axisLabel.hideOverlap = true;
      if (o.catFmt) this.fmtHook(`${dim}Axis.${lst.length}.axisLabel`, o.catFmt, true);
    } else {
      e.type = "value";
      const lb = _v(scaling, C + "logBase", null, "float");
      if (lb) { e.type = "log"; e.logBase = lb; }
      let mn = _v(scaling, C + "min", null, "float"), mx = _v(scaling, C + "max", null, "float");
      if (o.percent) { mn = mn === null ? 0 : mn * 100; mx = mx === null ? 100 : mx * 100; }
      if (mn !== null) e.min = mn;
      if (mx !== null) e.max = mx;
      const mu = _v(ax, C + "majorUnit", null, "float");
      if (mu) e.interval = mu * (o.percent ? 100 : 1);
      e.scale = false;
      if (!lb && !o.percent) this.autoAxes.push([dim, lst.length, mx, mu, mn]);
      const nf = ax ? ax.find(C + "numFmt") : null; let code: string | null = null;
      if (nf && (nf.get("sourceLinked") === "0" || nf.get("sourceLinked") === "false")) code = nf.get("formatCode") ?? null;
      else if (o.valFmt) code = o.valFmt;
      if (o.percent) e.axisLabel.formatter = "{value}%";
      else if (code && isDateFormat(code)) { this.fmtHook(`${dim}Axis.${lst.length}.axisLabel`, code, true, true); this.dateAxes.set(`${dim}${lst.length}`, code); }
      else if (code && code !== "General") this.fmtHook(`${dim}Axis.${lst.length}.axisLabel`, code);
      if (dim === "y" && (pos === "r" || lst.length >= 1)) e.position = lst.length >= 1 ? "right" : "left";
      if (dim === "x" && (pos === "t" || xOccupied(lst))) e.position = "top";
    }
    if (dim === "x" && kind !== "value" && (pos === "t" || xOccupied(lst))) e.position = "top";
    if (dim === "x" && lst.length && !("position" in e)) e.position = "bottom";
    lst.push(e);
    const idx = lst.length - 1; this.axmap.set(axId, [dim, idx]); return idx;
  }
  fmtHook(path: string, code: string, date = false, serial = false) {
    const h: Obj = { path, formatCode: code };
    if (date) h.date = true;
    if (serial) h.serial = this.wb.date1904 ? 1904 : 1900;
    this.formats.push(h);
  }
  /** Excel's automatic value-axis minimum (see converter.py _auto_scale). */
  autoScale() {
    for (const [dim, idx, mxFixed, mu, mnFixed] of this.autoAxes) {
      let vals: any[] = [], all: any[] = [];
      for (const s of this.option.series) {
        if ((s[dim + "AxisIndex"] ?? 0) !== idx) continue;
        const v = this.axisVals(s, dim); pushAll(all, v);
        if (!s.stack) pushAll(vals, v);
      }
      vals = vals.filter((v) => typeof v === "number" && isFinite(v));
      all = all.filter((v) => typeof v === "number" && isFinite(v));
      const ax = (dim === "x" ? this.xaxes : this.yaxes)[idx];
      if (!all.length) continue;
      // Ingot: Excel's automatic scale. The ends get 5% of the range as headroom (an automatic minimum only below
      // zero), then the ends round out to whole steps of the smallest 1, 2 or 5 times a power of ten that needs no
      // more than 10 of them. Stacked series add up, so ECharts sizes those itself, with the headroom.
      const stacked = all.length !== vals.length;
      if (stacked) { ax.boundaryGap = [mnFixed === null && minOf(all) < 0 ? "5%" : "0%", mxFixed === null && maxOf(all) > 0 ? "5%" : "0%"]; }
      let lo = minOf((stacked ? all : vals)), hi = maxOf((stacked ? all : vals));
      if (mxFixed !== null) hi = Math.max(hi, mxFixed);
      // A minimum of zero unless the values sit in the top sixth of the range (Excel's 5/6 rule).
      let mn: number | null = null;
      if (mnFixed !== null) mn = mnFixed;
      else if (lo > 0 && lo > hi * 5 / 6 && hi > lo) mn = lo - (hi - lo) / 2;
      else if (hi < 0 && hi < lo * 5 / 6 && hi > lo) { ax.scale = true; continue; }
      else mn = Math.min(0, lo);
      if (stacked) { if (mnFixed === null && mn !== Math.min(0, lo)) { if (mu) ax.min = sig(Math.floor(mn / mu) * mu); else ax.scale = true; } continue; }
      let top = mxFixed ?? Math.max(hi, 0), bottom = mn;
      if (mxFixed === null && hi > 0) top = hi + (hi - Math.min(lo, mn)) * 0.05;
      if (mnFixed === null && lo < 0) bottom = lo - (Math.max(hi, 0) - lo) * 0.05;
      if (!(top > bottom)) continue;
      let unit = mu ?? 0;
      if (!unit) {
        const p10 = Math.pow(10, Math.floor(Math.log10((top - bottom) / 10)));
        const steps = (u: number) => (mxFixed ?? Math.ceil(top / u - 1e-9) * u) / u - (mnFixed ?? Math.floor(bottom / u + 1e-9) * u) / u;
        unit = [1, 2, 5, 10, 20].map((m) => m * p10).find((u) => steps(u) <= 10 + 1e-9) ?? 20 * p10;
      }
      ax.interval = unit;
      ax.min = mnFixed ?? sig(Math.floor(bottom / unit + 1e-9) * unit);
      ax.max = mxFixed ?? sig(Math.ceil(top / unit - 1e-9) * unit);
    }
  }
  axisVals(s: Obj, dim: string): any[] {
    const d = s.data || [], out: any[] = [], t = s.type;
    if (t === "custom") {
      const enc: number[] = (s.encode || {})[dim] || [];
      for (let p of d) { p = p !== null && typeof p === "object" && !Array.isArray(p) ? p.value : p; if (Array.isArray(p)) for (const k of enc) if (k < p.length) out.push(p[k]); }
      return out;
    }
    const catDim = t === "bar" ? (this.barDim.get(s) ?? "x") : "x";
    for (let p of d) {
      p = p !== null && typeof p === "object" && !Array.isArray(p) ? p.value : p;
      if (Array.isArray(p)) { if ((t === "scatter" || t === "line") && p.length >= 2) out.push(dim === "x" ? p[0] : p[1]); }
      else if ((t === "bar" || t === "line") && dim !== catDim) out.push(p);
    }
    return out;
  }
  labels(group: El, ser: El, kind: string, fmt: string | null): Obj | null {
    let d = ser.find(C + "dLbls"); if (!d) d = group.find(C + "dLbls");
    if (!d || _bool(d, C + "delete")) return null;
    const fl: Obj = {}; for (const k of ["showVal", "showPercent", "showCatName", "showSerName", "showLegendKey"]) fl[k] = _bool(d, C + k);
    let rng: (string | null)[] | null = null;
    if ([...d.iter(C15 + "showDataLabelsRange")].some((x) => x.get("val") === "1" || x.get("val") === "true")) {
      const cache = ser.iter(C15 + "dlblRangeCache").next().value;
      if (cache) {
        const n = Math.min(_v(cache, C + "ptCount", 0, "int"), MAX_POINTS); rng = new Array(n).fill(null);
        for (const pt of cache.findall(C + "pt")) { const k = parseInt(pt.get("idx")!, 10); if (k < n) { const t = pt.findtext(C + "v"); rng[k] = t == null ? null : t.replace(/\r\n?/g, "\n"); } }
      }
    }
    // Ingot: labels from a cell range ([CELLRANGE]) work for every chart kind, not only scatter, and keep their dLblPos.
    // Single points can also show or hide their own label (c:dLbl), even when the series shows none.
    const sep = d.findtext(C + "separator") || ", ";
    const partsOf = (f: Obj) => {
      const parts: string[] = [];
      if (f.showSerName) parts.push("{a}");
      if (f.showCatName) parts.push("{b}");
      if (f.showVal) parts.push(kind === "scatter" ? "{@[1]}" : "{c}");
      if (f.showPercent && kind === "pie") parts.push("{d}%");
      return parts.join(sep);
    };
    const pts = new Map<number, string | null>();
    if (ser.find(C + "dLbls") === d) for (const dl of d.findall(C + "dLbl")) {
      const k = _v(dl, C + "idx", -1, "int"); if (k < 0) continue;
      if (_bool(dl, C + "delete")) { pts.set(k, null); continue; }
      if (dl.find(C + "tx") || !dl.find(C + "showVal")) continue;
      const pf: Obj = {}; for (const key of ["showVal", "showPercent", "showCatName", "showSerName"]) pf[key] = _bool(dl, C + key);
      pts.set(k, partsOf(pf) || null);
    }
    const shown = rng !== null || !!(fl.showVal || fl.showPercent || fl.showCatName || fl.showSerName);
    if (!shown && ![...pts.values()].some((x) => x !== null)) return null;
    const font = this.font(d.find(C + "txPr"), this.baseFont.fontSize * 3 / 4);
    const lab: Obj = { show: shown, formatter: shown ? partsOf(fl) : "", color: font.color, fontSize: font.fontSize };
    if (rng !== null) { lab._range = rng; lab._sep = sep; }
    if (pts.size) lab._pts = pts;
    const pos = _v(d, C + "dLblPos", null);
    const pmap: Obj = { outEnd: "top", inEnd: "insideTop", ctr: "inside", inBase: "insideBottom", t: "top", b: "bottom", l: "left", r: "right", bestFit: "outside" };
    if (kind === "pie") lab.position = ({ outEnd: "outside", bestFit: "outside", inEnd: "inside", ctr: "inside" } as Obj)[pos] ?? "outside";
    // Ingot: stacked horizontal bars use the horizontal positions too, centred by default as in Excel.
    else if (kind === "hbar" || kind === "stackhbar") lab.position = ({ outEnd: "right", inEnd: "insideRight", ctr: "inside", inBase: "insideLeft" } as Obj)[pos] ?? (kind === "hbar" ? "right" : "inside");
    else if (kind === "stackbar") lab.position = pmap[pos] ?? "inside";
    else lab.position = pmap[pos] ?? (kind === "line" || kind === "scatter" ? "right" : "top");
    const nf = d.find(C + "numFmt");
    const code = nf && (nf.get("sourceLinked") === "0" || nf.get("sourceLinked") === "false") ? nf.get("formatCode") ?? null : fmt;
    if (code && code !== "General" && (fl.showVal || [...pts.values()].some((x) => x?.includes("{c}"))) && kind !== "scatter") lab._fmt = code;
    return lab;
  }
  // Ingot: gives each point its own label: text from the cell range (then any other parts Excel shows),
  // or the point's own c:dLbl settings.
  rangeLabels(e: Obj, lab: Obj) {
    const rng: (string | null)[] | undefined = lab._range, sep: string = lab._sep, pts: Map<number, string | null> | undefined = lab._pts;
    delete lab._range; delete lab._sep; delete lab._pts;
    if (rng === undefined && pts === undefined) return;
    const rest: string = lab.formatter, code: string | undefined = lab._fmt; delete lab._fmt;
    const fill = (f: string, raw: any) => {
      const y = Array.isArray(raw) ? raw[1] : raw;
      if (code && f.includes("{c}") && isNum(y)) return f.split("{c}").join(formatNumber(y, code));
      return Array.isArray(raw) ? f.split("{c}").join("{@[1]}") : f; // a point on a date axis is [date, value]
    };
    if (rng !== undefined) lab.formatter = "";
    e.data = (e.data as any[]).map((v, k) => {
      const isObj = v !== null && typeof v === "object" && !Array.isArray(v);
      const item: Obj = isObj ? { ...v } : { value: v };
      let f: string | null;
      if (pts?.has(k)) f = pts.get(k)!;
      else if (rng === undefined) f = lab.show ? rest : null;
      else f = rest;
      if (rng !== undefined && f !== null) { const text = k < rng.length && rng[k] !== null ? rng[k]! : ""; f = [text, f].filter((x) => x !== "").join(sep); }
      const kept = rng === undefined && f === rest && item.label?.formatter !== undefined; // percentLabels already set it
      item.label = f === null ? { ...(item.label || {}), show: false } : { ...(item.label || {}), show: true, formatter: kept ? item.label.formatter : fill(f, item.value) };
      return item;
    });
  }
  applyLabelFmt(s: Obj) {
    const lab = s.label; if (!lab || !("_fmt" in lab)) return;
    const code = lab._fmt; delete lab._fmt;
    if (lab.formatter === "{c}") {
      s.data = s.data.map((v: any) => {
        const isObj = v !== null && typeof v === "object" && !Array.isArray(v);
        const raw = isObj ? v.value : v; const item: Obj = isObj ? { ...v } : { value: v };
        if (raw !== null && raw !== undefined) { item.label = item.label || {}; item.label.formatter = formatNumber(raw, code); }
        return item;
      });
    } else this.fmtHook(`series.${this.option.series.length - 1}.label`, code);
  }
  categories(sers: El[], axId: string | null): [string[], (number | null)[] | null, string] {
    let cats: Val[] = [], fmt: string | null = null;
    for (const s of sers) { [cats, fmt] = this.readData(s.find(C + "cat")); if (cats.length) break; }
    const n = maxOf(sers.map((s) => this.readData(s.find(C + "val"))[0].length), cats.length);
    const ent = this.axes.get(axId); const tag = ent ? ent[0] : "catAx"; const ax = ent ? ent[1] : null;
    const nf = ax ? ax.find(C + "numFmt") : null;
    if (nf && (nf.get("sourceLinked") === "0" || nf.get("sourceLinked") === "false")) fmt = nf.get("formatCode") || fmt;
    const numeric = cats.length > 0 && cats.every((c) => c === null || isNum(c));
    let dates: (number | null)[] | null = null, labels: string[];
    if (numeric && (isDateFormat(fmt) || tag === "dateAx")) { dates = cats as any; labels = cats.map((c) => (c !== null ? formatDate(c as number, fmt || "yyyy-mm-dd", this.wb.date1904) : "")); }
    else if (numeric) labels = cats.map((c) => formatNumber(c, fmt));
    else labels = cats.map(jstr);
    if (!labels.length) labels = Array.from({ length: n }, (_, i) => String(i + 1));
    while (labels.length < n) labels.push(String(labels.length + 1));
    return [labels, dates, tag];
  }
  values(ser: El, tag = "val"): [(number | null)[], string | null] {
    const [vals, fmt] = this.readData(ser.find(C + tag));
    const out = vals.map((v): number | null => {
      if (typeof v === "boolean") v = v ? 1 : 0;
      if (typeof v === "string") { const t = v.trim(); const x = t === "" ? NaN : Number(t); v = isNaN(x) ? null : x; }
      if (Array.isArray(v)) v = null;
      if (v === null && this.dispBlanks === "zero") v = 0;
      if (isNum(v)) v = Number.isInteger(v) && Math.abs(v) < 1e15 ? v : Number(v.toPrecision(12));
      return v as number | null;
    });
    return [out, fmt];
  }
  catValAxes(g: El): [string | null, string | null] { const ids = g.findall(C + "axId").map((a) => a.get("val") ?? null); return [ids[0] ?? null, ids[1] ?? null]; }
  percentLabels(e: Obj, lab: Obj, orig: (number | null)[], fmt: string | null) {
    const code = lab._fmt || fmt; delete lab._fmt;
    if (lab.formatter === "{c}") {
      const n = Math.min(e.data.length, orig.length); const data: Obj[] = [];
      for (let k = 0; k < n; k++) {
        const v = e.data[k]; const isObj = v !== null && typeof v === "object" && !Array.isArray(v);
        const item: Obj = isObj ? { ...v } : { value: v };
        if (orig[k] !== null) item.label = { formatter: formatNumber(orig[k], code) };
        data.push(item);
      }
      e.data = data;
    } else lab.formatter = lab.formatter.split("{c}").join("{c}%");
  }
  // Ingot: a point with no fill (the hidden half of a gauge doughnut) is drawn transparent.
  dpts(s: El) { const out = new Map<number, string>(); for (const dp of s.findall(C + "dPt")) { const sp = dp.find(C + "spPr"); const c = noFill(sp) ? "transparent" : fillColor(sp, this.theme); if (c) out.set(_v(dp, C + "idx", 0, "int"), c); } return out; }
  percentTotals(valsAll: [(number | null)[], any][], n: number) {
    return Array.from({ length: n }, (_, i) => valsAll.reduce((a, [v]) => a + (i < v.length && v[i] !== null ? Math.abs(v[i]!) : 0), 0));
  }

  g_barChart(g: El, sers: El[]) {
    const horizontal = _v(g, C + "barDir", "col") === "bar", grouping = _v(g, C + "grouping", "clustered");
    const [catId, valId] = this.catValAxes(g);
    const [labels] = this.categories(sers, catId);
    const [cdim, vdim]: ["x" | "y", "x" | "y"] = horizontal ? ["y", "x"] : ["x", "y"];
    const valsAll = sers.map((s) => this.values(s));
    const valFmt = valsAll.find(([, f]) => f)?.[1] ?? null;
    const percent = grouping === "percentStacked";
    const ci = this.axisFor(catId, cdim, "category", { categories: labels });
    this.noteLevels(sers, catId, cdim, ci);
    const vi = this.axisFor(valId, vdim, "value", { valFmt, percent });
    const gap = _v(g, C + "gapWidth", 150, "int") / 100;
    const stacked = grouping === "stacked" || grouping === "percentStacked";
    const overlap = _v(g, C + "overlap", stacked ? 100 : 0, "int");
    const nbars = stacked ? 1 : Math.max(1, sers.length);
    const totals = percent ? this.percentTotals(valsAll, labels.length) : null;
    const vary = _bool(g, C + "varyColors") && sers.length === 1;
    const stackId = `stack${this.option.series.length}`;
    const accP: number[] = new Array(labels.length).fill(0), accN: number[] = new Array(labels.length).fill(0);
    sers.forEach((s, i) => {
      let [vals, fmt] = valsAll[i];
      const orig = vals;
      const color = this.seriesColor(s);
      if (percent) vals = vals.map((v, j) => (v === null || !totals![j] ? null : pyRound(v / totals![j] * 100, 6)));
      const it: Obj = { color };
      const [col, w, nol] = lineProps(s.find(C + "spPr"), this.theme);
      if (col && !nol) { it.borderColor = col; it.borderWidth = w || 1; }
      if (noFill(s.find(C + "spPr"))) it.color = "transparent";
      const e: Obj = { name: this.seriesName(s, i), type: "bar", data: vals, itemStyle: it, [horizontal ? "xAxisIndex" : "yAxisIndex"]: vi, [horizontal ? "yAxisIndex" : "xAxisIndex"]: ci };
      if (stacked) e.stack = stackId;
      if (i === 0 || !stacked) { e.barCategoryGap = pct(gap / (nbars + gap) * 100); e.barGap = `${jnum(-overlap)}%`; }
      const dp = this.dpts(s);
      if (vary || dp.size) e.data = vals.map((v, j) => ({ value: v, itemStyle: { color: dp.get(j) || (vary ? this.autoColor(j) : color) } }));
      const lab = this.labels(g, s, horizontal ? (stacked ? "stackhbar" : "hbar") : stacked ? "stackbar" : "bar", fmt);
      this.tip(e, lab, fmt, valFmt, percent);
      if (lab) { e.label = lab; if (percent) this.percentLabels(e, lab, orig, fmt); this.rangeLabels(e, lab); }
      this.option.series.push(e);
      this.barDim.set(e, cdim);
      this.applyLabelFmt(e);
      let centers: (number | null)[] = vals.slice();
      if (stacked) centers = vals.map((v, j) => {
        if (!isNum(v) || j >= accP.length) return v;
        if (v >= 0) { accP[j] += v; return accP[j]; }
        accN[j] += v; return accN[j];
      });
      const idx = vals.map((_, j) => j);
      this.errBars(s, e, idx, vals, centers, "cat", horizontal);
      this.trendlines(s, e, idx.map((j) => j + 1), vals, color, true);
    });
  }
  marker(s: El, groupDefault: boolean, i: number): [string, number, string | null] | null {
    const m = s.find(C + "marker"); const sym = _v(m, C + "symbol", null);
    if (sym === "none") return null;
    if (sym === null && !groupDefault) return null;
    const size = _v(m, C + "size", 5, "int");
    const shape = sym === null || sym === "auto" ? (this.modern ? "circle" : LEGACY_MARKERS[_v(s, C + "idx", i, "int") % LEGACY_MARKERS.length]) : (SYMBOLS[sym] ?? "circle");
    let col = m ? fillColor(m.find(C + "spPr"), this.theme) : null;
    if (m && noFill(m.find(C + "spPr")) && lineProps(m.find(C + "spPr"), this.theme)[2]) col = "transparent";
    return [shape, pyRound(size * 4 / 3 + 1, 1), col];
  }
  // Ingot: high-low lines and up/down bars (stock charts, and line charts that turn them on).
  g_lineChart(g: El, sers: El[], area = false) {
    const n0 = this.option.series.length;
    this.lineCore(g, sers, area);
    if (!area) this.stockExtras(g, n0);
  }
  stockExtras(g: El, n0: number) {
    const hl = g.find(C + "hiLowLines"), ud = g.find(C + "upDownBars");
    if (!hl && !ud) return;
    const ss = this.option.series.slice(n0).filter((x: Obj) => x.type === "line");
    if (ss.length < 2) return;
    const pt = (x: Obj, k: number): [any, any] => {
      let p = x.data[k]; if (p !== null && typeof p === "object" && !Array.isArray(p)) p = p.value;
      return Array.isArray(p) ? [p[0], p[1]] : [k, p];
    };
    const n = maxOf(ss.map((x: Obj) => x.data.length));
    const time = ss.some((x: Obj) => x.data.some((p: any) => Array.isArray(p)));
    const base: Obj = { name: ss[0].name, type: "custom", xAxisIndex: ss[0].xAxisIndex ?? 0, yAxisIndex: ss[0].yAxisIndex ?? 0, silent: true, tooltip: { show: false } };
    if (hl) {
      const data: any[] = [];
      for (let k = 0; k < n; k++) {
        const ys = ss.map((x: Obj) => (k < x.data.length ? pt(x, k)[1] : null)).filter(isNum) as number[];
        if (ys.length >= 2) data.push([pt(ss[0], k)[0], ys[0], minOf(ys), maxOf(ys)]);
      }
      const [col, w] = lineProps(hl.find(C + "spPr"), this.theme);
      this.option.series.push({ ...base, "x-renderItem": "errorBar", "x-cfg": { dir: "v", cap: false, color: col || "#000000", width: w || 1 }, data, encode: { x: [0], y: [1, 2, 3] }, z: 1 });
    }
    if (ud) {
      const first = ss[0], last = ss[ss.length - 1], data: any[] = [];
      for (let k = 0; k < n; k++) {
        const o = k < first.data.length ? pt(first, k)[1] : null, c = k < last.data.length ? pt(last, k)[1] : null;
        if (isNum(o) && isNum(c)) data.push([pt(first, k)[0], o, c]);
      }
      const upEl = ud.find(C + "upBars"), downEl = ud.find(C + "downBars");
      const up = (upEl && fillColor(upEl.find(C + "spPr"), this.theme)) || "#FFFFFF", down = (downEl && fillColor(downEl.find(C + "spPr"), this.theme)) || "#000000";
      const [stroke] = lineProps((upEl ?? downEl)?.find(C + "spPr") ?? null, this.theme);
      this.option.series.push({ ...base, "x-renderItem": "upDown", "x-cfg": { up, down, stroke: stroke || "#000000", gap: _v(ud, C + "gapWidth", 150, "int") / 100, time }, data, encode: { x: [0], y: [1, 2] }, z: 3 });
    }
  }
  lineCore(g: El, sers: El[], area = false) {
    const grouping = _v(g, C + "grouping", "standard");
    const [catId, valId] = this.catValAxes(g);
    const [labels, dates, tag] = this.categories(sers, catId);
    const valsAll = sers.map((s) => this.values(s));
    const valFmt = valsAll.find(([, f]) => f)?.[1] ?? null;
    const percent = grouping === "percentStacked";
    let useTime = false;
    // Ingot: the value axis says whether the categories sit between its gridlines or on them, as Excel draws it.
    const vent = this.axes.get(valId), cross = vent ? _v(vent[1], C + "crossBetween", null) : null;
    const between = cross ? cross === "between" : !area;
    let ds: number[] = [];
    if (dates && tag === "dateAx") {
      ds = dates.filter((d) => d !== null) as number[];
      const steps = new Set<number>(); for (let k = 0; k + 1 < ds.length; k++) steps.add(pyRound(ds[k + 1] - ds[k], 6));
      useTime = steps.size > 1;
    }
    let ci: number;
    if (useTime) {
      let catFmt: string | null = null;
      const cent = this.axes.get(catId); const cnf = cent ? cent[1].find(C + "numFmt") : null;
      if (cnf && (cnf.get("sourceLinked") === "0" || cnf.get("sourceLinked") === "false") && cnf.get("formatCode")) catFmt = cnf.get("formatCode")!;
      else {
        for (const s of sers) { catFmt = this.readData(s.find(C + "cat"))[1]; if (catFmt) break; }
        if (!isDateFormat(catFmt)) catFmt = null;
      }
      ci = this.axisFor(catId, "x", "time", { catFmt: catFmt || "yyyy-mm-dd" });
      if (between && ds.length) {
        // Ingot: each date in the middle of its day, month or year, so the axis runs half of one past each end.
        const unit = cent ? _v(cent[1], C + "baseTimeUnit", "days") : "days", half = unit === "years" ? 182.625 : unit === "months" ? 15.22 : 0.5;
        this.xaxes[ci].min = isoLocal(serialToDate(minOf(ds) - half, this.wb.date1904));
        this.xaxes[ci].max = isoLocal(serialToDate(maxOf(ds) + half, this.wb.date1904));
      }
    } else ci = this.axisFor(catId, "x", "category", { categories: labels, boundaryGap: between });
    this.noteLevels(sers, catId, "x", ci);
    const vi = this.axisFor(valId, "y", "value", { valFmt, percent });
    const groupMarker = area ? false : _bool(g, C + "marker", !area);
    const stacked = grouping === "stacked" || grouping === "percentStacked";
    const totals = percent ? this.percentTotals(valsAll, labels.length) : null;
    const stackId = `stack${this.option.series.length}`;
    const drop = !!g.find(C + "dropLines");
    sers.forEach((s, i) => {
      let [vals, fmt] = valsAll[i];
      const orig = vals;
      if (percent) vals = vals.map((v, j) => (v === null || !totals![j] ? null : pyRound(v / totals![j] * 100, 6)));
      const data = useTime ? dates!.slice(0, vals.length).map((d, k) => [d !== null ? isoLocal(serialToDate(d, this.wb.date1904)) : null, vals[k]]) : vals;
      const e: Obj = { name: this.seriesName(s, i), type: "line", data, xAxisIndex: ci, yAxisIndex: vi };
      if (area) {
        const color = this.seriesColor(s);
        const [lc, w, nol] = lineProps(s.find(C + "spPr"), this.theme);
        e.areaStyle = { color, opacity: 1 };
        e.lineStyle = { width: nol || !lc ? 0 : w || 1, color: lc || color };
        e.itemStyle = { color }; e.showSymbol = false; e.symbol = "none";
        // Ingot: Excel draws areas behind columns and lines, but what's on the second axis over what's on the first.
        if (!vi) e.z = 1;
      } else {
        const [color, w, nol, dash] = this.seriesLine(s);
        e.itemStyle = { color };
        const ls: Obj = { color, width: w || (this.modern ? 2.25 * 4 / 3 : 2.67) };
        if (dash) ls.type = dash;
        if (nol) ls.width = 0;
        e.lineStyle = ls;
        const mk = this.marker(s, groupMarker, i);
        if (mk) { e.symbol = mk[0]; e.symbolSize = mk[1]; e.showSymbol = true; if (mk[2]) e.itemStyle.color = mk[2]; }
        else { e.showSymbol = false; e.symbol = "none"; }
        if (_bool(s, C + "smooth", false)) e.smooth = true;
      }
      if (stacked) e.stack = stackId;
      if (this.dispBlanks === "span") e.connectNulls = true;
      const lab = this.labels(g, s, "line", fmt);
      if (lab) this.labelPoints(e);
      this.tip(e, lab, fmt, valFmt, percent);
      if (lab) { if (useTime) { const tcode = lab._fmt; delete lab._fmt; lab.formatter = lab.formatter.split("{c}").join("{@[1]}"); if (tcode) this.fmtHook(`series.${this.option.series.length}.label`, tcode); } e.label = lab; if (percent && !useTime) this.percentLabels(e, lab, orig, fmt); this.rangeLabels(e, lab); }
      if (drop) e.markLine = { silent: true, symbol: "none", data: [] };
      this.option.series.push(e);
      if (!useTime) this.applyLabelFmt(e);
      const xs: any[] = useTime ? (data as any[]).map((d) => d[0]) : vals.map((_, j) => j);
      let centers: (number | null)[] = vals.slice();
      if (stacked) { let acc = 0; centers = vals.map((v) => { if (isNum(v)) { acc += v; return acc; } return v; }); }
      this.errBars(s, e, xs, vals, centers, "cat");
      if (!useTime) this.trendlines(s, e, vals.map((_, j) => j + 1), vals, e.itemStyle.color, true);
    });
  }
  g_areaChart(g: El, sers: El[]) { this.g_lineChart(g, sers, true); }
  g_pieChart(g: El, sers: El[], hole: number | null = null) {
    this.pieLike = true;
    if (!sers.length) return;
    const s0 = sers[0];
    if (sers.length > 1 && hole === null) { this.warnings.push("pie chart with several series: Excel only draws the first one"); sers = sers.slice(0, 1); }
    const [labels] = this.categories([s0], null);
    const first = _v(g, C + "firstSliceAng", 0, "int");
    const vary = _bool(g, C + "varyColors", true);
    const nRings = hole !== null ? sers.length : 1;
    const outer = 75, inner0 = outer * (hole || 0) / 100, ringW = (outer - inner0) / nRings;
    sers.slice(0, nRings).forEach((s, ri) => {
      const [vals, fmt] = this.values(s);
      const dp = this.dpts(s); const base = this.seriesColor(s);
      const data = vals.map((v, j) => {
        const c = dp.get(j) || (vary ? this.autoColor(j) : base);
        const item: Obj = { name: j < labels.length ? labels[j] : String(j + 1), value: v, itemStyle: { color: c } };
        let expl: number | null = null;
        for (const d of s.findall(C + "dPt")) if (_v(d, C + "idx", -1, "int") === j) expl = _v(d, C + "explosion", null, "int");
        if (expl) item.selected = true;
        return item;
      });
      const rIn = inner0 + ringW * ri, rOut = inner0 + ringW * (ri + 1);
      const e: Obj = { name: this.seriesName(s, ri), type: "pie", data, radius: hole ? [pct(rIn), pct(rOut)] : `${outer}%`,
        center: ["50%", "title" in this.option || this.chartEl.find(C + "title") ? "55%" : "50%"], startAngle: 90 - first, clockwise: true,
        itemStyle: { borderColor: "#FFFFFF", borderWidth: 1 } };
      if (data.some((d) => d.selected)) { e.selectedMode = "multiple"; e.selectedOffset = 12; }
      const expl = _v(s, C + "explosion", null, "int");
      if (expl) { e.selectedMode = "multiple"; e.selectedOffset = 12; for (const d of data) d.selected = true; }
      const lab = this.labels(g, s, "pie", fmt);
      this.tip(e, lab, fmt, null, false);
      if (lab) {
        if (lab.position === "inside") lab.color = lab.color !== "#595959" ? lab.color : "#404040";
        e.label = lab; this.rangeLabels(e, lab);
        const sd = s.find(C + "dLbls");
        e.labelLine = { show: lab.position === "outside" && _bool(sd && sd.length ? sd : g.find(C + "dLbls"), C + "showLeaderLines", true) };
      } else { e.label = { show: false }; e.labelLine = { show: false }; }
      this.option.series.push(e);
      this.applyLabelFmt(e);
    });
  }
  g_doughnutChart(g: El, sers: El[]) { this.g_pieChart(g, sers, Math.max(1, _v(g, C + "holeSize", 10, "int"))); }
  g_scatterChart(g: El, sers: El[], bubble = false) {
    const style = _v(g, C + "scatterStyle", "marker");
    const [xId, yId] = this.catValAxes(g);
    const xfmt0 = sers.map((s) => this.readData(s.find(C + "xVal"))[1]).find((f) => f) ?? null;
    const xi = this.axisFor(xId, "x", "value", { valFmt: xfmt0 });
    const ys = sers.map((s) => this.values(s, "yVal"));
    const yi = this.axisFor(yId, "y", "value", { valFmt: ys.find(([, f]) => f)?.[1] ?? null });
    let allSizes: number[] = [];
    if (bubble) for (const s of sers) pushAll(allSizes, (this.values(s, "bubbleSize")[0].filter(isNum) as number[]));
    const smax = maxOf(allSizes.map(Math.abs), 1);
    const scale = _v(g, C + "bubbleScale", 100, "int") / 100;
    // Ingot: Excel's largest bubble is a quarter of the plot area's shorter side (estimated from the chart size).
    const maxD = 0.25 * Math.max(Math.min(this.size[0] - 100, this.size[1] - 100), 80);
    sers.forEach((s, i) => {
      const [yv, fmt] = ys[i];
      let [xv, , xtext] = this.readData(s.find(C + "xVal"));
      if (!xv.length || xtext) xv = Array.from({ length: yv.length }, (_, k) => k + 1);
      // Ingot: on an x axis a line chart made a date axis, date serials become dates like the line's points.
      if (this.xaxes[xi]?.type === "time") xv = xv.map((x) => (isNum(x) ? isoLocal(serialToDate(x, this.wb.date1904)) : x));
      const data = xv.slice(0, yv.length).map((x, k) => [x, yv[k]]);
      const [color, w, nol, dash] = this.seriesLine(s);
      const fill = fillColor(s.find(C + "spPr"), this.theme);
      const e: Obj = { name: this.seriesName(s, i), xAxisIndex: xi, yAxisIndex: yi };
      if (bubble) {
        const sz = this.values(s, "bubbleSize")[0];
        const pts = data.slice(0, sz.length).map(([x, y], k) => {
          const b = sz[k] || 0;
          const r = _v(g, C + "sizeRepresents", "area") === "area" ? Math.sqrt(Math.abs(b) / smax) * maxD * scale : Math.abs(b) / smax * maxD * scale;
          return { value: [x, y, b], symbolSize: pyRound(Math.max(r, 2), 2) };
        });
        Object.assign(e, { type: "scatter", data: pts, itemStyle: { color: fill || this.autoColor(_v(s, C + "idx", i, "int")), opacity: 0.85, borderColor: "#FFFFFF", borderWidth: 0.5 } });
      } else {
        const showLine = ["line", "smooth", "lineMarker", "smoothMarker"].includes(style) && !nol;
        const mk = this.marker(s, !(style === "line" || style === "smooth"), i);
        if (showLine) {
          Object.assign(e, { type: "line", data, lineStyle: { color, width: w || 2.67, ...(dash ? { type: dash } : {}) }, itemStyle: { color } });
          if (mk) { Object.assign(e, { symbol: mk[0], symbolSize: mk[1], showSymbol: true }); if (mk[2]) e.itemStyle.color = mk[2]; }
          else Object.assign(e, { symbol: "none", showSymbol: false });
          if (_bool(s, C + "smooth", style.startsWith("smooth"))) e.smooth = true;
        } else {
          const [shape, size, mcol] = mk || ["circle", 8, null];
          Object.assign(e, { type: "scatter", data, symbol: shape, symbolSize: size, itemStyle: { color: mcol || fill || this.autoColor(_v(s, C + "idx", i, "int")) } });
        }
      }
      const lab = this.labels(g, s, "scatter", fmt);
      if (lab) {
        this.labelPoints(e);
        e.label = lab; this.rangeLabels(e, lab);
      }
      const xcode = this.dateAxes.get(`x${xi}`);
      if (xcode) this.tipFmt.set(e, ["date", xcode]);
      const tl = s.find(C + "trendline");
      if (tl && _v(tl, C + "trendlineType", null) === "linear") e.markLine = this.trend(data as any, color);
      this.option.series.push(e);
      const xs_ = data.map((p) => p[0]), ys_ = data.map((p) => p[1]);
      this.errBars(s, e, xs_, ys_, ys_, "xy");
      this.trendlines(s, e, xs_, ys_, color, false);
    });
  }
  trend(data: [any, any][], color: string) {
    const pts = data.filter(([x, y]) => isNum(x) && isNum(y)) as [number, number][];
    if (pts.length < 2) return null;
    const n = pts.length; let sx = 0, sy = 0, sxx = 0, sxy = 0;
    for (const p of pts) sx += p[0]; for (const p of pts) sy += p[1]; for (const p of pts) sxx += p[0] ** 2; for (const p of pts) sxy += p[0] * p[1];
    const den = n * sxx - sx * sx; if (!den) return null;
    const k = (n * sxy - sx * sy) / den, b = (sy - k * sx) / n;
    const x0 = minOf(pts.map((p) => p[0])), x1 = maxOf(pts.map((p) => p[0]));
    return { silent: true, symbol: "none", lineStyle: { color, type: "dashed" }, data: [[{ coord: [x0, sig(k * x0 + b)] }, { coord: [x1, sig(k * x1 + b)] }]] };
  }
  errBars(s: El, parent: Obj, xs: any[], vals: any[], centers: any[], mode: string, horizontal = false) {
    for (const eb of s.findall(C + "errBars")) {
      let d = _v(eb, C + "errDir", "y");
      if (mode === "cat") d = horizontal ? "x" : "y";
      let base: any[], cen: any[];
      if (mode === "cat") { base = vals; cen = centers; } else if (d === "x") { base = xs; cen = xs; } else { base = vals; cen = vals; }
      const amts = this.errAmounts(eb, base);
      if (!amts) continue;
      const [mList, pList, meanC] = amts;
      const data: any[] = [];
      for (let j = 0; j < base.length; j++) {
        let c = j < cen.length ? cen[j] : null;
        if (j >= xs.length) continue;
        if (!isNum(c) || !isNum(base[j])) continue;
        if (meanC !== null) c = meanC;
        const lo = sig(c - mList[j]), hi = sig(c + pList[j]);
        data.push(mode === "cat" ? (horizontal ? [sig(c), j, lo, hi] : [xs[j], sig(c), lo, hi]) : [xs[j], vals[j], lo, hi]);
      }
      const [col, w] = lineProps(eb.find(C + "spPr"), this.theme);
      const vert = d !== "x";
      const cs: Obj = { name: parent.name, type: "custom", "x-renderItem": "errorBar",
        "x-cfg": { dir: vert ? "v" : "h", cap: !_bool(eb, C + "noEndCap"), color: col || (this.modern ? "#595959" : "#000000"), width: w || 1 },
        xAxisIndex: parent.xAxisIndex ?? 0, yAxisIndex: parent.yAxisIndex ?? 0, data, encode: vert ? { x: [0], y: [1, 2, 3] } : { x: [0, 2, 3], y: [1] },
        z: 5, silent: true, tooltip: { show: false } };
      this.errPending.push([cs, parent.type === "bar" ? parent : null]);
    }
  }
  errAmounts(eb: El, base: any[]): [number[], number[], number | null] | null {
    const typ = _v(eb, C + "errValType", "fixedVal"), bt = _v(eb, C + "errBarType", "both");
    const val = _v(eb, C + "val", typ === "percentage" ? 5.0 : 1.0, "float");
    const nums = base.filter(isNum) as number[];
    const n = base.length;
    let meanC: number | null = null, p: number[], m: number[];
    if (typ === "cust") {
      const [pv] = this.readData(eb.find(C + "plus")), [mv] = this.readData(eb.find(C + "minus"));
      const pick = (arr: Val[], j: number) => { const x = arr.length === 1 ? arr[0] : j < arr.length ? arr[j] : null; return isNum(x) ? x : 0; };
      p = Array.from({ length: n }, (_, j) => pick(pv, j)); m = Array.from({ length: n }, (_, j) => pick(mv, j));
    } else {
      let amt: number[];
      if (typ === "fixedVal") amt = new Array(n).fill(val);
      else if (typ === "percentage") amt = base.map((v) => (isNum(v) ? Math.abs(v) * val / 100 : 0));
      else if (typ === "stdDev" || typ === "stdErr") {
        if (nums.length < 2) return null;
        const sd = stdev(nums);
        if (typ === "stdDev") { amt = new Array(n).fill(val * sd); meanC = mean(nums); }
        else amt = new Array(n).fill(sd / Math.sqrt(nums.length));
      } else { this.warnings.push(`error bar type ${pyrepr(typ)} not supported`); return null; }
      p = amt.slice(); m = amt.slice();
    }
    if (bt === "plus") m = new Array(n).fill(0); else if (bt === "minus") p = new Array(n).fill(0);
    return [m, p, meanC];
  }
  finalizeErrbars() {
    const series: Obj[] = this.option.series;
    for (const [cs, bar] of this.errPending) {
      if (bar) {
        const cdim = this.barDim.get(bar) ?? "x", keyAx = cdim + "AxisIndex";
        const same = series.filter((b) => b.type === "bar" && this.barDim.get(b) === cdim && (b[keyAx] ?? 0) === (bar[keyAx] ?? 0));
        const keys: string[] = []; let catGap = "20%", gap = "30%";
        for (const b of same) {
          const k = b.stack || `#${series.indexOf(b)}`;
          if (!keys.includes(k)) keys.push(k);
          if (b.barCategoryGap != null) catGap = b.barCategoryGap;
          if (b.barGap != null) gap = b.barGap;
        }
        const mykey = bar.stack || `#${series.indexOf(bar)}`;
        cs["x-cfg"].bar = { slot: keys.indexOf(mykey), slots: keys.length, catGap: parseFloat(catGap) / 100, gap: parseFloat(gap) / 100 };
      }
      series.push(cs);
    }
  }
  trendlines(s: El, parent: Obj, xs: any[], ys: any[], color: string, category: boolean) {
    const sname = parent.name;
    const LABELS: Obj = { linear: "Linear", exp: "Expon.", log: "Log.", poly: "Poly.", power: "Power", movingAvg: "Mov. Avg." };
    for (const tl of s.findall(C + "trendline")) {
      const typ = _v(tl, C + "trendlineType", "linear");
      if (!category && typ === "linear") continue;
      const label = LABELS[typ];
      if (label === undefined) { this.warnings.push(`trendline type ${pyrepr(typ)} not supported`); continue; }
      const period = _v(tl, C + "period", 2, "int"), order = _v(tl, C + "order", 2, "int");
      let nm = tl.findtext(C + "name");
      if (!nm) nm = typ === "movingAvg" ? `${period} per. ${label} (${sname})` : `${label} (${sname})`;
      const showEq = _bool(tl, C + "dispEq"), showR2 = _bool(tl, C + "dispRSqr");
      const pts: [number, number][] = [];
      for (let j = 0; j < Math.min(xs.length, ys.length); j++) if (isNum(xs[j]) && isNum(ys[j])) pts.push([xs[j], ys[j]]);
      let data: any[];
      let fit: TrendFit | null = null;
      if (typ === "movingAvg") {
        if (category) {
          data = ys.map((_, j) => {
            const win = j >= period - 1 ? ys.slice(j - period + 1, j + 1) : [];
            const ok = win.length === period && win.every(isNum);
            return ok ? sig(fsum(win) / period) : null;
          });
        } else {
          data = [];
          for (let j = period - 1; j < pts.length; j++) data.push([sig(pts[j][0]), sig(fsum(pts.slice(j - period + 1, j + 1).map((p) => p[1])) / period)]);
        }
      } else {
        const f = this.trendFn(typ, pts, order, _v(tl, C + "intercept", null, "float"));
        if (!f) { this.warnings.push(`${nm}: cannot fit ${typ} trendline to this data`); continue; }
        fit = f;
        if (category) data = ys.map((_, j) => sig(f(j + 1)));
        else {
          let x0 = minOf(pts.map((p) => p[0])) - _v(tl, C + "backward", 0, "float");
          const x1 = maxOf(pts.map((p) => p[0])) + _v(tl, C + "forward", 0, "float");
          if ((typ === "log" || typ === "power") && x0 <= 0) x0 = minOf(pts.map((p) => p[0]));
          const steps = typ === "linear" ? 1 : 40;
          data = [];
          for (let i = 0; i <= steps; i++) { const x = x0 + (x1 - x0) * i / steps; data.push([sig(x), sig(f(x))]); }
        }
      }
      const [lc, w, , dash] = lineProps(tl.find(C + "spPr"), this.theme);
      const ls = { color: lc || color, width: w || 2, type: dash || (this.modern ? "dotted" : "solid") };
      const e: Obj = { name: nm, type: "line", data, xAxisIndex: parent.xAxisIndex ?? 0, yAxisIndex: parent.yAxisIndex ?? 0, symbol: "none", showSymbol: false,
        smooth: typ !== "linear" && typ !== "movingAvg" && category, lineStyle: ls, itemStyle: { color: lc || color }, silent: true, z: 4, tooltip: { show: false } };
      if (typ === "movingAvg" || category) e.connectNulls = false;
      // Ingot: the equation and R² Excel shows by the line's end ("Display Equation on chart", "Display R-squared").
      if (fit && (showEq || showR2)) {
        const lbl = tl.find(C + "trendlineLbl");
        const code = lbl?.find(C + "numFmt")?.get("formatCode");
        const n = (v: number) => trendNumber(v, code);
        const text = [showEq ? fit.equation(n) : "", showR2 ? `R² = ${n(fit.r2)}` : ""].filter(Boolean).join("\n");
        const last = [...data].reverse().find((p) => (Array.isArray(p) ? isNum(p[1]) : isNum(p)));
        const at = last === undefined ? null : Array.isArray(last) ? last : [data.lastIndexOf(last), last];
        if (at) {
          const font = this.font(lbl?.find(C + "txPr") ?? null, this.baseFont.fontSize * 3 / 4);
          e.markPoint = { silent: true, symbol: "circle", symbolSize: 0, animation: false,
            data: [{ coord: at, label: { show: true, position: "top", align: "right", formatter: text, color: font.color, fontSize: font.fontSize, fontWeight: font.fontWeight, lineHeight: font.fontSize * 1.2 } }] };
        }
      }
      this.trendPending.push(e);
    }
  }
  trendFn(typ: string, pts: [number, number][], order: number, intercept: number | null): TrendFit | null {
    if (pts.length < 2) return null;
    const xs = pts.map((p) => p[0]), ys = pts.map((p) => p[1]);
    // R² as Excel gives it: of the straight-line fit it makes, so in log terms for the exponential and power fits.
    const r2 = (f: (x: number) => number, ty = (v: number) => v) => {
      const yy = ys.map(ty), m = fsum(yy) / yy.length;
      let res = 0, tot = 0;
      for (let i = 0; i < xs.length; i++) { const p = ty(f(xs[i])); res += (yy[i] - p) ** 2; tot += (yy[i] - m) ** 2; }
      return tot ? 1 - res / tot : 1;
    };
    const fit = (f: (x: number) => number, equation: (n: (v: number) => string) => string, rr: number): TrendFit => Object.assign(f, { equation, r2: rr });
    if (typ === "linear") {
      if (intercept !== null) {
        let sxx = 0, sxy = 0;
        for (let i = 0; i < xs.length; i++) { sxx += xs[i] * xs[i]; sxy += xs[i] * (ys[i] - intercept); }
        if (!sxx) return null;
        const k = sxy / sxx, f = (x: number) => k * x + intercept;
        return fit(f, (n) => `y = ${n(k)}x${signed(intercept, n)}`, r2(f));
      }
      const r = linreg(xs, ys); if (!r) return null;
      const [k, b] = r, f = (x: number) => k * x + b;
      return fit(f, (n) => `y = ${n(k)}x${signed(b, n)}`, r2(f));
    }
    if (typ === "exp") {
      if (ys.some((y) => y <= 0)) return null;
      const r = linreg(xs, ys.map((y) => Math.log(y))); if (!r) return null;
      const [k, b] = r, a = Math.exp(b), f = (x: number) => a * Math.exp(k * x);
      return fit(f, (n) => `y = ${n(a)}e${sup(`${n(k)}x`)}`, r2(f, Math.log));
    }
    if (typ === "log") {
      if (xs.some((x) => x <= 0)) return null;
      const r = linreg(xs.map((x) => Math.log(x)), ys); if (!r) return null;
      const [k, b] = r, f = (x: number) => k * Math.log(x) + b;
      return fit(f, (n) => `y = ${n(k)}ln(x)${signed(b, n)}`, r2(f));
    }
    if (typ === "power") {
      if (xs.some((x) => x <= 0) || ys.some((y) => y <= 0)) return null;
      const r = linreg(xs.map((x) => Math.log(x)), ys.map((y) => Math.log(y))); if (!r) return null;
      const [k, b] = r, a = Math.exp(b), f = (x: number) => a * x ** k;
      return fit(f, (n) => `y = ${n(a)}x${sup(n(k))}`, r2(f, Math.log));
    }
    if (typ === "poly") {
      const coef = polyfit(xs, ys, Math.max(2, Math.min(6, order))); if (!coef) return null;
      const f = (x: number) => polyval(coef, x);
      return fit(f, (n) => {
        let out = "";
        for (let p = coef.length - 1; p >= 0; p--) {
          const c = coef[p];
          if (!c && p) continue;
          const term = p === 0 ? "" : p === 1 ? "x" : `x${sup(String(p))}`;
          out += out ? signed(c, n) + term : `${n(c)}${term}`;
        }
        return `y = ${out}`;
      }, r2(f));
    }
    return null;
  }
  g_bubbleChart(g: El, sers: El[]) { this.g_scatterChart(g, sers, true); }
  g_radarChart(g: El, sers: El[]) {
    const style = _v(g, C + "radarStyle", "marker");
    const [catId, valId] = this.catValAxes(g);
    const [labels] = this.categories(sers, catId);
    const valsAll = sers.map((s) => this.values(s));
    const ent = this.axes.get(valId); const ax = ent ? ent[1] : null;
    const sc = ax ? ax.find(C + "scaling") : null;
    let mx = _v(sc, C + "max", null, "float"), mn = _v(sc, C + "min", null, "float");
    const allv = valsAll.flatMap(([v]) => v.filter(isNum) as number[]);
    if (mx === null) mx = niceMax(maxOf(allv, 1));
    if (mn === null) mn = Math.min(0, minOf(allv, 0));
    const font = this.font(null, this.baseFont.fontSize * 3 / 4);
    // Ingot: Excel goes round clockwise from the top, with the value axis's numbers up the first spoke.
    const indicator: Obj[] = labels.map((l) => ({ name: l, max: mx, min: mn }));
    if (indicator.length && ax && !_bool(ax, C + "delete", false) && _v(ax, C + "tickLblPos", "nextTo") !== "none") indicator[0].axisLabel = { show: true, color: font.color, fontSize: font.fontSize, showMinLabel: true, showMaxLabel: true };
    this.option.radar = { indicator, clockwise: true, radius: "65%", center: ["50%", "55%"], shape: "polygon", splitNumber: 5,
      axisName: { color: font.color, fontSize: font.fontSize }, splitArea: { show: false }, splitLine: { show: true, lineStyle: { color: "#D9D9D9" } }, axisLine: { lineStyle: { color: "#D9D9D9" } } };
    const data = sers.map((s, i) => {
      const [vals, fmt] = valsAll[i];
      const [color, w] = this.seriesLine(s);
      const fill = fillColor(s.find(C + "spPr"), this.theme) || color;
      const d: Obj = { name: this.seriesName(s, i), value: vals, itemStyle: { color }, lineStyle: { color, width: w || 2.67 } };
      if (style === "filled") { d.areaStyle = { color: fill, opacity: sers.length === 1 ? 1 : 0.6 }; d.itemStyle = { color: fill }; d.symbol = "none"; }
      else { const mk = this.marker(s, style === "marker", i); if (mk) { d.symbol = mk[0]; d.symbolSize = mk[1]; } else d.symbol = "none"; }
      const lab = this.labels(g, s, "line", fmt);
      if (lab) {
        delete lab._range; delete lab._sep; delete lab._pts; delete lab._fmt;
        // Ingot: ECharts hangs radar labels on the point symbols, so a line with no markers keeps a tiny one.
        if (lab.show && lab.formatter) { d.label = lab; if (d.symbol === "none") { d.symbol = "circle"; d.symbolSize = 0.1; } }
      }
      return d;
    });
    this.option.series.push({ type: "radar", data });
  }
  // Ingot: a surface chart drawn from above, as Excel's contour view shows it: a square per point in the colour of the
  // band its value falls in (the value axis's major unit wide, as Excel bands it), with the bands as the legend.
  g_surfaceChart(g: El, sers: El[]) {
    const [catId, valId, serId] = g.findall(C + "axId").map((a) => a.get("val") ?? null);
    const [labels] = this.categories(sers, catId ?? null);
    const names = sers.map((s, i) => this.seriesName(s, i));
    const valsAll = sers.map((s) => this.values(s));
    const all = valsAll.flatMap(([v]) => v.filter(isNum) as number[]);
    const ax = this.axes.get(valId ?? null)?.[1] ?? null;
    const sc = ax ? ax.find(C + "scaling") : null;
    let mn: number | null = _v(sc, C + "min", null, "float"), mx: number | null = _v(sc, C + "max", null, "float");
    let unit: number | null = _v(ax, C + "majorUnit", null, "float");
    const lo = minOf(all, 0), hi = maxOf(all, 1);
    if (mn === null) mn = lo >= 0 ? 0 : -niceMax(-lo);
    if (mx === null) mx = hi <= 0 ? 0 : niceMax(hi);
    if (mx <= mn) mx = mn + 1;
    if (!unit || unit <= 0 || (mx - mn) / unit > 40) unit = niceMax((mx - mn) / 5);
    const fmtCode = valsAll.find(([, f]) => f)?.[1] ?? null;
    const fmt = (x: number) => formatNumber(Number(x.toPrecision(12)), fmtCode && fmtCode !== "General" ? fmtCode : null);
    const bandFills = new Map(g.findall(C + "bandFmts/" + C + "bandFmt").map((b) => [_v(b, C + "idx", -1, "int"), fillColor(b.find(C + "spPr"), this.theme)]));
    const pieces: Obj[] = [];
    for (let i = 0, from = mn; from < mx - unit * 1e-9 && i < 40; i++, from += unit) {
      const to = Math.min(from + unit, mx);
      pieces.push({ gte: from, ...(to >= mx ? { lte: to } : { lt: to }), label: `${fmt(from)}-${fmt(to)}`, color: bandFills.get(i) || this.autoColor(i) });
    }
    const font = this.font(null, this.baseFont.fontSize * 3 / 4);
    // Excel lists the bands with the highest first.
    this.option.visualMap = { type: "piecewise", pieces: pieces.reverse(), dimension: 2, orient: "vertical", right: 10, top: "middle", itemWidth: 10, itemHeight: 10, itemSymbol: "rect", align: "left", textStyle: { color: font.color, fontSize: font.fontSize }, selectedMode: false, outOfRange: { color: "transparent" } };
    const xi = this.axisFor(catId ?? null, "x", "category", { categories: labels });
    const yi = this.axisFor(serId ?? null, "y", "category", { categories: names, boundaryGap: true });
    const data: [number, number, number][] = [];
    valsAll.forEach(([vals], si) => vals.forEach((v, k) => { if (isNum(v)) data.push([k, si, v]); }));
    this.option.series.push({ type: "heatmap", name: "", data, xAxisIndex: xi, yAxisIndex: yi, progressive: 0, itemStyle: { borderWidth: 0 }, emphasis: { disabled: true } });
    // Room at the right for the bands' labels, as wide as the longest.
    this.surface = 40 + Math.ceil(maxOf(pieces.map((p) => p.label.length), 4) * font.fontSize * 0.6);
  }
  // A stock chart is a line chart whose lines Excel hides, with its high-low lines and up/down bars.
  g_stockChart(g: El, sers: El[]) { this.g_lineChart(g, sers); }
  legend(lg: El | null) {
    if (!lg) { this.option.legend = { show: false }; return; }
    const pos = _v(lg, C + "legendPos", "r");
    const font = this.font(lg.find(C + "txPr"), this.baseFont.fontSize * 3 / 4);
    const e: Obj = { show: true, _pos: pos, textStyle: { color: font.color, fontSize: font.fontSize }, itemWidth: this.pieLike || !this.hasLine() ? 10 : 20, itemHeight: 10 };
    if (pos === "r" || pos === "l") Object.assign(e, { orient: "vertical", top: "middle", ...(pos === "r" ? { right: 10 } : { left: 10 }) });
    else if (pos === "tr") Object.assign(e, { orient: "vertical", top: 40, right: 10 });
    else if (pos === "t") Object.assign(e, { orient: "horizontal", top: this.option.title || this.chartEl.find(C + "title") ? 40 : 8, left: "center" });
    else Object.assign(e, { orient: "horizontal", bottom: 8, left: "center" });
    const mxy = manualXY(lg);
    if (mxy) { for (const k of ["left", "right", "top", "bottom"]) delete e[k]; [e.left, e.top] = mxy; }
    const deleted = new Set(lg.findall(C + "legendEntry").filter((le) => _bool(le, C + "delete")).map((le) => _v(le, C + "idx", -1, "int")));
    if (deleted.size) {
      let names: string[] = [];
      if (this.pieLike) names = this.option.series.length ? this.option.series[0].data.map((d: Obj) => d.name) : [];
      else for (const s of this.option.series) { if (s.type === "radar") pushAll(names, s.data.map((d: Obj) => d.name)); else names.push(s.name); }
      e.data = names.filter((_, i) => !deleted.has(i));
    }
    this.option.legend = e;
  }
  hasLine() { return this.option.series.some((s: Obj) => s.type === "line" && !("areaStyle" in s)); }
}

function xOccupied(lst: Obj[]) { return lst.some((a) => a.position !== "top" && (a.axisLabel.show || a.axisLine.show)); }
function manualXY(el: El | null): [string, string] | null {
  const ml = el ? el.find(`${C}layout/${C}manualLayout`) : null;
  if (!ml || _v(ml, C + "xMode", "factor") !== "edge" || _v(ml, C + "yMode", "factor") !== "edge") return null;
  const x = _v(ml, C + "x", null, "float"), y = _v(ml, C + "y", null, "float");
  if (x === null || y === null) return null;
  return [`${jnum(pyRound(x * 100, 2))}%`, `${jnum(pyRound(y * 100, 2))}%`];
}
function niceMax(v: number) {
  if (v <= 0) return 1;
  const p = 10 ** Math.floor(Math.log10(v));
  for (const m of [1, 2, 2.5, 5, 10]) if (v <= m * p) return m * p;
  return 10 * p;
}
function pyrepr(s: string) { return s.includes("'") && !s.includes('"') ? `"${s}"` : `'${s.replace(/\\/g, "\\\\").replace(/'/g, "\\'")}'`; }

/** Ingot: where an anchor's corners are, for drawing the chart over Ingot's own cells. */
function corners(anc: El): { from?: AnchorCorner; to?: AnchorCorner } {
  const at = (el: El | null): AnchorCorner | undefined => {
    if (!el) return undefined;
    const col = parseInt(el.findtext(XDR + "col") ?? "", 10), row = parseInt(el.findtext(XDR + "row") ?? "", 10);
    if (isNaN(col) || isNaN(row)) return undefined;
    return { col: col + 1, row: row + 1, x: (parseInt(el.findtext(XDR + "colOff") || "0", 10) || 0) / EMU_PX, y: (parseInt(el.findtext(XDR + "rowOff") || "0", 10) || 0) / EMU_PX };
  };
  const out: { from?: AnchorCorner; to?: AnchorCorner } = {};
  const from = at(anc.find(XDR + "from")); if (from) out.from = from;
  const to = local(anc.tag) === "twoCellAnchor" ? at(anc.find(XDR + "to")) : undefined; if (to) out.to = to;
  return out;
}

function anchor(sheet: Sheet, anc: El): [string | null, number, number] {
  const tag = local(anc.tag); const fr = anc.find(XDR + "from"), to = anc.find(XDR + "to");
  const pos = (el: El) => [parseInt(el.findtext(XDR + "col")!, 10), parseInt(el.findtext(XDR + "colOff") || "0", 10), parseInt(el.findtext(XDR + "row")!, 10), parseInt(el.findtext(XDR + "rowOff") || "0", 10)];
  if (tag === "twoCellAnchor" && fr && to) {
    const [c1, co1, r1, ro1] = pos(fr), [c2, co2, r2, ro2] = pos(to);
    let w = 0; for (let c = c1; c < c2; c++) w += sheet.colPx(c + 1); w = w - co1 / EMU_PX + co2 / EMU_PX;
    let h = 0; for (let r = r1; r < r2; r++) h += sheet.rowPx(r + 1); h = h - ro1 / EMU_PX + ro2 / EMU_PX;
    return [`${num2col(c1 + 1)}${r1 + 1}:${num2col(c2 + 1)}${r2 + 1}`, pyRound(w), pyRound(h)];
  }
  const ext = anc.find(XDR + "ext");
  const w = ext ? parseInt(ext.get("cx")!, 10) / EMU_PX : 480, h = ext ? parseInt(ext.get("cy")!, 10) / EMU_PX : 288;
  if (fr) { const [c1, , r1] = pos(fr); return [`${num2col(c1 + 1)}${r1 + 1}`, pyRound(w), pyRound(h)]; }
  return [null, pyRound(w), pyRound(h)];
}

const MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}";

/** Ingot: a chart grouped with shapes has a part of its group's box, by the group's own coordinates: where that is and its
 *  size, in fractions of the box. Null for a chart that isn't in a group (or whose group doesn't say). */
function inGroup(anc: El, chart: El): { x: number; y: number; w: number; h: number } | null {
  const path: El[] = [];
  const seek = (el: El): boolean => el === chart || el.children.some((c) => seek(c) && path.push(c) > 0);
  seek(anc);
  const box = (xfrm: El | null, off: string, ext: string) => {
    const num = (el: El | null | undefined, k: string) => parseInt(el?.get(k) ?? "", 10);
    const o = xfrm?.find(A + off), e = xfrm?.find(A + ext);
    const b = { x: num(o, "x"), y: num(o, "y"), w: num(e, "cx"), h: num(e, "cy") };
    return Number.isFinite(b.x + b.y + b.w + b.h) && b.w > 0 && b.h > 0 ? b : null;
  };
  // From the chart out, each group's box placing what's in it.
  const groups = path.filter((e) => e.tag === XDR + "grpSp");
  let at = box(path.find((e) => e.tag === XDR + "graphicFrame")?.find(XDR + "xfrm") ?? null, "off", "ext");
  for (const [i, g] of groups.entries()) {
    const xfrm = g.find(`${XDR}grpSpPr/${A}xfrm`), space = box(xfrm, "chOff", "chExt"), own = box(xfrm, "off", "ext");
    if (!at || !space) return null;
    const f: { x: number; y: number; w: number; h: number } = { x: (at.x - space.x) / space.w, y: (at.y - space.y) / space.h, w: at.w / space.w, h: at.h / space.h };
    if (i === groups.length - 1) return f;
    at = own && { x: own.x + f.x * own.w, y: own.y + f.y * own.h, w: f.w * own.w, h: f.h * own.h };
  }
  return null;
}

/** Ingot: a chart's corner and size on its sheet, from its anchor or its part of its group's. */
function placed(sheet: Sheet, anc: El, chart: El, w: number, h: number): { w: number; h: number; at: { from?: AnchorCorner; to?: AnchorCorner } } {
  const at = corners(anc), g = at.from ? inGroup(anc, chart) : null;
  if (!g) return { w, h, at };
  // The cell that far into the group, and how far into it: its corner may be cells away from the group's.
  const walk = (n: number, off: number, size: (n: number) => number, last: number) => {
    while (off < 0 && n > 1) off += size(--n);
    while (n < last && off >= size(n)) off -= size(n++);
    return [n, Math.max(0, off)] as const;
  };
  const [col, x] = walk(at.from!.col, at.from!.x + g.x * w, (c) => sheet.colPx(c), 16384), [row, y] = walk(at.from!.row, at.from!.y + g.y * h, (r) => sheet.rowPx(r), 1048576);
  return { w: pyRound(g.w * w), h: pyRound(g.h * h), at: { from: { col, row, x, y } } };
}

/** drawing anchors; anchors wrapped in mc:AlternateContent use the mc:Choice branch */
function anchors(droot: El): El[] {
  const out: El[] = [];
  for (const a of droot.children) {
    if (a.tag === MC + "AlternateContent") { const ch = a.find(MC + "Choice") ?? a.find(MC + "Fallback"); if (ch) pushAll(out, ch.children); }
    else out.push(a);
  }
  return out;
}
function one(wb: Workbook, cpart: string, sheet: string | null, anc: string | null, w: number, h: number, name: string | null, excelCompat: boolean, ex = false): ChartResult {
  const id = cpart.slice(cpart.lastIndexOf("/") + 1).replace(/\.[^.]*$/, "");
  try {
    const cv = new ChartConverter(wb, cpart, excelCompat);
    cv.size = [Math.max(w, 200), Math.max(h, 150)];
    const r = ex ? new ChartEx(cv).convert() : cv.convert();
    return { id, part: cpart, sheet, anchor: anc, name, title: r.option?.title?.text ?? null, width: Math.max(w, 200), height: Math.max(h, 150), types: r.types, usedFormulaFallback: cv.usedFormulaFallback, warnings: r.warnings, option: r.option };
  } catch (e: any) {
    return { id, part: cpart, sheet, anchor: anc, name, title: null, width: w, height: h, types: [], warnings: [`conversion failed: ${e?.message ?? e}`], option: null };
  }
}

export type Input = Uint8Array | ArrayBuffer | Blob;

async function toBytes(src: Input): Promise<Uint8Array> {
  if (src instanceof Uint8Array) return src;
  if (src instanceof ArrayBuffer) return new Uint8Array(src);
  if (typeof Blob !== "undefined" && src instanceof Blob) return new Uint8Array(await src.arrayBuffer());
  throw new TypeError("convertXlsx: expected Uint8Array, ArrayBuffer or Blob");
}

/** Convert every native chart of an OOXML workbook (.xlsx/.xlsm/.xltx/.xltm) into ECharts options. */
export async function convertXlsx(src: Input, opts: { excelCompat?: boolean; geojson?: any; preferCells?: boolean } = {}): Promise<ConvertResult> {
  const excelCompat = opts.excelCompat ?? true;
  const wb = await Workbook.open(await toBytes(src));
  wb.preferCells = opts.preferCells ?? false;
  (wb as any).geojson = typeof opts.geojson === "string" ? JSON.parse(opts.geojson) : opts.geojson ?? null;
  const charts: ChartResult[] = [], warnings: string[] = [], seen = new Set<string>();
  for (const sh of wb.sheetOrder) {
    for (const [, [dpart, typ]] of wb.rels(sh.part)) {
      if (typ !== "drawing" || !wb.names.includes(dpart)) continue;
      const droot = wb.xml(dpart), drels = wb.rels(dpart);
      for (const anc of anchors(droot)) {
        for (const gf of anc.iter(`{${NS.c}}chart`)) {
          const crid = gf.get(R_ID)!;
          if (!drels.has(crid)) continue;
          const cpart = drels.get(crid)![0]; seen.add(cpart);
          const nameEl = anc.find(`.//${XDR}cNvPr`);
          let a: string | null, w: number, h: number;
          if (sh.kind === "chartsheet") { a = null; w = 900; h = 560; }
          else { if (sh.kind === "worksheet") sh.cells; [a, w, h] = anchor(sh, anc); }
          const p = sh.kind === "chartsheet" ? { w, h, at: {} } : placed(sh, anc, gf, w, h);
          charts.push({ ...one(wb, cpart, sh.name, a, p.w, p.h, nameEl ? nameEl.get("name") ?? null : null, excelCompat), ...p.at });
        }
        for (const gf of anc.iter(`{${CXNS}}chart`)) {
          const crid = gf.get(R_ID)!;
          if (!drels.has(crid)) continue;
          const cpart = drels.get(crid)![0]; seen.add(cpart);
          const nameEl = anc.find(`.//${XDR}cNvPr`);
          let a: string | null, w: number, h: number;
          if (sh.kind === "chartsheet") { a = null; w = 900; h = 560; }
          else { if (sh.kind === "worksheet") sh.cells; [a, w, h] = anchor(sh, anc); }
          const p = sh.kind === "chartsheet" ? { w, h, at: {} } : placed(sh, anc, gf, w, h);
          charts.push({ ...one(wb, cpart, sh.name, a, p.w, p.h, nameEl ? nameEl.get("name") ?? null : null, excelCompat, true), ...p.at });
        }
      }
    }
  }
  for (const name of wb.names) if (/^xl\/charts\/chart(Ex)?\d+\.xml$/.test(name) && !seen.has(name)) charts.push(one(wb, name, null, null, 600, 360, null, excelCompat, name.includes("chartEx")));
  charts.forEach((c, i) => (c.index = i));
  if (wb.failedFormulas.length) warnings.push(`${wb.failedFormulas.length} formula(s) could not be evaluated: ` + wb.failedFormulas.slice(0, 5).join("; "));
  return { charts, warnings, sheets: wb.sheetOrder.map((s) => s.name), evaluatedFormulas: wb.evaluatedFormulas };
}

/** A trendline's fit: the line itself, its equation as Excel writes it (numbers in the label's format) and its R². */
type TrendFit = ((x: number) => number) & { equation: (n: (v: number) => string) => string; r2: number };

/** A trendline label's number: in its own format, or as Excel's General shows it there (up to 5 significant digits). */
function trendNumber(v: number, code: string | null | undefined): string {
  if (code && code !== "General") return formatNumber(v, code);
  if (!Number.isFinite(v)) return String(v);
  if (v === 0) return "0";
  const a = Math.abs(v);
  if (a >= 1e10 || a < 1e-4) return v.toExponential(4).replace(/\.?0+e/, "E").replace(/E\+?/, "E+").replace("E+-", "E-");
  return String(Number(v.toPrecision(5)));
}

/** " + 3" or " - 3", as Excel joins an equation's terms. */
function signed(v: number, n: (v: number) => string): string {
  const t = n(Math.abs(v));
  return t === "0" ? "" : v < 0 ? ` - ${t}` : ` + ${t}`;
}

const SUP: Record<string, string> = { "0": "⁰", "1": "¹", "2": "²", "3": "³", "4": "⁴", "5": "⁵", "6": "⁶", "7": "⁷", "8": "⁸", "9": "⁹", "-": "⁻", "+": "⁺", x: "ˣ", ".": "·", E: "ᴱ" };
/** Text raised, as Excel sets a power. */
function sup(t: string): string { return [...t].map((ch) => SUP[ch] ?? ch).join(""); }
