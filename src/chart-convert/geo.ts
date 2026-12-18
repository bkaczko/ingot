// Ingot: Excel's region-map charts, drawn from the shapes Excel keeps in the file. When Excel makes a map chart it asks Bing
// for each region's outline and saves them in the chart, in its geography cache: XML, often raw-DEFLATE compressed and
// base64'd, with each outline as rings of Bing's compressed points. Each data point names its region by Bing's entity id.
// [MS-ODRAWXML] 2.24.3.29 CT_GeoCache, 2.24.3.55 CT_GeoPolygon; Bing Maps "Point Compression Algorithm".
import { Inflate } from "pako/lib/inflate";
import { El, parseXML } from "./xml.js";

const CX = "{http://schemas.microsoft.com/office/drawing/2014/chartex}";
/** Bounds on what a damaged or hostile file can make Ingot do. */
const MAX_XML = 64 * 1024 * 1024;
const MAX_POINTS = 4_000_000;

/** The original matched names against bundled world maps; Ingot has none, so nothing matches that way. */
export function match(_names: unknown[], _geojson?: unknown): [string, string, string | null, (string | null)[]] | null {
  return null;
}

/** A region's outline, for ECharts: a GeoJSON feature named by its entity id. */
interface Feature { type: "Feature"; properties: { name: string; label: string }; geometry: { type: "MultiPolygon"; coordinates: number[][][][] } }

/** The shapes in a chart's geography cache, by entity id, or null when it has none or they can't be read. */
export function cachedRegions(geography: El | null): Map<string, Feature> | null {
  const cache = geography?.find(CX + "geoCache");
  if (!cache) return null;
  let xml: string | null = null;
  const clear = cache.find(CX + "clear");
  const binary = cache.find(CX + "binary");
  if (binary?.text) xml = inflateCache(binary.text);
  let root: El | null = clear;
  if (!root && xml) {
    try {
      root = parseXML(xml);
    } catch {
      return null;
    }
  }
  if (!root) return null;
  const out = new Map<string, Feature>();
  let points = 0;
  for (const data of root.iter(CX + "geoData")) {
    const id = data.get("entityId");
    if (!id) continue;
    const polygons: number[][][][] = [];
    for (const poly of data.iter(CX + "geoPolygon")) {
      const rings = (poly.get("pcaRings") ?? "").split(",").filter((r) => r && !/^\d+$/.test(r));
      const shape: number[][][] = [];
      for (const ring of rings) {
        const pts = decodeRing(ring);
        if (!pts) return null;
        points += pts.length;
        if (points > MAX_POINTS) return null;
        if (pts.length >= 3) shape.push(pts);
      }
      if (shape.length) polygons.push(shape);
    }
    if (!polygons.length) continue;
    const label = data.get("entityName") ?? id;
    out.set(id, { type: "Feature", properties: { name: id, label }, geometry: { type: "MultiPolygon", coordinates: polygons } });
  }
  return out.size ? out : null;
}

/** The cache's XML from its base64'd raw DEFLATE (Office may leave the stream sync-flushed, without a last block). */
function inflateCache(base64: string): string | null {
  let bytes: Uint8Array;
  try {
    const bin = atob(base64.replace(/\s+/g, ""));
    bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  } catch {
    return null;
  }
  const chunks: Uint8Array[] = [];
  let size = 0, tooBig = false;
  const inflate = new Inflate({ raw: true });
  inflate.onData = (chunk: Uint8Array) => {
    size += chunk.length;
    if (size > MAX_XML) tooBig = true;
    else chunks.push(chunk);
  };
  inflate.push(bytes, 2); // Z_SYNC_FLUSH: whatever it holds, ended or not.
  if (tooBig || (inflate.err && !chunks.length)) return null;
  const all = new Uint8Array(size > MAX_XML ? 0 : size);
  let at = 0;
  for (const c of chunks) {
    all.set(c, at);
    at += c.length;
  }
  return new TextDecoder().decode(all);
}

const SAFE = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789_-";

/** A ring of [longitude, latitude] points from Bing's point compression, or null if it isn't one. */
export function decodeRing(text: string): number[][] | null {
  const out: number[][] = [];
  let x = 0, y = 0;
  for (let i = 0; i < text.length;) {
    let n = 0, k = 0;
    for (;;) {
      if (i >= text.length || k > 60) return null;
      const b = SAFE.indexOf(text[i++]!);
      if (b < 0) return null;
      n += (b & 31) * 2 ** k;
      k += 5;
      if (b < 32) break;
    }
    const diagonal = Math.floor((Math.sqrt(8 * n + 5) - 1) / 2);
    n -= (diagonal * (diagonal + 1)) / 2;
    let ny = n, nx = diagonal - n;
    // Zig-zag: even numbers are positive, odd ones negative.
    ny = ny % 2 ? -(ny + 1) / 2 : ny / 2;
    nx = nx % 2 ? -(nx + 1) / 2 : nx / 2;
    x += nx;
    y += ny;
    out.push([Math.round(x) / 1e5, Math.round(y) / 1e5]);
  }
  return out;
}
