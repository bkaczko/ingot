// Reads a screenshot's pixels, for the tests that look at what's drawn.
import { inflateSync } from "zlib";

export /** A screenshot's pixels: decodes the 8-bit RGB or RGBA PNG that Chrome returns. */
function decodePng(png: Buffer): { width: number; height: number; px: (x: number, y: number) => [number, number, number] } {
	const width = png.readUInt32BE(16), height = png.readUInt32BE(20), type = png[25]!, bpp = type === 6 ? 4 : 3;
	const idat: Buffer[] = [];
	for (let at = 8; at < png.length;) {
		const len = png.readUInt32BE(at), kind = png.toString("ascii", at + 4, at + 8);
		if (kind === "IDAT") idat.push(png.subarray(at + 8, at + 8 + len));
		at += 12 + len;
	}
	const raw = inflateSync(Buffer.concat(idat)), stride = width * bpp, out = Buffer.alloc(stride * height);
	for (let y = 0; y < height; y++) {
		const f = raw[y * (stride + 1)]!, row = raw.subarray(y * (stride + 1) + 1, (y + 1) * (stride + 1));
		for (let i = 0; i < stride; i++) {
			const a = i >= bpp ? out[y * stride + i - bpp]! : 0, b = y ? out[(y - 1) * stride + i]! : 0, c = y && i >= bpp ? out[(y - 1) * stride + i - bpp]! : 0;
			const p = a + b - c, pa = Math.abs(p - a), pb = Math.abs(p - b), pc = Math.abs(p - c);
			const pred = f === 1 ? a : f === 2 ? b : f === 3 ? (a + b) >> 1 : f === 4 ? (pa <= pb && pa <= pc ? a : pb <= pc ? b : c) : 0;
			out[y * stride + i] = (row[i]! + pred) & 0xff;
		}
	}
	return { width, height, px: (x, y) => { const i = y * stride + x * bpp; return [out[i]!, out[i + 1]!, out[i + 2]!]; } };
}
