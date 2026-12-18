// The parts of pako 1.0 (bundled with JSZip) that Ingot uses directly; pako 1.0 has no types of its own.
declare module "pako/lib/inflate" {
	export class Inflate {
		constructor(options: { raw: boolean });
		/** `last` true ends the stream; 2 (Z_SYNC_FLUSH) hands over what it holds without needing an end. */
		push(data: Uint8Array, last: boolean | 2): boolean;
		onData(chunk: Uint8Array): void;
		result: Uint8Array | undefined;
		err: number;
		msg: string;
		ended: boolean;
		strm: { total_in: number };
	}
}
declare module "pako/lib/deflate" {
	export class Deflate {
		constructor(options: { raw: boolean });
		push(data: Uint8Array, last: boolean | 2): boolean;
		result: Uint8Array | undefined;
	}
	export function deflateRaw(data: Uint8Array): Uint8Array;
}
