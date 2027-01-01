import * as rhwpModule from "@rhwp/core";
import { decompress as decompressBrotli } from "brotli/decompress";
import { gunzipSync } from "fflate";

export type RhwpCoreModule = typeof import("@rhwp/core");

interface RhwpWindowOverrides {
	__RHWP_WASM_GZIP__?: unknown;
	__RHWP_WASM_BYTES__?: unknown;
	measureTextWidth?: (font: string, text: string) => number;
}

let initPromise: Promise<RhwpCoreModule> | null = null;
let initialized = false;
let testWasmBytesOverride: Uint8Array | null = null;
let testWasmGzipOverride: string | null = null;

// 91 printable ASCII chars (0x21..0x7E minus '"', "'", and '\') matching esbuild.config.mjs.
const BASE91_ALPHABET =
	"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789!#$%&()*+,-./:;<=>?@[]^_`{|}~";
const BASE91_DECODE_LUT = new Int8Array(128).fill(-1);
for (let i = 0; i < BASE91_ALPHABET.length; i += 1) {
	BASE91_DECODE_LUT[BASE91_ALPHABET.charCodeAt(i)] = i;
}

const BASE64_DECODE_LUT = new Int8Array(128).fill(-1);
for (let i = 0; i < 26; i += 1) {
	BASE64_DECODE_LUT[65 + i] = i;
	BASE64_DECODE_LUT[97 + i] = 26 + i;
}
for (let i = 0; i < 10; i += 1) {
	BASE64_DECODE_LUT[48 + i] = 52 + i;
}
BASE64_DECODE_LUT[43] = 62; // '+'
BASE64_DECODE_LUT[47] = 63; // '/'
BASE64_DECODE_LUT[61] = -2; // '='
BASE64_DECODE_LUT[32] = -3; // ' '
BASE64_DECODE_LUT[9] = -3; // '\t'
BASE64_DECODE_LUT[10] = -3; // '\n'
BASE64_DECODE_LUT[11] = -3; // '\v'
BASE64_DECODE_LUT[12] = -3; // '\f'
BASE64_DECODE_LUT[13] = -3; // '\r'

function toExactUint8Array(input: Uint8Array | ArrayBuffer): Uint8Array {
	if (input instanceof ArrayBuffer) return new Uint8Array(input.slice(0));
	const copy = new Uint8Array(input.byteLength);
	copy.set(input);
	return copy;
}

export function decodeBase91ToBytes(encoded: string): Uint8Array {
	const len = encoded.length;
	if (len === 0) return new Uint8Array(0);

	// Pass 1: compute exact decoded byte length so the output ArrayBuffer needs no trim or copy.
	let byteLength = 0;
	let bits = 0;
	let pair = -1;
	for (let i = 0; i < len; i += 1) {
		const code = encoded.charCodeAt(i);
		if (code >= 128) continue;
		const d = BASE91_DECODE_LUT[code];
		if (d === undefined || d < 0) continue;
		if (pair < 0) {
			pair = d;
		} else {
			pair += d * 91;
			bits += (pair & 8191) > 88 ? 13 : 14;
			byteLength += bits >>> 3;
			bits &= 7;
			pair = -1;
		}
	}
	if (pair >= 0) byteLength += 1;
	if (byteLength === 0) return new Uint8Array(0);

	// Pass 2: decode directly into the exact-sized Uint8Array.
	const out = new Uint8Array(byteLength);
	let outPos = 0;
	let acc = 0;
	bits = 0;
	pair = -1;
	for (let i = 0; i < len; i += 1) {
		const code = encoded.charCodeAt(i);
		if (code >= 128) continue;
		const d = BASE91_DECODE_LUT[code];
		if (d === undefined || d < 0) continue;
		if (pair < 0) {
			pair = d;
		} else {
			pair += d * 91;
			acc |= pair << bits;
			bits += (pair & 8191) > 88 ? 13 : 14;
			while (bits >= 8) {
				out[outPos++] = acc & 0xff;
				acc >>>= 8;
				bits -= 8;
			}
			pair = -1;
		}
	}
	if (pair >= 0) {
		out[outPos++] = (acc | (pair << bits)) & 0xff;
	}
	return out;
}

export function decodeBase64ToBytes(base64: string): Uint8Array {
	const len = base64.length;
	if (len === 0) return new Uint8Array(0);

	// Trim trailing ASCII whitespace and up to two '=' padding chars for exact allocation on the common path.
	let end = len;
	while (end > 0) {
		const code = base64.charCodeAt(end - 1);
		if (code < 128 && BASE64_DECODE_LUT[code] === -3) {
			end -= 1;
		} else {
			break;
		}
	}
	if (end === 0) return new Uint8Array(0);

	let allocInputLen = end;
	if (base64.charCodeAt(allocInputLen - 1) === 61) {
		allocInputLen -= 1;
		if (allocInputLen > 0 && base64.charCodeAt(allocInputLen - 1) === 61) {
			allocInputLen -= 1;
		}
	}
	const out = new Uint8Array(Math.floor((allocInputLen * 3) / 4));

	let outPos = 0;
	let acc = 0;
	let bits = 0;
	let sawPadding = false;
	let paddingCount = 0;
	let dataChars = 0;

	for (let i = 0; i < len; i += 1) {
		const code = base64.charCodeAt(i);
		const val = code < 128 ? BASE64_DECODE_LUT[code] : undefined;
		if (val === -3 || (code >= 128 && /\s/.test(base64.charAt(i)))) {
			continue;
		}
		if (val === -2) {
			sawPadding = true;
			paddingCount += 1;
			continue;
		}
		if (val === undefined || val < 0 || sawPadding) {
			throw new Error("Invalid base64 character in payload.");
		}
		dataChars += 1;
		acc = ((acc << 6) | val) & 0xfff;
		bits += 6;
		if (bits >= 8) {
			bits -= 8;
			out[outPos++] = (acc >>> bits) & 0xff;
		}
	}

	if (dataChars === 0) {
		if (paddingCount > 0) throw new Error("Invalid base64 padding in payload.");
		return new Uint8Array(0);
	}
	if ((dataChars & 3) === 1) {
		throw new Error("Invalid base64 payload length.");
	}
	if (paddingCount > 2 || (paddingCount > 0 && (dataChars + paddingCount) % 4 !== 0)) {
		throw new Error("Invalid base64 padding in payload.");
	}
	return outPos === out.byteLength ? out : out.slice(0, outPos);
}

export function decodeEmbeddedPayload(payload: string): Uint8Array {
	if (payload.startsWith("br91:")) {
		return decodeBase91ToBytes(payload.slice(5));
	}
	if (payload.startsWith("br64:")) {
		return decodeBase64ToBytes(payload.slice(5));
	}
	if (payload.startsWith("b91:")) {
		return decodeBase91ToBytes(payload.slice(4));
	}
	return decodeBase64ToBytes(payload);
}

export function decompressBrotliBytes(compressed: Uint8Array): Uint8Array {
	const input =
		compressed.byteOffset === 0 && compressed.byteLength === compressed.buffer.byteLength
			? compressed
			: toExactUint8Array(compressed);
	const decoded = decompressBrotli(input);
	return decoded instanceof Uint8Array ? decoded : new Uint8Array(decoded);
}

export async function decompressGzipBytes(compressed: Uint8Array): Promise<Uint8Array> {
	if (typeof DecompressionStream === "function") {
		try {
			const ds = new DecompressionStream("gzip");
			const writer = ds.writable.getWriter();
			const reader = ds.readable.getReader();

			const writeTask = (async () => {
				try {
					let chunk: Uint8Array<ArrayBuffer>;
					if (
						compressed.buffer instanceof ArrayBuffer &&
						compressed.byteOffset === 0 &&
						compressed.byteLength === compressed.buffer.byteLength
					) {
						chunk = compressed as Uint8Array<ArrayBuffer>;
					} else {
						const copy = new Uint8Array(compressed.byteLength);
						copy.set(compressed);
						chunk = copy;
					}
					await writer.write(chunk);
					await writer.close();
				} catch (err) {
					try {
						await writer.abort(err);
					} catch {
						// Ignore secondary abort errors.
					}
					throw err;
				}
			})();

			const readTask = (async () => {
				const chunks: Uint8Array[] = [];
				let total = 0;
				while (true) {
					const next = await reader.read();
					if (next.done) break;
					if (ArrayBuffer.isView(next.value) && next.value.byteLength > 0) {
						const view = new Uint8Array(next.value.buffer, next.value.byteOffset, next.value.byteLength);
						chunks.push(view);
						total += view.byteLength;
					}
				}
				const out = new Uint8Array(total);
				let offset = 0;
				for (const c of chunks) {
					out.set(c, offset);
					offset += c.byteLength;
				}
				return out;
			})();

			const [, decompressed] = await Promise.all([writeTask, readTask]);
			if (decompressed.byteLength > 0) return decompressed;
		} catch {
			// Fall back to synchronous fflate decompression below.
		}
	}
	return gunzipSync(compressed);
}

function getWindowOverrides(): RhwpWindowOverrides | null {
	if (typeof activeWindow !== "undefined") return activeWindow as unknown as RhwpWindowOverrides;
	if (typeof window !== "undefined") return window as unknown as RhwpWindowOverrides;
	return null;
}

async function resolveRhwpWasmBytes(): Promise<Uint8Array> {
	const win = getWindowOverrides();
	const gzipPayload =
		(testWasmGzipOverride && testWasmGzipOverride.length > 0 ? testWasmGzipOverride : "") ||
		(typeof __RHWP_WASM_GZIP__ === "string" && __RHWP_WASM_GZIP__.length > 0 ? __RHWP_WASM_GZIP__ : "") ||
		(typeof win?.__RHWP_WASM_GZIP__ === "string" && win.__RHWP_WASM_GZIP__.length > 0 ? win.__RHWP_WASM_GZIP__ : "");
	if (gzipPayload) {
		const decoded = decodeEmbeddedPayload(gzipPayload);
		if (gzipPayload.startsWith("br91:") || gzipPayload.startsWith("br64:")) {
			return decompressBrotliBytes(decoded);
		}
		return decompressGzipBytes(decoded);
	}

	if (testWasmBytesOverride && testWasmBytesOverride.byteLength > 0) return testWasmBytesOverride;
	const direct = win?.__RHWP_WASM_BYTES__;
	if (ArrayBuffer.isView(direct) && direct.byteLength > 0) {
		return toExactUint8Array(new Uint8Array(direct.buffer, direct.byteOffset, direct.byteLength));
	}
	if (direct instanceof ArrayBuffer && direct.byteLength > 0) return toExactUint8Array(direct);

	throw new Error(
		"Unable to initialize @rhwp/core WASM: embedded __RHWP_WASM_GZIP__ payload is empty and no test WASM bytes were registered."
	);
}

function estimateFallbackTextWidth(font: string, text: string): number {
	const px = Number.parseFloat(/(\d+(?:\.\d+)?)px/i.exec(font)?.[1] ?? "13.33");
	const fontSize = Number.isFinite(px) && px > 0 ? px : 13.33;
	let width = 0;
	for (let i = 0; i < text.length; i += 1) {
		width += text.charCodeAt(i) >= 0x1100 ? fontSize * 0.98 : fontSize * 0.55;
	}
	return width;
}

function ensureMeasureTextWidthHook(): void {
	const win = getWindowOverrides();
	if (!win || typeof win.measureTextWidth === "function") return;
	let ctx: CanvasRenderingContext2D | null = null;
	let attempted = false;
	let lastFont = "";

	win.measureTextWidth = (font: string, text: string): number => {
		if (!attempted && typeof createEl === "function") {
			attempted = true;
			try {
				ctx = createEl("canvas").getContext("2d");
			} catch {
				ctx = null;
			}
		}
		if (ctx) {
			try {
				if (font !== lastFont) {
					ctx.font = font;
					lastFont = font;
				}
				return ctx.measureText(text).width;
			} catch {
				// Fall back to deterministic metric estimation.
			}
		}
		return estimateFallbackTextWidth(font, text);
	};
}

export function setRhwpWasmBytesForTest(bytes: Uint8Array | ArrayBuffer | null): void {
	testWasmBytesOverride = bytes ? toExactUint8Array(bytes) : null;
}

export function setRhwpWasmGzipForTest(gzipBase64: string | null): void {
	testWasmGzipOverride = gzipBase64 && gzipBase64.length > 0 ? gzipBase64 : null;
}

export function ensureRhwpInitialized(): Promise<RhwpCoreModule> {
	if (initialized) return Promise.resolve(rhwpModule);
	if (initPromise) return initPromise;

	initPromise = (async () => {
		ensureMeasureTextWidthHook();
		const wasmBytes = await resolveRhwpWasmBytes();
		try {
			await rhwpModule.default({ module_or_path: wasmBytes });
		} catch {
			rhwpModule.initSync({ module: wasmBytes });
		}
		try {
			rhwpModule.init_panic_hook();
		} catch {
			// Panic hook is optional.
		}
		initialized = true;
		return rhwpModule;
	})().catch((error: unknown) => {
		initPromise = null;
		throw error;
	});
	return initPromise;
}

export const isRhwpInitialized = (): boolean => initialized;

export function resetRhwpLoaderForTests(clearOverrides = false): void {
	initPromise = null;
	initialized = false;
	if (clearOverrides) {
		testWasmBytesOverride = null;
		testWasmGzipOverride = null;
	}
}
