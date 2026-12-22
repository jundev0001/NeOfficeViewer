import * as rhwpModule from "@rhwp/core";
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

function toExactUint8Array(input: Uint8Array | ArrayBuffer): Uint8Array {
	if (input instanceof ArrayBuffer) return new Uint8Array(input.slice(0));
	const copy = new Uint8Array(input.byteLength);
	copy.set(input);
	return copy;
}

export function decodeBase64ToBytes(base64: string): Uint8Array {
	const cleaned = base64.replace(/\s+/g, "");
	if (!cleaned) return new Uint8Array(0);
	const binary = atob(cleaned);
	const bytes = new Uint8Array(binary.length);
	for (let i = 0; i < binary.length; i += 1) bytes[i] = binary.charCodeAt(i) & 0xff;
	return bytes;
}

export async function decompressGzipBytes(compressed: Uint8Array): Promise<Uint8Array> {
	if (typeof DecompressionStream === "function") {
		try {
			const ds = new DecompressionStream("gzip");
			const writer = ds.writable.getWriter();
			const reader = ds.readable.getReader();

			const writeTask = (async () => {
				try {
					const chunkCopy = new Uint8Array(compressed.byteLength);
					chunkCopy.set(compressed);
					await writer.write(chunkCopy);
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
	const gzipBase64 =
		(testWasmGzipOverride && testWasmGzipOverride.length > 0 ? testWasmGzipOverride : "") ||
		(typeof __RHWP_WASM_GZIP__ === "string" && __RHWP_WASM_GZIP__.length > 0 ? __RHWP_WASM_GZIP__ : "") ||
		(typeof win?.__RHWP_WASM_GZIP__ === "string" && win.__RHWP_WASM_GZIP__.length > 0 ? win.__RHWP_WASM_GZIP__ : "");
	if (gzipBase64) return decompressGzipBytes(decodeBase64ToBytes(gzipBase64));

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
		const doc = typeof activeDocument !== "undefined" ? activeDocument : typeof window !== "undefined" ? window.document : null;
		if (!attempted && doc) {
			attempted = true;
			try {
				ctx = doc.createElement("canvas").getContext("2d");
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
