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
	if (input instanceof ArrayBuffer) {
		return new Uint8Array(input.slice(0));
	}
	const copy = new Uint8Array(input.byteLength);
	copy.set(input);
	return copy;
}

/**
 * Decodes a Base64-encoded string into a Uint8Array using only Web-standard APIs.
 */
export function decodeBase64ToBytes(base64: string): Uint8Array {
	const cleaned = base64.replace(/\s+/g, "");
	if (cleaned.length === 0) {
		return new Uint8Array(0);
	}
	const binary = atob(cleaned);
	const len = binary.length;
	const bytes = new Uint8Array(len);
	for (let i = 0; i < len; i += 1) {
		bytes[i] = binary.charCodeAt(i) & 0xff;
	}
	return bytes;
}

function concatUint8Arrays(chunks: readonly Uint8Array[]): Uint8Array {
	let total = 0;
	for (const chunk of chunks) {
		total += chunk.byteLength;
	}
	const out = new Uint8Array(total);
	let offset = 0;
	for (const chunk of chunks) {
		out.set(chunk, offset);
		offset += chunk.byteLength;
	}
	return out;
}

/**
 * Decompresses gzip bytes using the Web-standard `DecompressionStream("gzip")`
 * when available, falling back seamlessly to `fflate.gunzipSync` in Vitest/Node
 * and older WebViews.
 */
export async function decompressGzipBytes(compressed: Uint8Array): Promise<Uint8Array> {
	if (typeof DecompressionStream === "function") {
		try {
			const ds = new DecompressionStream("gzip");
			const writer = ds.writable.getWriter();
			const reader = ds.readable.getReader();

			// Pump writer and reader concurrently so large (>20 MB) payloads never deadlock on backpressure.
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
				while (true) {
					const next = await reader.read();
					if (next.done) {
						break;
					}
					if (ArrayBuffer.isView(next.value) && next.value.byteLength > 0) {
						chunks.push(
							new Uint8Array(
								next.value.buffer,
								next.value.byteOffset,
								next.value.byteLength
							)
						);
					}
				}
				return concatUint8Arrays(chunks);
			})();

			const [, decompressed] = await Promise.all([writeTask, readTask]);
			if (decompressed.byteLength > 0) {
				return decompressed;
			}
		} catch {
			// Fall back to synchronous fflate decompression below.
		}
	}

	return gunzipSync(compressed);
}

function getWindowOverrides(): RhwpWindowOverrides | null {
	if (typeof activeWindow !== "undefined") {
		return activeWindow as unknown as RhwpWindowOverrides;
	}
	if (typeof window !== "undefined") {
		return window as unknown as RhwpWindowOverrides;
	}
	return null;
}

function getEmbeddedWasmGzipPayload(): string {
	if (testWasmGzipOverride !== null && testWasmGzipOverride.length > 0) {
		return testWasmGzipOverride;
	}
	// Build-time define injected by esbuild.config.mjs (may be undefined in unbundled Vitest runs).
	if (typeof __RHWP_WASM_GZIP__ === "string" && __RHWP_WASM_GZIP__.length > 0) {
		return __RHWP_WASM_GZIP__;
	}
	const win = getWindowOverrides();
	if (win && typeof win.__RHWP_WASM_GZIP__ === "string" && win.__RHWP_WASM_GZIP__.length > 0) {
		return win.__RHWP_WASM_GZIP__;
	}
	return "";
}

function getInjectedRawWasmBytes(): Uint8Array | null {
	if (testWasmBytesOverride && testWasmBytesOverride.byteLength > 0) {
		return testWasmBytesOverride;
	}
	const win = getWindowOverrides();
	const directBytes = win?.__RHWP_WASM_BYTES__;
	if (ArrayBuffer.isView(directBytes) && directBytes.byteLength > 0) {
		return toExactUint8Array(
			new Uint8Array(directBytes.buffer, directBytes.byteOffset, directBytes.byteLength)
		);
	}
	if (directBytes instanceof ArrayBuffer && directBytes.byteLength > 0) {
		return toExactUint8Array(directBytes);
	}
	return null;
}

async function resolveRhwpWasmBytes(): Promise<Uint8Array> {
	const gzipBase64 = getEmbeddedWasmGzipPayload();
	if (gzipBase64.length > 0) {
		const compressed = decodeBase64ToBytes(gzipBase64);
		return decompressGzipBytes(compressed);
	}

	const rawBytes = getInjectedRawWasmBytes();
	if (rawBytes) {
		return rawBytes;
	}

	throw new Error(
		"Unable to initialize @rhwp/core WASM: embedded __RHWP_WASM_GZIP__ payload is empty and no test WASM bytes were registered."
	);
}

function estimateFallbackTextWidth(font: string, text: string): number {
	const sizeMatch = /(\d+(?:\.\d+)?)px/i.exec(font);
	const px = sizeMatch ? Number.parseFloat(sizeMatch[1] ?? "13.33") : 13.33;
	const fontSize = Number.isFinite(px) && px > 0 ? px : 13.33;
	let width = 0;
	for (let i = 0; i < text.length; i += 1) {
		const code = text.charCodeAt(i);
		// CJK / Hangul / fullwidth characters occupy roughly 1em; ASCII roughly 0.55em.
		width += code >= 0x1100 ? fontSize * 0.98 : fontSize * 0.55;
	}
	return width;
}

function ensureMeasureTextWidthHook(): void {
	const win = getWindowOverrides();
	if (!win || typeof win.measureTextWidth === "function") {
		return;
	}

	let ctx: CanvasRenderingContext2D | null = null;
	let canvasAttempted = false;
	let lastFont = "";

	win.measureTextWidth = (font: string, text: string): number => {
		const doc =
			typeof activeDocument !== "undefined"
				? activeDocument
				: typeof window !== "undefined"
					? window.document
					: null;
		if (!canvasAttempted && doc) {
			canvasAttempted = true;
			try {
				const canvas = doc.createElement("canvas");
				ctx = canvas.getContext("2d");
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
				// Fall back to deterministic metric estimation if host canvas fails.
			}
		}
		return estimateFallbackTextWidth(font, text);
	};
}

/**
 * Registers raw `@rhwp/core` WASM bytes for unbundled Vitest unit tests so `src/`
 * never imports Node.js builtins (`node:fs`, `node:path`, etc.).
 */
export function setRhwpWasmBytesForTest(bytes: Uint8Array | ArrayBuffer | null): void {
	testWasmBytesOverride = bytes ? toExactUint8Array(bytes) : null;
}

/**
 * Registers a Base64-encoded gzipped `@rhwp/core` WASM payload for unit tests
 * verifying the embedded `__RHWP_WASM_GZIP__` decompression path.
 */
export function setRhwpWasmGzipForTest(gzipBase64: string | null): void {
	testWasmGzipOverride = gzipBase64 && gzipBase64.length > 0 ? gzipBase64 : null;
}

/**
 * Lazily initializes the `@rhwp/core` WASM runtime once per session with zero network access.
 * Safe to call concurrently from multiple HWP/HWPX opens; zero overhead when viewing other formats.
 */
export function ensureRhwpInitialized(): Promise<RhwpCoreModule> {
	if (initialized) {
		return Promise.resolve(rhwpModule);
	}
	if (initPromise) {
		return initPromise;
	}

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
			// Panic hook is optional diagnostic instrumentation.
		}

		initialized = true;
		return rhwpModule;
	})().catch((error: unknown) => {
		initPromise = null;
		throw error;
	});

	return initPromise;
}

export function isRhwpInitialized(): boolean {
	return initialized;
}

/**
 * Resets cached loader state for unit tests verifying lazy initialization and gzip decompression paths.
 */
export function resetRhwpLoaderForTests(clearOverrides = false): void {
	initPromise = null;
	initialized = false;
	if (clearOverrides) {
		testWasmBytesOverride = null;
		testWasmGzipOverride = null;
	}
}
