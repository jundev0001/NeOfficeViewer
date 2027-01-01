import type { HwpDocument } from "@rhwp/core";
import type { App } from "obsidian";
import { readFileSync } from "node:fs";
import { resolve } from "node:path";
import { brotliCompressSync, constants as zlibConstants } from "node:zlib";
import { gzipSync, unzipSync, zipSync } from "fflate";
import UTIF from "utif2";
import { afterEach, beforeAll, describe, expect, it, vi } from "vitest";
import {
	CorruptedDocumentError,
	PasswordRequiredError,
	type FormatRenderContext,
	type FormatRenderSession,
} from "../src/contracts/types";
import {
	buildHwpOutline,
	decodeBase64ToBytes,
	decompressGzipBytes,
	ensureRhwpInitialized,
	extractEquationsByPage,
	extractEquationsFromHwpxBytes,
	HwpFormatAdapter,
	isRhwpInitialized,
	resetRhwpLoaderForTests,
	setRhwpWasmBytesForTest,
	setRhwpWasmGzipForTest,
} from "../src/formats/hwp";
import { copyImageElementAsPng, hwpTableRowsToMarkdown, renderReflowedHwpPageHtml } from "../src/formats/hwp/hwp-content";
import { decodeBase91ToBytes, decodeEmbeddedPayload, decompressBrotliBytes } from "../src/formats/hwp/rhwp-loader";
import { TiffFormatAdapter } from "../src/formats/tiff";
import { classifyTiffTouchSwipe } from "../src/formats/tiff/tiff-adapter";
import NeOfficeViewerPlugin from "../src/main";
import { NeOfficeCacheStore } from "../src/storage/indexeddb-cache";

const utf8Decoder = new TextDecoder("utf-8");

const WASM_PATH = resolve("node_modules/@rhwp/core/rhwp_bg.wasm");
let rawWasmBytes: Uint8Array;

function toExactArrayBuffer(bytes: Uint8Array): ArrayBuffer {
	const copy = new ArrayBuffer(bytes.byteLength);
	new Uint8Array(copy).set(bytes);
	return copy;
}

function bytesToBase64(bytes: Uint8Array): string {
	let binary = "";
	const chunkSize = 0x8000;
	for (let i = 0; i < bytes.byteLength; i += chunkSize) {
		const slice = bytes.subarray(i, Math.min(i + chunkSize, bytes.byteLength));
		let part = "";
		for (let j = 0; j < slice.byteLength; j += 1) {
			part += String.fromCharCode(slice[j] ?? 0);
		}
		binary += part;
	}
	return btoa(binary);
}

const BASE91_TEST_ALPHABET =
	"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789!#$%&()*+,-./:;<=>?@[]^_`{|}~";

function encodeBase91ForTest(bytes: Uint8Array): string {
	if (bytes.byteLength === 0) return "";
	let out = "";
	let b = 0;
	let n = 0;
	for (let i = 0; i < bytes.byteLength; i += 1) {
		b |= (bytes[i] ?? 0) << n;
		n += 8;
		if (n > 13) {
			let v = b & 8191;
			if (v > 88) {
				b >>>= 13;
				n -= 13;
			} else {
				v = b & 16383;
				b >>>= 14;
				n -= 14;
			}
			out += BASE91_TEST_ALPHABET[v % 91] ?? "";
			out += BASE91_TEST_ALPHABET[(v / 91) | 0] ?? "";
		}
	}
	if (n > 0) {
		out += BASE91_TEST_ALPHABET[b % 91] ?? "";
		if (n > 7 || b > 90) {
			out += BASE91_TEST_ALPHABET[(b / 91) | 0] ?? "";
		}
	}
	return out;
}

function createSolidRgba(
	width: number,
	height: number,
	r: number,
	g: number,
	b: number,
	a = 255
): Uint8Array {
	const rgba = new Uint8Array(width * height * 4);
	for (let i = 0; i < width * height; i += 1) {
		rgba[i * 4] = r;
		rgba[i * 4 + 1] = g;
		rgba[i * 4 + 2] = b;
		rgba[i * 4 + 3] = a;
	}
	return rgba;
}

function buildMultiPageTiff(
	pages: ReadonlyArray<{
		width: number;
		height: number;
		rgba: Uint8Array;
		dpiX: number;
		dpiY: number;
	}>
): Uint8Array {
	const pixelOffsetBase = 4096;
	let currentPixelOffset = pixelOffsetBase;
	const ifds: Record<string, unknown>[] = [];
	const pixelChunks: Uint8Array[] = [];

	for (const page of pages) {
		const byteCount = page.width * page.height * 4;
		ifds.push({
			t256: [page.width],
			t257: [page.height],
			t258: [8, 8, 8, 8],
			t259: [1],
			t262: [2],
			t273: [currentPixelOffset],
			t277: [4],
			t278: [page.height],
			t279: [byteCount],
			t282: [[page.dpiX, 1]],
			t283: [[page.dpiY, 1]],
			t284: [1],
			t296: [2],
			t338: [1],
		});
		pixelChunks.push(page.rgba);
		currentPixelOffset += byteCount;
	}

	const headerBytes = new Uint8Array(UTIF.encode(ifds));
	const total = new Uint8Array(currentPixelOffset);
	total.set(headerBytes, 0);

	let offset = pixelOffsetBase;
	for (const chunk of pixelChunks) {
		total.set(chunk, offset);
		offset += chunk.byteLength;
	}
	return total;
}

function createRenderContext(
	overrides: Partial<FormatRenderContext> & {
		data: ArrayBuffer;
		filePath: string;
		fileName: string;
		extension: FormatRenderContext["extension"];
	}
): FormatRenderContext {
	const containerEl = window.document.createElement("div");
	window.document.body.appendChild(containerEl);
	return {
		containerEl,
		themeMode: "original",
		wordLayout: "page",
		enableMathClickCopy: true,
		...overrides,
	};
}

async function buildSampleHangulFixtures(): Promise<{
	hwpxBytes: Uint8Array;
	hwpBytes: Uint8Array;
	encryptedHwpxBytes: Uint8Array;
}> {
	const rhwp = await ensureRhwpInitialized();
	const doc = rhwp.HwpDocument.createEmpty();
	try {
		doc.createBlankDocument();
		doc.insertText(0, 0, 0, "한글 문서 뷰어 통합 테스트 보고서");
		doc.insertParagraph(0, 1);
		doc.insertText(0, 1, 0, "분수 수식 검증: ");
		doc.insertEquation(0, 1, 9, "{a+b} OVER {c}", 1000, 0);

		doc.insertParagraph(0, 2);
		const tableRes = JSON.parse(doc.createTable(0, 2, 0, 2, 2)) as {
			paraIdx?: number;
			controlIdx?: number;
		};
		const tableParaIdx = tableRes.paraIdx ?? 2;
		const tableCtrlIdx = tableRes.controlIdx ?? 0;
		doc.insertTextInCell(0, tableParaIdx, tableCtrlIdx, 0, 0, 0, "항목");
		doc.insertTextInCell(0, tableParaIdx, tableCtrlIdx, 1, 0, 0, "값");
		doc.insertTextInCell(0, tableParaIdx, tableCtrlIdx, 2, 0, 0, "매출액");
		doc.insertTextInCell(0, tableParaIdx, tableCtrlIdx, 3, 0, 0, "120억원");

		const pageBreakPara = doc.getParagraphCount(0);
		doc.insertParagraph(0, pageBreakPara);
		doc.insertPageBreak(0, pageBreakPara, 0);
		const lastParaIdx = Math.max(pageBreakPara, doc.getParagraphCount(0) - 1);
		doc.insertText(0, lastParaIdx, 0, "두 번째 페이지 본문 내용입니다.");

		const hwpxBytes = doc.exportHwpx();
		const hwpBytes = doc.exportHwp();
		const encryptedHwpxBytes = doc.exportHwpxWithPassword("secret-123");
		return { hwpxBytes, hwpBytes, encryptedHwpxBytes };
	} finally {
		doc.free();
	}
}

const activeSessions: FormatRenderSession[] = [];

beforeAll(() => {
	const fileBuf = readFileSync(WASM_PATH);
	rawWasmBytes = new Uint8Array(fileBuf.buffer, fileBuf.byteOffset, fileBuf.byteLength);
});

afterEach(() => {
	while (activeSessions.length > 0) {
		activeSessions.pop()?.destroy();
	}
	window.document.body.replaceChildren();
	vi.restoreAllMocks();
});

describe("rhwp-loader WASM initialization & gzip decompression", () => {
	it("decompresses gzipped base64 WASM payload and initializes @rhwp/core lazily", async () => {
		resetRhwpLoaderForTests(true);
		expect(isRhwpInitialized()).toBe(false);

		const samplePayload = new TextEncoder().encode("NeOfficeViewer @rhwp/core gzip check");
		const sampleGzipped = gzipSync(samplePayload, { level: 9 });
		const sampleBase64 = bytesToBase64(sampleGzipped);
		const roundTripped = await decompressGzipBytes(decodeBase64ToBytes(sampleBase64));
		expect(Array.from(roundTripped)).toEqual(Array.from(samplePayload));

		// Compress the real rhwp_bg.wasm with fflate.gzipSync and feed it through setRhwpWasmGzipForTest
		const realGzipped = gzipSync(rawWasmBytes, { level: 1 });
		const realGzipBase64 = bytesToBase64(realGzipped);
		setRhwpWasmGzipForTest(realGzipBase64);

		const mod = await ensureRhwpInitialized();
		expect(isRhwpInitialized()).toBe(true);
		expect(typeof mod.HwpDocument).toBe("function");

		// Also verify raw test WASM byte injection path (zero node:* imports in src/)
		resetRhwpLoaderForTests(true);
		expect(isRhwpInitialized()).toBe(false);
		setRhwpWasmBytesForTest(rawWasmBytes);
		const modFromRaw = await ensureRhwpInitialized();
		expect(isRhwpInitialized()).toBe(true);
		expect(typeof modFromRaw.HwpDocument).toBe("function");
	});

	it("round-trips Base91 payloads across empty, 1-byte, odd-length, all-256-byte, and multi-KB binary data with zero JSON escaping", () => {
		expect(BASE91_TEST_ALPHABET).toHaveLength(91);
		expect(new Set(BASE91_TEST_ALPHABET).size).toBe(91);
		expect(BASE91_TEST_ALPHABET).not.toMatch(/["'\\\s]/);
		const esbuildSource = readFileSync(resolve("esbuild.config.mjs"), "utf8");
		expect(esbuildSource).toContain(`"${BASE91_TEST_ALPHABET}"`);

		// Empty payload
		expect(Array.from(decodeBase91ToBytes(""))).toEqual([]);
		expect(Array.from(decodeBase91ToBytes("  \n\t\r  "))).toEqual([]);

		// Every single 1-byte value (0..255)
		for (let byte = 0; byte < 256; byte += 1) {
			const input = new Uint8Array([byte]);
			const encoded = encodeBase91ForTest(input);
			expect(JSON.stringify(encoded).length).toBe(encoded.length + 2);
			const decoded = decodeBase91ToBytes(encoded);
			expect(decoded.byteOffset).toBe(0);
			expect(decoded.byteLength).toBe(decoded.buffer.byteLength);
			expect(Array.from(decoded)).toEqual([byte]);
		}

		// All 256 byte values in one buffer + boundary / odd lengths (including 6-byte trailing n=7, b>90 case)
		const allBytes = Uint8Array.from({ length: 256 }, (_, i) => i);
		const edgePayloads: Uint8Array[] = [
			new Uint8Array([0xff, 0xff]),
			new Uint8Array([0x00, 0x00, 0x00]),
			new Uint8Array([0x00, 0x00, 0x00, 0x00, 0x00, 0xff]),
			new Uint8Array([0x12, 0x34, 0x56, 0x78, 0x9a, 0xbc, 0xde]),
			allBytes,
		];
		for (const length of [5, 13, 15, 31, 101, 257, 16385]) {
			const buf = new Uint8Array(length);
			let state = 0x9e3779b9 ^ length;
			for (let i = 0; i < length; i += 1) {
				state = (Math.imul(state, 1664525) + 1013904223) >>> 0;
				buf[i] = (state >>> 24) & 0xff;
			}
			edgePayloads.push(buf);
		}

		for (const payload of edgePayloads) {
			const encoded = encodeBase91ForTest(payload);
			expect(JSON.stringify(`b91:${encoded}`).length).toBe(encoded.length + 6);
			const decoded = decodeBase91ToBytes(encoded);
			expect(decoded.byteOffset).toBe(0);
			expect(decoded.byteLength).toBe(decoded.buffer.byteLength);
			expect(decoded).toEqual(payload);
		}

		// Ignores embedded whitespace cleanly
		const sampleEncoded = encodeBase91ForTest(allBytes);
		const withWhitespace = `${sampleEncoded.slice(0, 40)}\n  \t${sampleEncoded.slice(40, 120)}\r\n ${sampleEncoded.slice(120)}`;
		expect(decodeBase91ToBytes(withWhitespace)).toEqual(allBytes);
	});

	it("decodes Base64 via single-pass LUT identically to atob across padding, whitespace, and binary payloads", () => {
		expect(Array.from(decodeBase64ToBytes(""))).toEqual([]);
		expect(Array.from(decodeBase64ToBytes(" \t\r\n "))).toEqual([]);

		const atobBytes = (b64: string): Uint8Array => {
			const binary = atob(b64.replace(/\s+/g, ""));
			const out = new Uint8Array(binary.length);
			for (let i = 0; i < binary.length; i += 1) out[i] = binary.charCodeAt(i) & 0xff;
			return out;
		};

		// Padding variants: == (len % 3 === 1), = (len % 3 === 2), none (len % 3 === 0), and unpadded
		for (const len of [1, 2, 3, 4, 5, 6, 7, 15, 256, 4097]) {
			const bytes = Uint8Array.from({ length: len }, (_, i) => (i * 37 + len) & 0xff);
			const b64 = bytesToBase64(bytes);
			const decoded = decodeBase64ToBytes(b64);
			expect(decoded.byteOffset).toBe(0);
			expect(decoded.byteLength).toBe(decoded.buffer.byteLength);
			expect(decoded).toEqual(bytes);
			expect(decoded).toEqual(atobBytes(b64));

			// Unpadded variant
			const unpadded = b64.replace(/=+$/, "");
			expect(decodeBase64ToBytes(unpadded)).toEqual(bytes);
			expect(decodeBase64ToBytes(unpadded)).toEqual(atobBytes(unpadded));

			// Embedded whitespace variant
			const spaced = `  ${b64.slice(0, 2)}\n${b64.slice(2, Math.max(2, b64.length - 1))}\t${b64.slice(Math.max(2, b64.length - 1))}  `;
			expect(decodeBase64ToBytes(spaced)).toEqual(bytes);
		}

		// Invalid inputs fail cleanly
		for (const bad of ["Y", "YQ=", "YWJj=", "====", "YW=Jj", "YWJ!"]) {
			expect(() => decodeBase64ToBytes(bad)).toThrow();
		}
	});

	it("initializes @rhwp/core from b91:-prefixed gzipped WASM payload and decompresses both exact and sliced Uint8Array inputs", async () => {
		const sample = new TextEncoder().encode("NeOfficeViewer Base91 gzip stream payload");
		const sampleGzip = gzipSync(sample, { level: 9 });
		const b91Payload = `b91:${encodeBase91ForTest(sampleGzip)}`;
		const decodedExact = decodeEmbeddedPayload(b91Payload);
		expect(decodedExact.byteOffset).toBe(0);
		expect(decodedExact.byteLength).toBe(decodedExact.buffer.byteLength);
		expect(Array.from(await decompressGzipBytes(decodedExact))).toEqual(Array.from(sample));

		// Also verify non-zero-offset subarray slice fallback inside decompressGzipBytes
		const padded = new Uint8Array(sampleGzip.byteLength + 8);
		padded.set(sampleGzip, 4);
		const sliced = padded.subarray(4, 4 + sampleGzip.byteLength);
		expect(Array.from(await decompressGzipBytes(sliced))).toEqual(Array.from(sample));

		// End-to-end @rhwp/core initialization from real b91:-prefixed gzipped rhwp_bg.wasm
		resetRhwpLoaderForTests(true);
		expect(isRhwpInitialized()).toBe(false);
		const realGzipped = gzipSync(rawWasmBytes, { level: 1 });
		setRhwpWasmGzipForTest(`b91:${encodeBase91ForTest(realGzipped)}`);

		const mod = await ensureRhwpInitialized();
		expect(isRhwpInitialized()).toBe(true);
		expect(typeof mod.HwpDocument).toBe("function");

		// Restore raw WASM override for subsequent test suites
		resetRhwpLoaderForTests(true);
		setRhwpWasmBytesForTest(rawWasmBytes);
	});

	it("initializes @rhwp/core from br91:-prefixed Brotli WASM payload and decompresses exact and sliced Uint8Array inputs", async () => {
		const sample = new TextEncoder().encode("NeOfficeViewer Base91 Brotli stream payload");
		const sampleBrotli = new Uint8Array(
			brotliCompressSync(sample, {
				params: { [zlibConstants.BROTLI_PARAM_QUALITY]: 5 },
			})
		);
		const br91Payload = `br91:${encodeBase91ForTest(sampleBrotli)}`;
		const decodedExact = decodeEmbeddedPayload(br91Payload);
		expect(Array.from(decompressBrotliBytes(decodedExact))).toEqual(Array.from(sample));

		// Also verify non-zero-offset subarray slice handling inside decompressBrotliBytes
		const padded = new Uint8Array(sampleBrotli.byteLength + 8);
		padded.set(sampleBrotli, 4);
		const sliced = padded.subarray(4, 4 + sampleBrotli.byteLength);
		expect(Array.from(decompressBrotliBytes(sliced))).toEqual(Array.from(sample));

		// End-to-end @rhwp/core initialization from real br91:-prefixed Brotli rhwp_bg.wasm
		resetRhwpLoaderForTests(true);
		expect(isRhwpInitialized()).toBe(false);
		const realBrotli = new Uint8Array(
			brotliCompressSync(rawWasmBytes, {
				params: { [zlibConstants.BROTLI_PARAM_QUALITY]: 4 },
			})
		);
		setRhwpWasmGzipForTest(`br91:${encodeBase91ForTest(realBrotli)}`);

		const mod = await ensureRhwpInitialized();
		expect(isRhwpInitialized()).toBe(true);
		expect(typeof mod.HwpDocument).toBe("function");

		// Restore raw WASM override for subsequent test suites
		resetRhwpLoaderForTests(true);
		setRhwpWasmBytesForTest(rawWasmBytes);
	});
});

describe("NeOfficeViewerPlugin zero-contention startup indexing deferral", () => {
	it("defers initial syncVaultIndex past onLayoutReady and cancels pending timers on onunload", async () => {
		vi.useFakeTimers();
		try {
			const createPlugin = () => {
				let layoutReadyCb: (() => void) | null = null;
				const app = {
					appId: "startup-defer-test",
					vault: {
						getName: () => "StartupDeferVault",
						getFiles: () => [],
						on: vi.fn(() => ({})),
					},
					workspace: {
						onLayoutReady: vi.fn((cb: () => void) => {
							layoutReadyCb = cb;
						}),
						on: vi.fn(() => ({})),
					},
				} as unknown as App;
				const plugin = new NeOfficeViewerPlugin(app, {
					id: "ne-office-viewer",
					name: "NeOfficeViewer",
					version: "0.1.0",
					minAppVersion: "1.5.0",
					author: "jundev0001",
					description: "Test",
				});
				vi.spyOn(plugin, "registerExtensions").mockImplementation(() => {});
				return { plugin, triggerLayoutReady: () => layoutReadyCb?.() };
			};

			// Case 1: unloads before deferred timer fires -> syncVaultIndex never called
			const earlyUnload = createPlugin();
			await earlyUnload.plugin.onload();
			const earlySyncSpy = vi.spyOn(earlyUnload.plugin.indexer, "syncVaultIndex").mockResolvedValue({
				totalFiles: 0,
				indexedCount: 0,
				skippedCachedCount: 0,
				skippedFailedCount: 0,
				removedCount: 0,
			});
			earlyUnload.triggerLayoutReady();
			expect(earlySyncSpy).not.toHaveBeenCalled();

			vi.advanceTimersByTime(1000);
			expect(earlySyncSpy).not.toHaveBeenCalled();
			earlyUnload.plugin.onunload();

			vi.advanceTimersByTime(5000);
			expect(earlySyncSpy).not.toHaveBeenCalled();

			// Case 2: stays loaded -> syncVaultIndex fires after 1500ms deferral window
			const normalBoot = createPlugin();
			await normalBoot.plugin.onload();
			const bootSyncSpy = vi.spyOn(normalBoot.plugin.indexer, "syncVaultIndex").mockResolvedValue({
				totalFiles: 0,
				indexedCount: 0,
				skippedCachedCount: 0,
				skippedFailedCount: 0,
				removedCount: 0,
			});
			normalBoot.triggerLayoutReady();
			expect(bootSyncSpy).not.toHaveBeenCalled();

			vi.advanceTimersByTime(1499);
			expect(bootSyncSpy).not.toHaveBeenCalled();

			vi.advanceTimersByTime(1);
			expect(bootSyncSpy).toHaveBeenCalledTimes(1);
			normalBoot.plugin.onunload();

			// Case 3: uses requestIdleCallback when available and cancels it on onunload
			const ricDesc = Object.getOwnPropertyDescriptor(window, "requestIdleCallback");
			const cicDesc = Object.getOwnPropertyDescriptor(window, "cancelIdleCallback");
			let pendingIdleCb: IdleRequestCallback | null = null;
			const cancelIdleSpy = vi.fn(() => {
				pendingIdleCb = null;
			});
			const requestIdleSpy = vi.fn((cb: IdleRequestCallback) => {
				pendingIdleCb = cb;
				return 42;
			});
			Object.defineProperty(window, "requestIdleCallback", {
				value: requestIdleSpy,
				configurable: true,
				writable: true,
			});
			Object.defineProperty(window, "cancelIdleCallback", {
				value: cancelIdleSpy,
				configurable: true,
				writable: true,
			});
			try {
				const idleBoot = createPlugin();
				await idleBoot.plugin.onload();
				const idleSyncSpy = vi.spyOn(idleBoot.plugin.indexer, "syncVaultIndex").mockResolvedValue({
					totalFiles: 0,
					indexedCount: 0,
					skippedCachedCount: 0,
					skippedFailedCount: 0,
					removedCount: 0,
				});
				idleBoot.triggerLayoutReady();
				vi.advanceTimersByTime(1500);
				expect(requestIdleSpy).toHaveBeenCalledTimes(1);
				expect(idleSyncSpy).not.toHaveBeenCalled();

				idleBoot.plugin.onunload();
				expect(cancelIdleSpy).toHaveBeenCalledWith(42);
				expect(pendingIdleCb).toBeNull();
				expect(idleSyncSpy).not.toHaveBeenCalled();
			} finally {
				if (ricDesc) Object.defineProperty(window, "requestIdleCallback", ricDesc);
				else Reflect.deleteProperty(window, "requestIdleCallback");
				if (cicDesc) Object.defineProperty(window, "cancelIdleCallback", cicDesc);
				else Reflect.deleteProperty(window, "cancelIdleCallback");
			}
		} finally {
			vi.useRealTimers();
		}
	});
});

describe("HWP page ownership", () => {
	it("resolves section start paragraphs to one-based outline pages", () => {
		const doc = {
			pageCount: () => 5,
			getOutlineNavigation: () => '{"outline":[]}',
			getSectionCount: () => 2,
			getSectionStarts: () => "[0,0]",
			getPageOfPosition: (sec: number, para: number) => JSON.stringify({ page: sec * 3 + para }),
		} as unknown as HwpDocument;
		expect(buildHwpOutline(doc)[1]).toMatchObject({
			title: "Section 2",
			subpath: "#page=4",
			target: { kind: "page", page: 4 },
		});
	});

	it("keeps nested equations on their owning pages even when a later control has the same script", () => {
		const xml = `<sec><p/><p><tbl><tc><p><equation><script>x</script></equation></p></tc></tbl></p><p><equation><script>x</script></equation></p></sec>`;
		const bytes = zipSync({ "Contents/section1.xml": new TextEncoder().encode(xml) });
		const doc = {
			pageCount: () => 4,
			getPageControlLayout: (page: number) => JSON.stringify({
				controls: page === 3 ? [{ type: "equation", secIdx: 1, paraIdx: 2, controlIdx: 0 }] : [],
			}),
			getEquationProperties: () => '{"script":"x"}',
			getPageOfPosition: (sec: number, para: number) => JSON.stringify({ page: sec + para }),
		} as unknown as HwpDocument;
		const equations = extractEquationsByPage(doc, bytes);
		expect(equations.get(2)).toMatchObject([{ script: "x", pageIndex: 2, sectionIndex: 1, paraIndex: 1 }]);
		expect(equations.get(3)).toHaveLength(1);
		expect(equations.size).toBe(2);
	});
});

describe("HwpFormatAdapter (.hwpx / .hwp) viewer, equations, embeds & disposal", () => {
	let hwpxBytes: Uint8Array;
	let hwpBytes: Uint8Array;
	let encryptedHwpxBytes: Uint8Array;

	beforeAll(async () => {
		setRhwpWasmBytesForTest(rawWasmBytes);
		const fixtures = await buildSampleHangulFixtures();
		hwpxBytes = fixtures.hwpxBytes;
		hwpBytes = fixtures.hwpBytes;
		encryptedHwpxBytes = fixtures.encryptedHwpxBytes;
	});

	it("builds a real .hwpx package containing <hp:equation><hp:script>{a+b} OVER {c}</hp:script></hp:equation>", () => {
		const entries = unzipSync(hwpxBytes);
		const sectionKey = Object.keys(entries).find((k) =>
			/^contents\/section\d*\.xml$/i.test(k.replace(/\\/g, "/"))
		);
		expect(sectionKey).toBeDefined();
		const sectionXml = utf8Decoder.decode(entries[sectionKey ?? ""]);
		expect(sectionXml).toContain("한글 문서 뷰어 통합 테스트 보고서");
		expect(sectionXml).toContain("{a+b} OVER {c}");
		expect(extractEquationsFromHwpxBytes(hwpxBytes)).toContain("{a+b} OVER {c}");

		// Also verify direct OWPML XML extraction on a programmatically zipped .hwpx container
		const manualSectionXml = `<?xml version="1.0" encoding="UTF-8"?>
<hs:sec xmlns:hs="http://www.hancom.co.kr/hwpml/2011/section" xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph">
  <hp:p><hp:run><hp:equation><hp:script>{a+b} OVER {c}</hp:script></hp:equation></hp:run></hp:p>
</hs:sec>`;
		const manualZip = zipSync({
			"Contents/section0.xml": new TextEncoder().encode(manualSectionXml),
		});
		expect(extractEquationsFromHwpxBytes(manualZip)).toEqual(["{a+b} OVER {c}"]);
	});

	it("renders Page View SVG, toggles Continuous HTML with clickable LaTeX widget, searches, exports Markdown, and disposes cleanly", async () => {
		const clipboardWriteText = vi.fn().mockResolvedValue(undefined);
		Object.defineProperty(navigator, "clipboard", {
			value: { writeText: clipboardWriteText },
			configurable: true,
		});

		const adapter = new HwpFormatAdapter();
		const outlineUpdates: number[] = [];
		const context = createRenderContext({
			data: toExactArrayBuffer(hwpxBytes),
			filePath: "docs/report.hwpx",
			fileName: "report.hwpx",
			extension: "hwpx",
			wordLayout: "page",
			onOutlineChange: (items) => {
				outlineUpdates.push(items.length);
			},
		});

		const session = await adapter.render(context);
		activeSessions.push(session);

		expect(session.family).toBe("hwp");
		expect(outlineUpdates.length).toBeGreaterThan(0);

		// Page View renders sanitized SVG page(s)
		const rootEl = context.containerEl.querySelector<HTMLElement>(".ne-hwp-root");
		expect(rootEl).not.toBeNull();
		expect(rootEl?.getAttribute("data-hwp-layout")).toBe("page");

		const pageSvgs = context.containerEl.querySelectorAll("svg.ne-hwp-page-svg");
		expect(pageSvgs.length).toBeGreaterThanOrEqual(1);
		expect(session.sanitizationReport?.svgsSanitized ?? 0).toBeGreaterThanOrEqual(1);

		// Page View exposes converted Hancom equation as clickable LaTeX chip
		const chipEl = context.containerEl.querySelector<HTMLButtonElement>(".ne-hwp-equation-chip");
		expect(chipEl).not.toBeNull();
		expect(chipEl?.getAttribute("data-latex")).toBe("\\frac{a+b}{c}");
		expect(chipEl?.getAttribute("data-script")).toBe("{a+b} OVER {c}");

		chipEl?.click();
		await Promise.resolve();
		expect(clipboardWriteText).toHaveBeenCalledWith("$\\frac{a+b}{c}$");

		// Toggle to Continuous Reading View HTML
		session.setLayoutMode?.("continuous");
		expect(rootEl?.getAttribute("data-hwp-layout")).toBe("continuous");
		expect(context.containerEl.querySelector(".ne-hwp-continuous-paper")).not.toBeNull();
		expect(context.containerEl.textContent).toContain("한글 문서 뷰어 통합 테스트 보고서");

		// Table renders semantically in Continuous View
		const flowTable = context.containerEl.querySelector("table.ne-hwp-flow-table");
		expect(flowTable).not.toBeNull();
		expect(flowTable?.textContent).toContain("매출액");
		expect(flowTable?.textContent).toContain("120억원");

		// Clickable LaTeX math widget renders in Continuous View and copies on click
		const mathWidget = context.containerEl.querySelector<HTMLElement>(".ne-math-widget");
		expect(mathWidget).not.toBeNull();
		expect(mathWidget?.getAttribute("data-latex")).toBe("\\frac{a+b}{c}");
		expect(mathWidget?.getAttribute("role")).toBe("button");

		clipboardWriteText.mockClear();
		mathWidget?.click();
		await Promise.resolve();
		expect(clipboardWriteText).toHaveBeenCalledWith("$\\frac{a+b}{c}$");

		// In-document search & highlight
		const matches = session.search("매출액");
		expect(matches.length).toBeGreaterThanOrEqual(1);
		session.highlightMatch(0);
		expect(context.containerEl.querySelector("mark.ne-hwp-search-mark.is-active")).not.toBeNull();
		session.clearSearch();
		expect(context.containerEl.querySelectorAll("mark.ne-hwp-search-mark")).toHaveLength(0);

		// Zoom & Smart Dark Mode controls
		session.setZoom?.(1.5);
		expect(rootEl?.style.getPropertyValue("--ne-hwp-zoom")).toBe("1.5");
		session.setThemeMode?.("smart-dark");
		expect(rootEl?.classList.contains("ne-office-smart-dark")).toBe(true);

		// Navigate to page 2
		expect(session.navigateTo({ kind: "page", page: 2 })).toBe(true);

		// Markdown export includes Korean text, table, and converted LaTeX equation
		const markdown = await session.toMarkdown();
		expect(markdown).toContain("한글 문서 뷰어 통합 테스트 보고서");
		expect(markdown).toContain("매출액");
		expect(markdown).toContain("\\frac{a+b}{c}");

		// Indexing extracts full-text sections across pages
		const indexed = await adapter.extractIndexData(
			toExactArrayBuffer(hwpxBytes),
			"docs/report.hwpx",
			"hwpx",
			1700000000,
			hwpxBytes.byteLength
		);
		expect(indexed).not.toBeNull();
		expect(indexed?.family).toBe("hwp");
		expect(indexed?.title).toBe("report");
		expect(indexed?.sections.length).toBeGreaterThanOrEqual(2);
		expect(indexed?.sections[0]?.text).toContain("한글 문서 뷰어 통합 테스트 보고서");
		expect(indexed?.sections[1]?.text).toContain("두 번째 페이지 본문 내용입니다.");

		// Clean WASM disposal (and idempotent second destroy)
		session.destroy();
		expect(context.containerEl.childElementCount).toBe(0);
		expect(() => session.destroy()).not.toThrow();
		expect(await session.toMarkdown()).toBe("");
	});

	it("renders #page=1 inline embeds cleanly via renderEmbed", async () => {
		const adapter = new HwpFormatAdapter();
		const context = createRenderContext({
			data: toExactArrayBuffer(hwpxBytes),
			filePath: "docs/report.hwpx",
			fileName: "report.hwpx",
			extension: "hwpx",
		});

		const embedSession = await adapter.renderEmbed({
			...context,
			target: { kind: "page", page: 1, raw: "#page=1" },
		});
		activeSessions.push(embedSession);

		const rootEl = context.containerEl.querySelector<HTMLElement>(".ne-hwp-root");
		expect(rootEl?.classList.contains("ne-hwp-embed")).toBe(true);
		expect(context.containerEl.querySelector(".ne-hwp-subbar")).toBeNull();

		const cards = context.containerEl.querySelectorAll(".ne-hwp-page-card");
		expect(cards).toHaveLength(1);
		expect(cards[0]?.getAttribute("data-page-number")).toBe("1");
		expect(cards[0]?.querySelector("svg.ne-hwp-page-svg")).not.toBeNull();

		const embedMd = await embedSession.toMarkdown();
		expect(embedMd).toContain("한글 문서 뷰어 통합 테스트 보고서");
		expect(embedMd).not.toContain("두 번째 페이지 본문 내용입니다.");
	});

	it("renders legacy HWP 5.0 binary documents and maps password / corruption errors accurately", async () => {
		const adapter = new HwpFormatAdapter();

		// Legacy .hwp binary opens and renders SVG + equation
		const hwpContext = createRenderContext({
			data: toExactArrayBuffer(hwpBytes),
			filePath: "docs/legacy.hwp",
			fileName: "legacy.hwp",
			extension: "hwp",
		});
		const hwpSession = await adapter.render(hwpContext);
		activeSessions.push(hwpSession);
		expect(hwpContext.containerEl.querySelector("svg.ne-hwp-page-svg")).not.toBeNull();
		expect(await hwpSession.toMarkdown()).toContain("\\frac{a+b}{c}");

		// Password-protected HWPX throws PasswordRequiredError("hwp", "missing" | "incorrect")
		const missingPwContext = createRenderContext({
			data: toExactArrayBuffer(encryptedHwpxBytes),
			filePath: "docs/secret.hwpx",
			fileName: "secret.hwpx",
			extension: "hwpx",
		});
		await expect(adapter.render(missingPwContext)).rejects.toMatchObject({
			name: "PasswordRequiredError",
			format: "hwp",
			reason: "missing",
		});

		const wrongPwContext = createRenderContext({
			data: toExactArrayBuffer(encryptedHwpxBytes),
			filePath: "docs/secret.hwpx",
			fileName: "secret.hwpx",
			extension: "hwpx",
			password: "wrong-password",
		});
		await expect(adapter.render(wrongPwContext)).rejects.toSatisfy(
			(err: unknown) => err instanceof PasswordRequiredError && err.reason === "incorrect"
		);

		// Background indexing skips password-protected Hangul documents cleanly
		const skippedIndex = await adapter.extractIndexData(
			toExactArrayBuffer(encryptedHwpxBytes),
			"docs/secret.hwpx",
			"hwpx",
			1700000000,
			encryptedHwpxBytes.byteLength
		);
		expect(skippedIndex).toBeNull();

		// Correct password opens cleanly
		const okPwContext = createRenderContext({
			data: toExactArrayBuffer(encryptedHwpxBytes),
			filePath: "docs/secret.hwpx",
			fileName: "secret.hwpx",
			extension: "hwpx",
			password: "secret-123",
		});
		const unlockedSession = await adapter.render(okPwContext);
		activeSessions.push(unlockedSession);
		expect(okPwContext.containerEl.querySelector("svg.ne-hwp-page-svg")).not.toBeNull();

		// Corrupted bytes throw CorruptedDocumentError
		const badContext = createRenderContext({
			data: toExactArrayBuffer(new Uint8Array([0x00, 0x01, 0x02, 0x03, 0x04])),
			filePath: "docs/broken.hwp",
			fileName: "broken.hwp",
			extension: "hwp",
		});
		await expect(adapter.render(badContext)).rejects.toBeInstanceOf(CorruptedDocumentError);
	});

	it("attributes page 2+ table-cell equations to their actual page and resolves multi-section fallback outline pages from section boundaries", async () => {
		const rhwp = await ensureRhwpInitialized();

		// 1. Multi-page HWPX with an equation nested inside a table cell on page 2.
		const eqDoc = rhwp.HwpDocument.createEmpty();
		let page2TableEqHwpx: Uint8Array;
		try {
			eqDoc.createBlankDocument();
			eqDoc.insertText(0, 0, 0, "첫 페이지 본문");
			eqDoc.insertParagraph(0, 1);
			eqDoc.insertPageBreak(0, 1, 0);
			const page2Para = eqDoc.getParagraphCount(0) - 1;
			eqDoc.insertText(0, page2Para, 0, "두 번째 페이지 표 위 문단");
			const tablePara = eqDoc.getParagraphCount(0);
			eqDoc.insertParagraph(0, tablePara);
			eqDoc.createTable(0, tablePara, 0, 1, 1);
			const rawHwpx = eqDoc.exportHwpx();
			const entries = unzipSync(rawHwpx);
			const sectionXml = utf8Decoder.decode(entries["Contents/section0.xml"]);
			const patchedXml = sectionXml.replace(
				/(<hp:subList[^>]*><hp:p[^>]*><hp:run[^>]*>)<hp:t><\/hp:t>(<\/hp:run><\/hp:p><\/hp:subList>)/,
				`$1<hp:equation id="999" zOrder="0" numberingType="EQUATION" textWrap="TOP_AND_BOTTOM" textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" version="Equation Version 60" baseLine="89" textColor="#000000" baseUnit="1000" lineMode="CHAR" font="HYhwpEQ"><hp:script>{x+1} OVER {2}</hp:script><hp:sz width="3000" widthRelTo="ABSOLUTE" height="1000" heightRelTo="ABSOLUTE"/><hp:pos treatAsChar="1" affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="PARA" vertAlign="TOP" horzAlign="LEFT" vertOffset="0" horzOffset="0"/><hp:outMargin left="56" right="56" top="0" bottom="0"/></hp:equation>$2`
			);
			expect(patchedXml).toContain("{x+1} OVER {2}");
			entries["Contents/section0.xml"] = new TextEncoder().encode(patchedXml);
			page2TableEqHwpx = zipSync(entries, { level: 1 });
		} finally {
			eqDoc.free();
		}

		const reopenedEqDoc = new rhwp.HwpDocument(page2TableEqHwpx);
		try {
			expect(reopenedEqDoc.pageCount()).toBe(2);

			// Direct extraction with @rhwp/core assigns the table-cell equation to page index 1 (Page 2).
			const directByPage = extractEquationsByPage(reopenedEqDoc, page2TableEqHwpx);
			expect(directByPage.get(0) ?? []).toHaveLength(0);
			expect(directByPage.get(1)?.map((eq) => eq.latex)).toEqual(["\\frac{x+1}{2}"]);

			// Even when page control layout omits nested equations (raw fallback path),
			// section/paragraph ownership still attributes the equation to page index 1 (Page 2), not page 1.
			const controlLayoutSpy = vi
				.spyOn(reopenedEqDoc, "getPageControlLayout")
				.mockReturnValue(JSON.stringify({ controls: [] }));
			const rawFallbackByPage = extractEquationsByPage(reopenedEqDoc, page2TableEqHwpx);
			controlLayoutSpy.mockRestore();

			expect(rawFallbackByPage.get(0) ?? []).toHaveLength(0);
			expect(rawFallbackByPage.get(1)?.map((eq) => eq.latex)).toEqual(["\\frac{x+1}{2}"]);
			expect(rawFallbackByPage.get(1)?.[0]?.pageIndex).toBe(1);
		} finally {
			reopenedEqDoc.free();
		}

		// 2. Multi-section document where Section 1 spans Pages 1-2 and Section 2 starts on Page 3.
		const multiSecDoc = rhwp.HwpDocument.createEmpty();
		try {
			multiSecDoc.createBlankDocument();
			multiSecDoc.insertText(0, 0, 0, "Section 1 Page 1");
			multiSecDoc.insertParagraph(0, 1);
			multiSecDoc.insertPageBreak(0, 1, 0);
			const sec1Page2Para = multiSecDoc.getParagraphCount(0) - 1;
			multiSecDoc.insertText(0, sec1Page2Para, 0, "Section 1 Page 2");
			const splitPara = multiSecDoc.getParagraphCount(0);
			multiSecDoc.insertParagraph(0, splitPara);
			multiSecDoc.insertText(0, splitPara, 0, "Section 2 Page 3");
			multiSecDoc.splitSection(0, splitPara, 0);

			expect(multiSecDoc.getSectionCount()).toBe(2);
			expect(multiSecDoc.pageCount()).toBe(3);

			const outline = buildHwpOutline(multiSecDoc);
			expect(outline.map((item) => ({ title: item.title, subpath: item.subpath }))).toEqual([
				{ title: "Section 1", subpath: "#page=1" },
				{ title: "Section 2", subpath: "#page=3" },
			]);
			expect(outline[1]?.target).toEqual({ kind: "page", page: 3 });
		} finally {
			multiSecDoc.free();
		}
	});

	it("formats Hangul table rows into GFM Markdown and copies Markdown from Continuous View copy-table button", async () => {
		expect(hwpTableRowsToMarkdown([])).toBe("");
		expect(hwpTableRowsToMarkdown([[], []])).toBe("");
		expect(hwpTableRowsToMarkdown([["항목", "값"]])).toBe("| 항목 | 값 |\n| --- | --- |");
		expect(
			hwpTableRowsToMarkdown([
				["항목", "설명 | 비고"],
				["매출액", "120억원\n연간", "확정"],
			])
		).toBe("| 항목 | 설명 \\| 비고 |  |\n| --- | --- | --- |\n| 매출액 | 120억원 연간 | 확정 |");

		const clipboardWriteText = vi.fn().mockResolvedValue(undefined);
		Object.defineProperty(navigator, "clipboard", {
			value: { writeText: clipboardWriteText },
			configurable: true,
		});

		const adapter = new HwpFormatAdapter();
		const context = createRenderContext({
			data: toExactArrayBuffer(hwpxBytes),
			filePath: "docs/table-copy.hwpx",
			fileName: "table-copy.hwpx",
			extension: "hwpx",
			wordLayout: "continuous",
		});

		const session = await adapter.render(context);
		activeSessions.push(session);

		const tableWrap = context.containerEl.querySelector<HTMLElement>(".ne-hwp-flow-table-wrap");
		expect(tableWrap).not.toBeNull();
		expect(tableWrap?.querySelector("table.ne-hwp-flow-table")).not.toBeNull();

		const copyBtn = tableWrap?.querySelector<HTMLButtonElement>(".ne-hwp-table-copy-btn");
		expect(copyBtn).not.toBeNull();
		expect(copyBtn?.textContent).toBe("Copy table");

		copyBtn?.click();
		await Promise.resolve();
		expect(clipboardWriteText).toHaveBeenCalledTimes(1);
		expect(clipboardWriteText).toHaveBeenCalledWith("| 항목 | 값 |\n| --- | --- |\n| 매출액 | 120억원 |");
	});

	it("wraps Hangul continuous-view images with a PNG copy button and copies images via copyImageElementAsPng", async () => {
		const sampleDataUrl =
			"data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";
		const mockDoc = {
			renderPageHtml: () =>
				`<div class="page-body"><img src="${sampleDataUrl}" alt="Sample diagram" style="top: 12px; left: 8px;" /><img src="https://tracker.example/pixel.png" alt="Blocked" /></div>`,
			getPageControlLayout: () => JSON.stringify({ controls: [] }),
			getPageText: () => '""',
		} as unknown as HwpDocument;

		const reflowed = renderReflowedHwpPageHtml(mockDoc, 0, [], window.document, true);
		expect(reflowed.externalRefsBlocked).toBe(1);

		const imageWrap = reflowed.element.querySelector<HTMLElement>(".ne-hwp-flow-image-wrap");
		expect(imageWrap).not.toBeNull();
		const flowImg = imageWrap?.querySelector<HTMLImageElement>("img.ne-hwp-flow-image");
		expect(flowImg).not.toBeNull();
		expect(flowImg?.getAttribute("src")).toBe(sampleDataUrl);

		const copyBtn = imageWrap?.querySelector<HTMLButtonElement>("button.ne-hwp-image-copy-btn");
		expect(copyBtn).not.toBeNull();
		expect(copyBtn?.getAttribute("aria-label")).toBe("Copy image as PNG");

		const clipboardDesc = Object.getOwnPropertyDescriptor(navigator, "clipboard");
		const clipboardItemDesc = Object.getOwnPropertyDescriptor(window, "ClipboardItem");
		try {
			// 1. Graceful degradation when ClipboardItem is unavailable
			Object.defineProperty(window, "ClipboardItem", {
				value: undefined,
				configurable: true,
				writable: true,
			});
			const writeSpyWhenUnsupported = vi.fn().mockResolvedValue(undefined);
			Object.defineProperty(navigator, "clipboard", {
				value: { write: writeSpyWhenUnsupported },
				configurable: true,
			});
			expect(await copyImageElementAsPng(flowImg!)).toBe(false);
			expect(writeSpyWhenUnsupported).not.toHaveBeenCalled();

			// 2. Full mocked canvas + ClipboardItem PNG copy path
			const capturedItems: Array<Record<string, Blob>> = [];
			class MockClipboardItem {
				readonly items: Record<string, Blob>;
				constructor(items: Record<string, Blob>) {
					this.items = items;
					capturedItems.push(items);
				}
			}
			Object.defineProperty(window, "ClipboardItem", {
				value: MockClipboardItem,
				configurable: true,
				writable: true,
			});
			const clipboardWrite = vi.fn().mockResolvedValue(undefined);
			Object.defineProperty(navigator, "clipboard", {
				value: { write: clipboardWrite },
				configurable: true,
			});

			const drawImage = vi.fn();
			const fakePngBlob = new Blob([new Uint8Array([137, 80, 78, 71])], { type: "image/png" });
			vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue({
				drawImage,
			} as unknown as CanvasRenderingContext2D);
			vi.spyOn(HTMLCanvasElement.prototype, "toBlob").mockImplementation((cb) => {
				cb(fakePngBlob);
			});

			// Zero-dimension image fails gracefully
			Object.defineProperty(flowImg!, "naturalWidth", { value: 0, configurable: true });
			Object.defineProperty(flowImg!, "naturalHeight", { value: 0, configurable: true });
			flowImg!.width = 0;
			flowImg!.height = 0;
			expect(await copyImageElementAsPng(flowImg!)).toBe(false);
			expect(clipboardWrite).not.toHaveBeenCalled();

			// Valid dimensions succeed via direct call and button click
			Object.defineProperty(flowImg!, "naturalWidth", { value: 24, configurable: true });
			Object.defineProperty(flowImg!, "naturalHeight", { value: 16, configurable: true });
			expect(await copyImageElementAsPng(flowImg!)).toBe(true);
			expect(drawImage).toHaveBeenCalledWith(flowImg, 0, 0, 24, 16);
			expect(clipboardWrite).toHaveBeenCalledTimes(1);
			expect(capturedItems[0]?.["image/png"]).toBe(fakePngBlob);

			clipboardWrite.mockClear();
			copyBtn?.click();
			await vi.waitFor(() => {
				expect(clipboardWrite).toHaveBeenCalledTimes(1);
			});
		} finally {
			if (clipboardDesc) Object.defineProperty(navigator, "clipboard", clipboardDesc);
			else Reflect.deleteProperty(navigator, "clipboard");
			if (clipboardItemDesc) Object.defineProperty(window, "ClipboardItem", clipboardItemDesc);
			else Reflect.deleteProperty(window, "ClipboardItem");
		}
	});

	it("persists hwp-snapshot-v1, serves cold Page View with zero WASM init, and lazily opens WASM on Continuous View switch", async () => {
		const clipboardWriteText = vi.fn().mockResolvedValue(undefined);
		Object.defineProperty(navigator, "clipboard", {
			value: { writeText: clipboardWriteText },
			configurable: true,
		});

		const adapter = new HwpFormatAdapter();
		const cache = new NeOfficeCacheStore({ forceMemory: true });
		const getParsedSpy = vi.spyOn(cache, "getParsed");
		const setParsedSpy = vi.spyOn(cache, "setParsed");
		const filePath = "docs/cold-start.hwpx";
		const fileMtime = 1_700_000_100;
		const fileSize = hwpxBytes.byteLength;

		// 1. Warm open parses with WASM and persists hwp-snapshot-v1
		const warmContext = createRenderContext({
			data: toExactArrayBuffer(hwpxBytes),
			filePath,
			fileName: "cold-start.hwpx",
			extension: "hwpx",
			wordLayout: "page",
			fileMtime,
			fileSize,
			persistentCache: cache,
		});
		const warmSession = await adapter.render(warmContext);
		expect(getParsedSpy).toHaveBeenCalledTimes(1);
		expect(setParsedSpy).toHaveBeenCalledTimes(1);
		expect(setParsedSpy).toHaveBeenCalledWith(
			filePath,
			fileMtime,
			fileSize,
			expect.objectContaining({
				kind: "hwp-snapshot-v1",
				version: 1,
				pageCount: 2,
			}),
			expect.any(Number)
		);
		warmSession.destroy();

		// 2. Simulate cold start with uninitialized WASM loader (keeping raw test WASM bytes override)
		resetRhwpLoaderForTests(false);
		expect(isRhwpInitialized()).toBe(false);

		const outlineEvents: number[] = [];
		const coldContext = createRenderContext({
			data: toExactArrayBuffer(hwpxBytes),
			filePath,
			fileName: "cold-start.hwpx",
			extension: "hwpx",
			wordLayout: "page",
			fileMtime,
			fileSize,
			persistentCache: cache,
			onOutlineChange: (items) => {
				outlineEvents.push(items.length);
			},
		});
		const coldSession = await adapter.render(coldContext);
		activeSessions.push(coldSession);

		// ZERO WASM initialization on cold Page View render
		expect(isRhwpInitialized()).toBe(false);
		expect(getParsedSpy).toHaveBeenCalledTimes(2);
		expect(setParsedSpy).toHaveBeenCalledTimes(1);

		// Page View SVG, outline, clickable LaTeX equations, search, and Markdown work without WASM
		expect(coldContext.containerEl.querySelectorAll("svg.ne-hwp-page-svg").length).toBeGreaterThanOrEqual(1);
		expect(coldSession.getOutline()).toHaveLength(2);
		expect(outlineEvents).toEqual([2]);

		const chipEl = coldContext.containerEl.querySelector<HTMLButtonElement>(".ne-hwp-equation-chip");
		expect(chipEl).not.toBeNull();
		expect(chipEl?.getAttribute("data-latex")).toBe("\\frac{a+b}{c}");
		chipEl?.click();
		await Promise.resolve();
		expect(clipboardWriteText).toHaveBeenCalledWith("$\\frac{a+b}{c}$");

		expect(await coldSession.toMarkdown()).toContain("한글 문서 뷰어 통합 테스트 보고서");
		// Plain-text search sections match uncached search semantics (no Markdown pipe separators)
		expect(coldSession.search("매출액").length).toBeGreaterThanOrEqual(1);
		expect(coldSession.search("매출액 | 120억원")).toHaveLength(0);
		coldSession.clearSearch();
		expect(isRhwpInitialized()).toBe(false);

		// Inline embed also serves from cachedSnapshot with ZERO WASM init
		const embedContext = createRenderContext({
			data: toExactArrayBuffer(hwpxBytes),
			filePath,
			fileName: "cold-start.hwpx",
			extension: "hwpx",
			fileMtime,
			fileSize,
			persistentCache: cache,
		});
		const embedSession = await adapter.renderEmbed({
			...embedContext,
			target: { kind: "page", page: 1, raw: "#page=1" },
		});
		expect(isRhwpInitialized()).toBe(false);
		expect(embedContext.containerEl.querySelector("svg.ne-hwp-page-svg")).not.toBeNull();
		const embedMd = await embedSession.toMarkdown();
		expect(embedMd).toContain("한글 문서 뷰어 통합 테스트 보고서");
		expect(embedMd).not.toContain("두 번째 페이지 본문 내용입니다.");
		embedSession.destroy();
		expect(isRhwpInitialized()).toBe(false);

		// 3. Switching to Continuous View lazily initializes WASM and renders reflowed HTML cleanly
		coldSession.setLayoutMode?.("continuous");
		await vi.waitFor(() => {
			expect(isRhwpInitialized()).toBe(true);
			expect(coldContext.containerEl.querySelector(".ne-hwp-flow-body")).not.toBeNull();
			expect(coldContext.containerEl.querySelector("table.ne-hwp-flow-table")?.textContent).toContain("120억원");
		});
		expect(coldContext.containerEl.querySelector(".ne-hwp-root")?.getAttribute("data-hwp-layout")).toBe("continuous");
		expect(coldContext.containerEl.textContent).toContain("한글 문서 뷰어 통합 테스트 보고서");
		expect(coldContext.containerEl.querySelector(".ne-math-widget")?.getAttribute("data-latex")).toBe(
			"\\frac{a+b}{c}"
		);

		coldSession.destroy();
		expect(() => coldSession.destroy()).not.toThrow();
	});

	it("never persists password-protected .hwpx snapshots into persistentCache", async () => {
		const adapter = new HwpFormatAdapter();
		const cache = new NeOfficeCacheStore({ forceMemory: true });
		const getParsedSpy = vi.spyOn(cache, "getParsed");
		const setParsedSpy = vi.spyOn(cache, "setParsed");

		// Encrypted HWPX opened with valid password must never read or write persistentCache
		const unlockedContext = createRenderContext({
			data: toExactArrayBuffer(encryptedHwpxBytes),
			filePath: "docs/secret.hwpx",
			fileName: "secret.hwpx",
			extension: "hwpx",
			password: "secret-123",
			fileMtime: 1_700_000_200,
			fileSize: encryptedHwpxBytes.byteLength,
			persistentCache: cache,
		});
		const unlockedSession = await adapter.render(unlockedContext);
		activeSessions.push(unlockedSession);
		expect(unlockedContext.containerEl.querySelector("svg.ne-hwp-page-svg")).not.toBeNull();
		expect(getParsedSpy).not.toHaveBeenCalled();
		expect(setParsedSpy).not.toHaveBeenCalled();
		expect((await cache.getParsedStats()).count).toBe(0);

		// Encrypted HWPX without password fails with PasswordRequiredError and never writes persistentCache
		const lockedContext = createRenderContext({
			data: toExactArrayBuffer(encryptedHwpxBytes),
			filePath: "docs/secret.hwpx",
			fileName: "secret.hwpx",
			extension: "hwpx",
			fileMtime: 1_700_000_200,
			fileSize: encryptedHwpxBytes.byteLength,
			persistentCache: cache,
		});
		await expect(adapter.render(lockedContext)).rejects.toBeInstanceOf(PasswordRequiredError);
		expect(setParsedSpy).not.toHaveBeenCalled();
		expect((await cache.getParsedStats()).count).toBe(0);
	});
});

describe("TiffFormatAdapter multi-page viewer, controls & inline embeds", () => {
	const twoPageTiffBytes = buildMultiPageTiff([
		{
			width: 4,
			height: 3,
			rgba: createSolidRgba(4, 3, 220, 40, 40),
			dpiX: 150,
			dpiY: 150,
		},
		{
			width: 6,
			height: 4,
			rgba: createSolidRgba(6, 4, 40, 90, 220),
			dpiX: 300,
			dpiY: 300,
		},
	]);

	it("renders page 1, navigates to #page=2, reports dimensions/DPI/page count, zooms, and rotates cleanly", async () => {
		const adapter = new TiffFormatAdapter();
		const context = createRenderContext({
			data: toExactArrayBuffer(twoPageTiffBytes),
			filePath: "scans/fax-2page.tiff",
			fileName: "fax-2page.tiff",
			extension: "tiff",
		});

		const session = await adapter.render(context);
		activeSessions.push(session);

		expect(session.family).toBe("tiff");
		expect(session.getOutline()).toHaveLength(2);
		expect(session.getOutline()[1]?.subpath).toBe("#page=2");

		const rootEl = context.containerEl.querySelector<HTMLElement>(".ne-tiff-root");
		const imgEl = context.containerEl.querySelector<HTMLImageElement>(".ne-tiff-image");
		const metaBadgeEl = context.containerEl.querySelector<HTMLElement>(".ne-tiff-meta-badge");
		const pagerLabelEl = context.containerEl.querySelector<HTMLElement>(".ne-tiff-page-indicator");
		const thumbBtns = context.containerEl.querySelectorAll<HTMLButtonElement>(".ne-tiff-thumb");

		expect(rootEl).not.toBeNull();
		expect(rootEl?.getAttribute("data-page-count")).toBe("2");
		expect(rootEl?.getAttribute("data-current-page")).toBe("1");
		expect(rootEl?.getAttribute("data-width")).toBe("4");
		expect(rootEl?.getAttribute("data-height")).toBe("3");
		expect(metaBadgeEl?.textContent).toBe("4 × 3 px · 150 DPI · 2 pages");
		expect(pagerLabelEl?.textContent).toBe("Page 1 of 2");
		expect(thumbBtns).toHaveLength(2);
		expect(thumbBtns[0]?.classList.contains("is-active")).toBe(true);
		expect(imgEl?.src).toBeTruthy();

		// Navigate to page 2 via subpath target and verify keyboard back/forward navigation
		expect(session.navigateTo({ kind: "page", page: 2, raw: "#page=2" })).toBe(true);
		expect(rootEl?.getAttribute("data-current-page")).toBe("2");
		expect(rootEl?.getAttribute("data-width")).toBe("6");
		expect(rootEl?.getAttribute("data-height")).toBe("4");
		expect(metaBadgeEl?.textContent).toBe("6 × 4 px · 300 DPI · 2 pages");
		expect(pagerLabelEl?.textContent).toBe("Page 2 of 2");
		expect(thumbBtns[1]?.classList.contains("is-active")).toBe(true);

		rootEl?.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowLeft", bubbles: true }));
		expect(rootEl?.getAttribute("data-current-page")).toBe("1");
		rootEl?.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowRight", bubbles: true }));
		expect(rootEl?.getAttribute("data-current-page")).toBe("2");

		// Rotate clockwise (+90°) and counterclockwise (-90°)
		const rotateRightBtn = context.containerEl.querySelector<HTMLButtonElement>(
			".ne-tiff-rotate-right-btn"
		);
		const rotateLeftBtn = context.containerEl.querySelector<HTMLButtonElement>(
			".ne-tiff-rotate-left-btn"
		);
		rotateRightBtn?.click();
		expect(rootEl?.getAttribute("data-rotation")).toBe("90");
		expect(imgEl?.style.getPropertyValue("--ne-tiff-rotation")).toBe("90deg");

		rotateRightBtn?.click();
		expect(rootEl?.getAttribute("data-rotation")).toBe("180");

		rotateLeftBtn?.click();
		expect(rootEl?.getAttribute("data-rotation")).toBe("90");
		expect(imgEl?.style.getPropertyValue("--ne-tiff-rotation")).toBe("90deg");

		// Zoom via session API and toolbar controls
		session.setZoom?.(2);
		expect(rootEl?.classList.contains("ne-tiff-zoom-custom")).toBe(true);
		expect(rootEl?.getAttribute("data-zoom")).toBe("2");
		expect(rootEl?.style.getPropertyValue("--ne-tiff-zoom")).toBe("2");
		expect(imgEl?.style.getPropertyValue("--ne-tiff-display-w")).toBe("12px");
		expect(imgEl?.style.getPropertyValue("--ne-tiff-display-h")).toBe("8px");

		const zoomOutBtn = context.containerEl.querySelector<HTMLButtonElement>(".ne-tiff-zoom-out-btn");
		zoomOutBtn?.click();
		expect(rootEl?.getAttribute("data-zoom")).toBe("1.75");

		const fitBtn = context.containerEl.querySelector<HTMLButtonElement>(".ne-tiff-fit-btn");
		fitBtn?.click();
		expect(rootEl?.classList.contains("ne-tiff-zoom-fit")).toBe(true);

		// Smart dark mode toggle
		session.setThemeMode?.("smart-dark");
		expect(rootEl?.classList.contains("ne-office-smart-dark")).toBe(true);

		// Markdown & search index metadata
		const md = await session.toMarkdown();
		expect(md).toContain("![[scans/fax-2page.tiff]]");
		expect(md).toContain("Pages: 2");
		expect(md).toContain("6 × 4 px · 300 DPI");

		const indexed = await adapter.extractIndexData(
			toExactArrayBuffer(twoPageTiffBytes),
			"scans/fax-2page.tiff",
			"tiff",
			1700000000,
			twoPageTiffBytes.byteLength
		);
		expect(indexed?.family).toBe("tiff");
		expect(indexed?.sections).toHaveLength(2);
		expect(indexed?.sections[1]?.subpath).toBe("#page=2");

		// Clean disposal
		session.destroy();
		expect(context.containerEl.childElementCount).toBe(0);
	});

	it("renders a targeted inline embed for #page=2 via renderEmbed", async () => {
		const adapter = new TiffFormatAdapter();
		const context = createRenderContext({
			data: toExactArrayBuffer(twoPageTiffBytes),
			filePath: "scans/fax-2page.tiff",
			fileName: "fax-2page.tiff",
			extension: "tiff",
		});

		const embedSession = await adapter.renderEmbed({
			...context,
			target: { kind: "page", page: 2, raw: "#page=2" },
		});
		activeSessions.push(embedSession);

		const rootEl = context.containerEl.querySelector<HTMLElement>(".ne-tiff-root");
		expect(rootEl?.classList.contains("ne-tiff-embed")).toBe(true);
		expect(context.containerEl.querySelector(".ne-tiff-controls")).toBeNull();

		const cards = context.containerEl.querySelectorAll(".ne-tiff-embed-card");
		expect(cards).toHaveLength(1);
		expect(cards[0]?.getAttribute("data-page-number")).toBe("2");
		expect(cards[0]?.getAttribute("data-width")).toBe("6");
		expect(cards[0]?.getAttribute("data-height")).toBe("4");

		const imgEl = cards[0]?.querySelector<HTMLImageElement>(".ne-tiff-embed-image");
		expect(imgEl?.src).toBeTruthy();

		const captionEl = cards[0]?.querySelector<HTMLElement>(".ne-tiff-embed-caption");
		expect(captionEl?.textContent).toContain("Page 2 / 2");
		expect(captionEl?.textContent).toContain("6 × 4 px");

		expect(await embedSession.toMarkdown()).toBe("![[scans/fax-2page.tiff#page=2]]");

		embedSession.destroy();
		expect(context.containerEl.childElementCount).toBe(0);
	});

	it("supports TIFF page-number jump input (valid jump, clamping, Escape reset) and horizontal/vertical flip", async () => {
		const threePageTiffBytes = buildMultiPageTiff([
			{ width: 4, height: 3, rgba: createSolidRgba(4, 3, 200, 30, 30), dpiX: 150, dpiY: 150 },
			{ width: 6, height: 4, rgba: createSolidRgba(6, 4, 30, 180, 30), dpiX: 200, dpiY: 200 },
			{ width: 8, height: 5, rgba: createSolidRgba(8, 5, 30, 60, 220), dpiX: 300, dpiY: 300 },
		]);
		const adapter = new TiffFormatAdapter();
		const context = createRenderContext({
			data: toExactArrayBuffer(threePageTiffBytes),
			filePath: "scans/fax-3page.tiff",
			fileName: "fax-3page.tiff",
			extension: "tiff",
		});

		const session = await adapter.render(context);
		activeSessions.push(session);

		const rootEl = context.containerEl.querySelector<HTMLElement>(".ne-tiff-root");
		const imgEl = context.containerEl.querySelector<HTMLImageElement>(".ne-tiff-image");
		const pagerLabelEl = context.containerEl.querySelector<HTMLElement>(".ne-tiff-page-indicator");
		const pageInput = context.containerEl.querySelector<HTMLInputElement>(".ne-tiff-pager .ne-tiff-page-input");
		expect(pageInput).not.toBeNull();
		expect(pageInput?.type).toBe("number");
		expect(pageInput?.min).toBe("1");
		expect(pageInput?.max).toBe("3");
		expect(pageInput?.value).toBe("1");
		expect(pageInput?.getAttribute("aria-label")).toBe("Jump to page number");
		expect(pagerLabelEl?.textContent).toBe("Page 1 of 3");

		// Valid jump via Enter
		pageInput!.value = "3";
		pageInput!.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true, cancelable: true }));
		expect(rootEl?.getAttribute("data-current-page")).toBe("3");
		expect(pagerLabelEl?.textContent).toBe("Page 3 of 3");
		expect(pageInput?.value).toBe("3");

		// Clamp below min via change
		pageInput!.value = "0";
		pageInput!.dispatchEvent(new Event("change", { bubbles: true }));
		expect(rootEl?.getAttribute("data-current-page")).toBe("1");
		expect(pageInput?.value).toBe("1");

		// Clamp above max via blur
		pageInput!.value = "99";
		pageInput!.dispatchEvent(new Event("blur"));
		expect(rootEl?.getAttribute("data-current-page")).toBe("3");
		expect(pageInput?.value).toBe("3");

		// Escape restores current page without navigating
		pageInput!.value = "2";
		pageInput!.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true }));
		expect(rootEl?.getAttribute("data-current-page")).toBe("3");
		expect(pageInput?.value).toBe("3");

		// Invalid empty input restores current page on blur
		pageInput!.value = "";
		pageInput!.dispatchEvent(new Event("blur"));
		expect(rootEl?.getAttribute("data-current-page")).toBe("3");
		expect(pageInput?.value).toBe("3");

		// Arrow keys inside the input do not hijack page navigation
		pageInput!.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowLeft", bubbles: true }));
		expect(rootEl?.getAttribute("data-current-page")).toBe("3");

		// Horizontal & vertical flip toggles CSS vars, data attributes, and aria-pressed
		const flipHBtn = context.containerEl.querySelector<HTMLButtonElement>(".ne-tiff-flip-h-btn");
		const flipVBtn = context.containerEl.querySelector<HTMLButtonElement>(".ne-tiff-flip-v-btn");
		expect(flipHBtn).not.toBeNull();
		expect(flipVBtn).not.toBeNull();
		expect(flipHBtn?.getAttribute("aria-label")).toBe("Flip horizontally");
		expect(flipVBtn?.getAttribute("aria-label")).toBe("Flip vertically");
		expect(flipHBtn?.getAttribute("aria-pressed")).toBe("false");
		expect(flipVBtn?.getAttribute("aria-pressed")).toBe("false");
		expect(rootEl?.getAttribute("data-flip-h")).toBe("false");
		expect(rootEl?.getAttribute("data-flip-v")).toBe("false");
		expect(imgEl?.style.getPropertyValue("--ne-tiff-scale-x")).toBe("1");
		expect(imgEl?.style.getPropertyValue("--ne-tiff-scale-y")).toBe("1");

		flipHBtn?.click();
		expect(flipHBtn?.getAttribute("aria-pressed")).toBe("true");
		expect(flipHBtn?.classList.contains("is-active")).toBe(true);
		expect(rootEl?.getAttribute("data-flip-h")).toBe("true");
		expect(imgEl?.style.getPropertyValue("--ne-tiff-scale-x")).toBe("-1");
		expect(imgEl?.style.getPropertyValue("--ne-tiff-scale-y")).toBe("1");

		flipVBtn?.click();
		expect(flipVBtn?.getAttribute("aria-pressed")).toBe("true");
		expect(flipVBtn?.classList.contains("is-active")).toBe(true);
		expect(rootEl?.getAttribute("data-flip-v")).toBe("true");
		expect(imgEl?.style.getPropertyValue("--ne-tiff-scale-x")).toBe("-1");
		expect(imgEl?.style.getPropertyValue("--ne-tiff-scale-y")).toBe("-1");

		flipHBtn?.click();
		expect(flipHBtn?.getAttribute("aria-pressed")).toBe("false");
		expect(rootEl?.getAttribute("data-flip-h")).toBe("false");
		expect(imgEl?.style.getPropertyValue("--ne-tiff-scale-x")).toBe("1");
		expect(imgEl?.style.getPropertyValue("--ne-tiff-scale-y")).toBe("-1");
	});

	it("classifyTiffTouchSwipe enforces distance, horizontal ratio, elapsed time, and zoom guard", () => {
		expect(classifyTiffTouchSwipe(-80, 10, 200, true)).toBe(1);
		expect(classifyTiffTouchSwipe(80, -10, 200, true)).toBe(-1);
		expect(classifyTiffTouchSwipe(-48, 0, 600, true)).toBe(1);
		expect(classifyTiffTouchSwipe(48, 0, 0, true)).toBe(-1);

		expect(classifyTiffTouchSwipe(-47, 0, 150, true)).toBe(0);
		expect(classifyTiffTouchSwipe(47, 0, 150, true)).toBe(0);

		expect(classifyTiffTouchSwipe(-60, 40, 150, true)).toBe(0);
		expect(classifyTiffTouchSwipe(60, -40, 150, true)).toBe(0);
		expect(classifyTiffTouchSwipe(-61, 40, 150, true)).toBe(1);

		expect(classifyTiffTouchSwipe(-100, 0, 601, true)).toBe(0);
		expect(classifyTiffTouchSwipe(-100, 0, -1, true)).toBe(0);

		expect(classifyTiffTouchSwipe(-100, 0, 150, false)).toBe(0);
		expect(classifyTiffTouchSwipe(100, 0, 150, false)).toBe(0);

		expect(classifyTiffTouchSwipe(Number.NaN, 0, 150, true)).toBe(0);
		expect(classifyTiffTouchSwipe(-100, 0, Number.POSITIVE_INFINITY, true)).toBe(0);
	});

	it("supports TIFF touch swipe navigation, zoomed ignore, two-finger pinch-to-zoom without post-pinch swipe, and destroy() cleanup", async () => {
		const threePageTiffBytes = buildMultiPageTiff([
			{ width: 4, height: 3, rgba: createSolidRgba(4, 3, 200, 30, 30), dpiX: 150, dpiY: 150 },
			{ width: 6, height: 4, rgba: createSolidRgba(6, 4, 30, 180, 30), dpiX: 200, dpiY: 200 },
			{ width: 8, height: 5, rgba: createSolidRgba(8, 5, 30, 60, 220), dpiX: 300, dpiY: 300 },
		]);
		const adapter = new TiffFormatAdapter();
		const context = createRenderContext({
			data: toExactArrayBuffer(threePageTiffBytes),
			filePath: "scans/touch-3page.tiff",
			fileName: "touch-3page.tiff",
			extension: "tiff",
		});

		const session = await adapter.render(context);
		activeSessions.push(session);

		const rootEl = context.containerEl.querySelector<HTMLElement>(".ne-tiff-root");
		const stageEl = context.containerEl.querySelector<HTMLElement>(".ne-tiff-stage");
		expect(rootEl).not.toBeNull();
		expect(stageEl).not.toBeNull();
		const removeSpy = vi.spyOn(stageEl!, "removeEventListener");

		const makeTouchEvent = (
			type: "touchstart" | "touchmove" | "touchend" | "touchcancel",
			touches: ReadonlyArray<{ clientX: number; clientY: number }>,
			changedTouches: ReadonlyArray<{ clientX: number; clientY: number }> = touches
		): TouchEvent => {
			const evt = new Event(type, { bubbles: true, cancelable: true }) as unknown as TouchEvent;
			Object.defineProperty(evt, "touches", { value: touches, configurable: true });
			Object.defineProperty(evt, "changedTouches", { value: changedTouches, configurable: true });
			return evt;
		};

		// Swipe left -> next page (1 -> 2 -> 3)
		stageEl!.dispatchEvent(makeTouchEvent("touchstart", [{ clientX: 240, clientY: 120 }]));
		stageEl!.dispatchEvent(makeTouchEvent("touchend", [], [{ clientX: 120, clientY: 125 }]));
		expect(rootEl?.getAttribute("data-current-page")).toBe("2");

		stageEl!.dispatchEvent(makeTouchEvent("touchstart", [{ clientX: 240, clientY: 120 }]));
		stageEl!.dispatchEvent(makeTouchEvent("touchend", [], [{ clientX: 140, clientY: 118 }]));
		expect(rootEl?.getAttribute("data-current-page")).toBe("3");

		// Swipe right -> previous page (3 -> 2)
		stageEl!.dispatchEvent(makeTouchEvent("touchstart", [{ clientX: 100, clientY: 120 }]));
		stageEl!.dispatchEvent(makeTouchEvent("touchend", [], [{ clientX: 220, clientY: 130 }]));
		expect(rootEl?.getAttribute("data-current-page")).toBe("2");

		// Swipe is ignored while custom zoomed (> 1.05)
		session.setZoom?.(1.5);
		expect(rootEl?.classList.contains("ne-tiff-zoom-custom")).toBe(true);
		stageEl!.dispatchEvent(makeTouchEvent("touchstart", [{ clientX: 240, clientY: 120 }]));
		stageEl!.dispatchEvent(makeTouchEvent("touchend", [], [{ clientX: 100, clientY: 120 }]));
		expect(rootEl?.getAttribute("data-current-page")).toBe("2");

		// touchcancel clears active swipe gesture
		session.setZoom?.(1);
		stageEl!.dispatchEvent(makeTouchEvent("touchstart", [{ clientX: 240, clientY: 120 }]));
		stageEl!.dispatchEvent(makeTouchEvent("touchcancel", []));
		stageEl!.dispatchEvent(makeTouchEvent("touchend", [], [{ clientX: 100, clientY: 120 }]));
		expect(rootEl?.getAttribute("data-current-page")).toBe("2");

		// Two-finger pinch-out zooms in (1.0 -> 2.0 -> clamped 4.0) and sets custom mode without post-pinch swipe
		stageEl!.dispatchEvent(makeTouchEvent("touchstart", [{ clientX: 100, clientY: 100 }]));
		stageEl!.dispatchEvent(
			makeTouchEvent("touchstart", [
				{ clientX: 100, clientY: 100 },
				{ clientX: 200, clientY: 100 },
			])
		);
		const pinchOut = makeTouchEvent("touchmove", [
			{ clientX: 50, clientY: 100 },
			{ clientX: 250, clientY: 100 },
		]);
		stageEl!.dispatchEvent(pinchOut);
		expect(pinchOut.defaultPrevented).toBe(true);
		expect(rootEl?.classList.contains("ne-tiff-zoom-custom")).toBe(true);
		expect(session.getZoom?.()).toBe(2);

		const pinchClampMax = makeTouchEvent("touchmove", [
			{ clientX: 0, clientY: 100 },
			{ clientX: 600, clientY: 100 },
		]);
		stageEl!.dispatchEvent(pinchClampMax);
		expect(session.getZoom?.()).toBe(4);

		// Releasing fingers with wide horizontal drift after pinch must NOT swipe pages
		stageEl!.dispatchEvent(makeTouchEvent("touchend", [{ clientX: 0, clientY: 100 }], [{ clientX: 600, clientY: 100 }]));
		stageEl!.dispatchEvent(makeTouchEvent("touchend", [], [{ clientX: 300, clientY: 100 }]));
		expect(rootEl?.getAttribute("data-current-page")).toBe("2");

		// Two-finger pinch-in clamps to MIN_ZOOM (0.25) and next single-finger swipe still works cleanly
		session.setZoom?.(1);
		stageEl!.dispatchEvent(
			makeTouchEvent("touchstart", [
				{ clientX: 100, clientY: 120 },
				{ clientX: 300, clientY: 120 },
			])
		);
		stageEl!.dispatchEvent(
			makeTouchEvent("touchmove", [
				{ clientX: 195, clientY: 120 },
				{ clientX: 205, clientY: 120 },
			])
		);
		expect(session.getZoom?.()).toBe(0.25);
		expect(rootEl?.classList.contains("ne-tiff-zoom-custom")).toBe(true);
		stageEl!.dispatchEvent(makeTouchEvent("touchend", [], [{ clientX: 350, clientY: 120 }]));
		expect(rootEl?.getAttribute("data-current-page")).toBe("2");

		// Single-finger swipe right works at zoom <= 1.05 after multi-touch reset (2 -> 1)
		stageEl!.dispatchEvent(makeTouchEvent("touchstart", [{ clientX: 100, clientY: 120 }]));
		stageEl!.dispatchEvent(makeTouchEvent("touchend", [], [{ clientX: 220, clientY: 120 }]));
		expect(rootEl?.getAttribute("data-current-page")).toBe("1");

		// destroy() removes all 4 touch listeners cleanly
		session.destroy();
		expect(removeSpy).toHaveBeenCalledWith("touchstart", expect.any(Function));
		expect(removeSpy).toHaveBeenCalledWith("touchmove", expect.any(Function));
		expect(removeSpy).toHaveBeenCalledWith("touchend", expect.any(Function));
		expect(removeSpy).toHaveBeenCalledWith("touchcancel", expect.any(Function));

		const postDestroyPinch = makeTouchEvent("touchmove", [
			{ clientX: 50, clientY: 100 },
			{ clientX: 250, clientY: 100 },
		]);
		stageEl!.dispatchEvent(
			makeTouchEvent("touchstart", [
				{ clientX: 100, clientY: 100 },
				{ clientX: 200, clientY: 100 },
			])
		);
		stageEl!.dispatchEvent(postDestroyPinch);
		expect(postDestroyPinch.defaultPrevented).toBe(false);
	});
});
