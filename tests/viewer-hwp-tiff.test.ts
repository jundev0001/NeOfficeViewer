import { readFileSync } from "node:fs";
import { resolve } from "node:path";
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
	decodeBase64ToBytes,
	decompressGzipBytes,
	ensureRhwpInitialized,
	extractEquationsFromHwpxBytes,
	HwpFormatAdapter,
	isRhwpInitialized,
	resetRhwpLoaderForTests,
	setRhwpWasmBytesForTest,
	setRhwpWasmGzipForTest,
} from "../src/formats/hwp";
import { TiffFormatAdapter } from "../src/formats/tiff";
import type { HwpDocument } from "@rhwp/core";
import { extractEquationsByPage } from "../src/formats/hwp/equation-extractor";
import { buildHwpOutline } from "../src/formats/hwp/hwp-content";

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
});
