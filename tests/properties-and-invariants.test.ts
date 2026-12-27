import { readFileSync } from "node:fs";
import { resolve } from "node:path";
import * as fc from "fast-check";
import { unzlibSync, zipSync } from "fflate";
import { afterEach, describe, expect, it } from "vitest";
import {
	formatEmbedSubpath,
	parseEmbedSubpath,
	type EmbedSubpathTarget,
	type FormatRenderContext,
	type OfficeFormatFamily,
} from "../src/contracts/types";
import { slugifyHeading } from "../src/core/legacy-doc";
import {
	createMathWidget,
	extractAllOmmlFromXml,
	formatLatexForClipboard,
	hwpEquationToLatex,
	isSafePreviewImageUrl,
	ommlElementToLatex,
	ommlToLatex,
	preloadMathJax,
} from "../src/core/math";
import {
	detectMisnamedRaster,
	ensureBmpHeader,
	isBmpBuffer,
	isDibBuffer,
	parseDibHeader,
	parseEmfHeaderDimensions,
	rgbaToPngBytes,
	tryDecodeEmfPlusImage,
	tryRenderExtendedGdiEmf,
} from "../src/core/media";
import {
	formatRelativeOoxmlTarget,
	normalizeZipPath,
	resolveMceDocument,
	resolveMceXml,
	resolveOoxmlTargetPath,
	sanitizeRelationshipsXml,
	sanitizeSvg,
	sanitizeSvgWithReport,
} from "../src/core/ooxml";
import {
	DEFAULT_OFFICE_THEME_COLORS,
	hexToRgb,
	hslToRgb,
	parseThemeColors,
	resolveDrawingColorElement,
	resolveSchemeColorHex,
	rgbToHex,
	rgbToHsl,
} from "../src/core/ooxml-charts";
import {
	findOfficeEmbedSpansInMarkdown,
	parseOfficeEmbedLink,
} from "../src/embeds/embed-parser";
import { parseRfc4180Rows } from "../src/formats/excel/csv-parser";
import {
	buildCumulativeOffsets,
	colIndexToLetter,
	computeSelectionStats,
	DEFAULT_COL_WIDTH_PX,
	DEFAULT_ROW_HEIGHT_PX,
	findOffsetIndex,
	formatRangeAddress,
	letterToColIndex,
	normalizeRange,
	parseA1Range,
	type CellRange,
	type ParsedSheetModel,
	type SheetCellData,
} from "../src/formats/excel/excel-utils";
import { VirtualExcelGrid } from "../src/formats/excel/virtual-grid";
import {
	patchUnsupportedPptxMathInSlideXml,
	PptRenderSession,
	type LoadedPptDeck,
	type PptSlideModel,
} from "../src/formats/ppt";
import { wordFormatAdapter } from "../src/formats/word";
import { NeOfficeCacheStore } from "../src/storage/indexeddb-cache";
import { resolvePageSubpathIndices } from "../src/utils/dom";

const utf8Encoder = new TextEncoder();

function toArrayBuffer(bytes: Uint8Array): ArrayBuffer {
	const copy = new ArrayBuffer(bytes.byteLength);
	new Uint8Array(copy).set(bytes);
	return copy;
}

function concatBytes(...chunks: readonly Uint8Array[]): Uint8Array {
	let total = 0;
	for (const chunk of chunks) total += chunk.byteLength;
	const out = new Uint8Array(total);
	let offset = 0;
	for (const chunk of chunks) {
		out.set(chunk, offset);
		offset += chunk.byteLength;
	}
	return out;
}

function pad4(bytes: Uint8Array): Uint8Array {
	const rem = bytes.byteLength % 4;
	if (rem === 0) return bytes;
	const out = new Uint8Array(bytes.byteLength + (4 - rem));
	out.set(bytes, 0);
	return out;
}

function buildEmfRecord(type: number, values: readonly number[] = [], floats = false): Uint8Array {
	const bytes = new Uint8Array(8 + values.length * 4);
	const v = new DataView(bytes.buffer);
	v.setUint32(0, type, true);
	v.setUint32(4, bytes.byteLength, true);
	values.forEach((n, i) => {
		if (floats) v.setFloat32(8 + i * 4, n, true);
		else v.setInt32(8 + i * 4, n, true);
	});
	return bytes;
}

function buildEmfFromRecords(
	boundsW: number,
	boundsH: number,
	frameW: number,
	frameH: number,
	records: readonly Uint8Array[]
): Uint8Array {
	const eof = new Uint8Array(20);
	const eofV = new DataView(eof.buffer);
	eofV.setUint32(0, 14, true);
	eofV.setUint32(4, 20, true);
	eofV.setUint32(16, 20, true);

	const header = new Uint8Array(88);
	const hv = new DataView(header.buffer);
	let totalBytes = header.byteLength + eof.byteLength;
	for (const r of records) totalBytes += r.byteLength;
	hv.setUint32(0, 1, true);
	hv.setUint32(4, 88, true);
	hv.setInt32(8, 0, true);
	hv.setInt32(12, 0, true);
	hv.setInt32(16, boundsW, true);
	hv.setInt32(20, boundsH, true);
	hv.setInt32(24, 0, true);
	hv.setInt32(28, 0, true);
	hv.setInt32(32, frameW, true);
	hv.setInt32(36, frameH, true);
	hv.setUint32(40, 0x464d4520, true);
	hv.setUint32(44, 0x00010000, true);
	hv.setUint32(48, totalBytes, true);
	hv.setUint32(52, records.length + 2, true);
	hv.setUint16(56, 8, true);
	hv.setInt32(72, 1920, true);
	hv.setInt32(76, 1080, true);
	hv.setInt32(80, 508, true);
	hv.setInt32(84, 286, true);
	return concatBytes(header, ...records, eof);
}

function buildEmfPlusRecord(type: number, flags: number, data: Uint8Array): Uint8Array {
	const padded = pad4(data);
	const rec = new Uint8Array(12 + padded.byteLength);
	const v = new DataView(rec.buffer);
	v.setUint16(0, type, true);
	v.setUint16(2, flags, true);
	v.setUint32(4, rec.byteLength, true);
	v.setUint32(8, data.byteLength, true);
	rec.set(padded, 12);
	return rec;
}

function buildEmrCommentEmfPlus(emfPlusRecords: readonly Uint8Array[]): Uint8Array {
	const payload = concatBytes(...emfPlusRecords);
	const dataSize = 4 + payload.byteLength;
	const recSize = 12 + dataSize;
	const rec = new Uint8Array(recSize);
	const v = new DataView(rec.buffer);
	v.setUint32(0, 70, true);
	v.setUint32(4, recSize, true);
	v.setUint32(8, dataSize, true);
	v.setUint32(12, 0x2b464d45, true);
	rec.set(payload, 16);
	return rec;
}

function buildEmfPlusBitmapObjectData(
	width: number,
	height: number,
	stride: number,
	pixelFormat: number,
	bitmapDataType: number,
	bitmapData: Uint8Array
): Uint8Array {
	const hdr = new Uint8Array(28);
	const v = new DataView(hdr.buffer);
	v.setUint32(0, 0xdbc01002, true);
	v.setUint32(4, 1, true);
	v.setInt32(8, width, true);
	v.setInt32(12, height, true);
	v.setInt32(16, stride, true);
	v.setUint32(20, pixelFormat, true);
	v.setUint32(24, bitmapDataType, true);
	return concatBytes(hdr, bitmapData);
}

function decodePngRgba(png: Uint8Array): { width: number; height: number; rgba: Uint8Array } {
	const v = new DataView(png.buffer, png.byteOffset, png.byteLength);
	let width = 0;
	let height = 0;
	const idatChunks: Uint8Array[] = [];
	let off = 8;
	while (off + 12 <= png.byteLength) {
		const chunkLen = v.getUint32(off, false);
		const type = String.fromCharCode(
			png[off + 4] ?? 0,
			png[off + 5] ?? 0,
			png[off + 6] ?? 0,
			png[off + 7] ?? 0
		);
		const dataStart = off + 8;
		if (type === "IHDR") {
			width = v.getUint32(dataStart, false);
			height = v.getUint32(dataStart + 4, false);
		} else if (type === "IDAT") {
			idatChunks.push(png.subarray(dataStart, dataStart + chunkLen));
		} else if (type === "IEND") {
			break;
		}
		off += 12 + chunkLen;
	}
	const raw = unzlibSync(concatBytes(...idatChunks));
	const rowBytes = width * 4;
	const rgba = new Uint8Array(rowBytes * height);
	for (let y = 0; y < height; y += 1) {
		rgba.set(raw.subarray(y * (rowBytes + 1) + 1, (y + 1) * (rowBytes + 1)), y * rowBytes);
	}
	return { width, height, rgba };
}

function makeSyntheticDeck(slideCount: number, width = 960, height = 540): LoadedPptDeck {
	const slides: PptSlideModel[] = Array.from({ length: slideCount }, (_, i) => ({
		index: i,
		slideNumber: i + 1,
		title: `Slide ${i + 1}`,
		bodyText: `Body ${i + 1}`,
		speakerNotes: "",
		equations: [],
		mathPlaceholders: new Map(),
	}));
	return {
		kind: "pptx",
		width,
		height,
		slides,
		sanitizationReport: {
			macrosStripped: false,
			activeXStripped: false,
			externalTrackingBlocked: 0,
			svgsSanitized: 0,
		},
		renderSlideElement: (idx, doc) => {
			const el = doc.createElement("div");
			el.textContent = `Slide ${idx + 1}`;
			return { element: el, ready: Promise.resolve(), dispose: () => {} };
		},
		disposeDeck: () => {},
	};
}

function setViewportSize(el: HTMLElement, width: number, height: number): void {
	Object.defineProperty(el, "clientWidth", { value: width, configurable: true });
	Object.defineProperty(el, "clientHeight", { value: height, configurable: true });
}

function makeSyntheticSheet(
	rowCount: number,
	colCount: number,
	merges: CellRange[],
	cells?: Map<string, SheetCellData>
): ParsedSheetModel {
	const colWidths = new Float64Array(colCount).fill(DEFAULT_COL_WIDTH_PX);
	const rowHeights = new Float64Array(rowCount).fill(DEFAULT_ROW_HEIGHT_PX);
	return {
		name: "PropSheet",
		rowCount,
		colCount,
		frozenRows: 0,
		frozenCols: 0,
		merges,
		colWidths,
		rowHeights,
		colOffsets: buildCumulativeOffsets(colWidths),
		rowOffsets: buildCumulativeOffsets(rowHeights),
		charts: [],
		images: [],
		getCell: (r, c) => cells?.get(`${r}:${c}`) ?? { raw: `R${r}C${c}`, text: `R${r}C${c}`, type: "s" },
	};
}

/** Reference textbook RFC-4180 parser for differential property testing. */
function referenceRfc4180Parse(text: string, delimiter: "," | "\t"): string[][] {
	if (text.length === 0) return [];
	const rows: string[][] = [];
	let i = 0;
	const len = text.length;
	while (i < len) {
		const row: string[] = [];
		let inRow = true;
		while (inRow) {
			if (i < len && text[i] === '"') {
				i += 1;
				let cell = "";
				while (i < len) {
					if (text[i] === '"') {
						if (i + 1 < len && text[i + 1] === '"') {
							cell += '"';
							i += 2;
						} else {
							i += 1;
							break;
						}
					} else {
						cell += text[i] ?? "";
						i += 1;
					}
				}
				// Handle any trailing unquoted chars before delimiter/newline identically
				while (i < len && text[i] !== delimiter && text[i] !== "\n" && text[i] !== "\r") {
					cell += text[i] ?? "";
					i += 1;
				}
				row.push(cell);
			} else {
				const start = i;
				while (i < len && text[i] !== delimiter && text[i] !== "\n" && text[i] !== "\r") {
					i += 1;
				}
				row.push(text.slice(start, i));
			}
			if (i < len && text[i] === delimiter) {
				i += 1;
			} else {
				if (i < len) {
					if (text[i] === "\r" && i + 1 < len && text[i + 1] === "\n") i += 2;
					else i += 1;
				}
				inRow = false;
			}
		}
		rows.push(row);
	}
	return rows;
}

function encodeRfc4180Table(
	table: readonly (readonly string[])[],
	delimiter: "," | "\t",
	eol: "\r\n" | "\n" | "\r"
): string {
	return table
		.map((row) => {
			if (row.length === 1 && row[0] === "") return '""';
			return row
				.map((cell) => {
					const needsQuote =
						cell.includes(delimiter) ||
						cell.includes('"') ||
						cell.includes("\n") ||
						cell.includes("\r");
					return needsQuote ? `"${cell.replace(/"/g, '""')}"` : cell;
				})
				.join(delimiter);
		})
		.join(eol);
}

afterEach(() => {
	document.body.innerHTML = "";
});

// ============================================================================
// PART 1: HISTORICAL BUGS (1–14) AS INVARIANTS & FAST-CHECK PROPERTIES
// ============================================================================

describe("Historical Bugs 1–2: CSS Scaling & Paper Scope Invariants", () => {
	const baseCss = readFileSync(resolve(process.cwd(), "styles/base.css"), "utf8");
	const pptCss = readFileSync(resolve(process.cwd(), "styles/ppt.css"), "utf8");

	it("1. No zoom^2 double-scaling on .ne-office-stage", () => {
		const stageRuleRe = /\.ne-office-stage\s*\{([^}]*)\}/g;
		const stageBlocks: string[] = [];
		for (let m = stageRuleRe.exec(baseCss); m !== null; m = stageRuleRe.exec(baseCss)) {
			stageBlocks.push(m[1] ?? "");
		}
		expect(stageBlocks.length).toBeGreaterThan(0);
		for (const block of stageBlocks) {
			const hasZoomProp = /\bzoom\s*:\s*var\(--ne-office-zoom/.test(block);
			const hasTransformScale = /\btransform\s*:\s*[^;]*scale\([^;]*--ne-office-zoom/.test(block);
			const hasScaledWidth = /\bwidth\s*:\s*calc\([^;]*--ne-office-zoom/.test(block);
			expect(hasZoomProp && hasTransformScale).toBe(false);
			expect(hasScaledWidth && hasTransformScale).toBe(false);
			expect(hasScaledWidth && hasZoomProp).toBe(false);
		}
	});

	it("2. .ne-office-paper layout rules isolate PPT frames/thumbs and PPT stage selector exists", () => {
		const layoutPaperRe = /\.ne-office-layout-(?:page|continuous)\s+\.ne-office-paper([^{]*)\{/g;
		const selectors: string[] = [];
		for (let m = layoutPaperRe.exec(baseCss); m !== null; m = layoutPaperRe.exec(baseCss)) {
			selectors.push(m[1] ?? "");
		}
		expect(selectors.length).toBeGreaterThanOrEqual(3);
		for (const suffix of selectors) {
			expect(suffix).toContain(":not(.ne-ppt-slide-frame)");
			expect(suffix).toContain(":not(.ne-ppt-thumb-preview)");
		}
		expect(pptCss).toMatch(/\.ne-office-stage\.ne-office-stage--ppt\s*\{[^}]*height:\s*100%/);
		expect(pptCss).toMatch(/\.ne-office-viewport\.ne-office-viewport--ppt\s*\{/);
		expect(pptCss).not.toContain(":has(");
		expect(pptCss).not.toContain("!important");
	});
});

describe("Historical Bugs 3–5: PPTX Embed fitScale, MathJax Fallback & OMML <a:rPr>", () => {
	it("3. PPTX auto-height embeds fit by width only and keep fitScale in (0, 1] regardless of clientHeight (including ch=0)", async () => {
		await fc.assert(
			fc.property(
				fc.integer({ min: 100, max: 3840 }),
				fc.integer({ min: 100, max: 2160 }),
				fc.integer({ min: 0, max: 2560 }),
				fc.oneof(fc.constant(0), fc.integer({ min: 1, max: 1600 })),
				fc.boolean(),
				(w, h, cw, ch, isSingle) => {
					const host = document.createElement("div");
					document.body.appendChild(host);
					const deck = makeSyntheticDeck(3, w, h);
					const session = new PptRenderSession({
						containerEl: host,
						filePath: "deck.pptx",
						deck,
						themeMode: "original",
						enableMathClickCopy: false,
						embedSingle: isSingle,
						embedRange: isSingle ? undefined : { startIndex: 0, endIndex: 2 },
					});

					const viewport = host.querySelector<HTMLElement>(".ne-ppt-slide-viewport")!;
					const frame = host.querySelector<HTMLElement>(".ne-ppt-slide-frame")!;

					setViewportSize(viewport, cw, ch);
					session.setZoom(1);
					const scaleAtCh = Number(frame.style.getPropertyValue("--ne-ppt-effective-scale"));

					// Changing clientHeight to 0 or 2000 must NOT alter auto-height embed scale
					setViewportSize(viewport, cw, 0);
					session.setZoom(1);
					const scaleAtZeroH = Number(frame.style.getPropertyValue("--ne-ppt-effective-scale"));

					setViewportSize(viewport, cw, 2000);
					session.setZoom(1);
					const scaleAtTallH = Number(frame.style.getPropertyValue("--ne-ppt-effective-scale"));

					const availW = Math.max(0, cw - 20);
					const rawFit = availW > 0 ? Math.min(1, availW / w) : 1;
					const expected = Math.max(0.1, Number(rawFit.toFixed(4)));

					expect(rawFit).toBeGreaterThan(0);
					expect(rawFit).toBeLessThanOrEqual(1);
					expect(scaleAtCh).toBe(expected);
					expect(scaleAtZeroH).toBe(scaleAtCh);
					expect(scaleAtTallH).toBe(scaleAtCh);

					session.destroy();
					host.remove();
				}
			),
			{ numRuns: 200 }
		);
	});

	it("4. MathJax preload & createMathWidget fallback never throw for arbitrary LaTeX strings", async () => {
		await expect(preloadMathJax()).resolves.toBeTypeOf("boolean");

		await fc.assert(
			fc.property(
				fc.string({ maxLength: 120 }),
				fc.boolean(),
				fc.boolean(),
				fc.constantFrom("default", "throwing", "custom"),
				(latex, display, enableClickCopy, mode) => {
					const mathRenderer =
						mode === "throwing"
							? {
									renderMath: () => {
										throw new Error("Simulated MathJax crash");
									},
								}
							: mode === "custom"
								? {
										renderMath: (src: string) => {
											const el = document.createElement("mjx-container");
											el.textContent = src;
											return el;
										},
									}
								: undefined;

					const widget = createMathWidget({
						latex,
						display,
						enableClickCopy,
						mathRenderer,
					});

					expect(widget).toBeInstanceOf(HTMLElement);
					expect(widget.tagName).toBe(display ? "DIV" : "SPAN");
					expect(widget.classList.contains("ne-math-widget")).toBe(true);
					expect(widget.getAttribute("data-latex")).toBe(latex.trim());
					expect(widget.getAttribute("data-display")).toBe(String(display));

					if (mode !== "custom") {
						const fb = widget.querySelector(".ne-math-fallback");
						expect(fb).not.toBeNull();
						expect(fb?.textContent).toBe(latex.trim());
					}

					const clip = formatLatexForClipboard(latex, display);
					expect(clip).toBe(display ? `$$\n${latex.trim()}\n$$` : `$${latex.trim()}$`);
				}
			),
			{ numRuns: 200 }
		);
	});

	it("5. OMML <a:rPr> preservation keeps sz, b, solidFill and strips i='1'/'true' on unsupported <a14:m> math", async () => {
		const hex6Arb = fc.stringMatching(/^[0-9A-F]{6}$/);
		const varArb = fc.stringMatching(/^[a-zA-Z]{1,4}$/);

		await fc.assert(
			fc.property(
				fc.integer({ min: 600, max: 9600 }),
				fc.constantFrom("0", "1"),
				hex6Arb,
				fc.constantFrom("1", "true"),
				varArb,
				fc.boolean(),
				(sz, bold, rgbHex, italicVal, sym, inCtrlPrOnly) => {
					const rPrXml = `<a:rPr lang="en-US" sz="${sz}" b="${bold}" i="${italicVal}"><a:solidFill><a:srgbClr val="${rgbHex}"/></a:solidFill></a:rPr>`;
					const slideXml = `<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
  <p:cSld><p:spTree><p:sp><p:txBody><a:bodyPr/><a:lstStyle/><a:p>
    <a14:m><m:oMath><m:acc>
      <m:accPr><m:chr m:val="\u0304"/>${inCtrlPrOnly ? `<m:ctrlPr>${rPrXml}</m:ctrlPr>` : ""}</m:accPr>
      <m:e><m:r>${inCtrlPrOnly ? "" : rPrXml}<m:t>${sym}</m:t></m:r></m:e>
    </m:acc></m:oMath></a14:m>
  </a:p></p:txBody></p:sp></p:spTree></p:cSld>
</p:sld>`;

					const patched = patchUnsupportedPptxMathInSlideXml(slideXml);
					expect(patched.changed).toBe(true);
					expect(patched.placeholders.size).toBe(1);

					const doc = new DOMParser().parseFromString(patched.xml, "application/xml");
					expect(doc.getElementsByTagName("parsererror")).toHaveLength(0);
					const runs = Array.from(doc.getElementsByTagName("*")).filter(
						(el) => (el.localName || el.tagName.split(":").pop()) === "r"
					);
					const markerRun = runs.find((r) => (r.textContent ?? "").includes("NEOFFICE_PPT_MATH_0"));
					expect(markerRun).toBeDefined();
					const rPr = Array.from(markerRun!.childNodes).find(
						(n): n is Element =>
							n.nodeType === 1 && ((n as Element).localName || (n as Element).tagName.split(":").pop()) === "rPr"
					);
					expect(rPr).toBeDefined();
					expect(rPr!.getAttribute("sz")).toBe(String(sz));
					expect(rPr!.getAttribute("b")).toBe(bold);
					expect(rPr!.getAttribute("i")).toBeNull();
					const srgb = Array.from(rPr!.getElementsByTagName("*")).find(
						(el) => (el.localName || el.tagName.split(":").pop()) === "srgbClr"
					);
					expect(srgb?.getAttribute("val")).toBe(rgbHex);
				}
			),
			{ numRuns: 150 }
		);
	});
});

describe("Historical Bugs 6–9: GDI EMF Ellipses, EMF+ Bitmaps, Misnamed Rasters & Gradient Deduplication", () => {
	it("6. Rotated/sheared GDI EMF ellipses emit <path> matching affine-transformed cardinal points within 0.05", async () => {
		const coordArb = fc.integer({ min: -120, max: 120 });
		const matArb = fc
			.tuple(
				fc.double({ min: -3, max: 3, noNaN: true, noDefaultInfinity: true }),
				fc.double({ min: -3, max: 3, noNaN: true, noDefaultInfinity: true }),
				fc.double({ min: -3, max: 3, noNaN: true, noDefaultInfinity: true }),
				fc.double({ min: -3, max: 3, noNaN: true, noDefaultInfinity: true }),
				fc.double({ min: -100, max: 100, noNaN: true, noDefaultInfinity: true }),
				fc.double({ min: -100, max: 100, noNaN: true, noDefaultInfinity: true })
			)
			.map(([a, b, c, d, dx, dy]) => [
				Math.fround(a),
				Math.fround(b),
				Math.fround(c),
				Math.fround(d),
				Math.fround(dx),
				Math.fround(dy),
			] as const)
			.filter(([m11, m12, m21, m22]) => Math.abs(m11 * m22 - m12 * m21) > 0.15 && (Math.abs(m12) > 0.05 || Math.abs(m21) > 0.05));

		await fc.assert(
			fc.property(
				matArb,
				coordArb,
				coordArb,
				fc.integer({ min: 4, max: 140 }),
				fc.integer({ min: 4, max: 140 }),
				fc.boolean(),
				([m11, m12, m21, m22, dx, dy], l, t, w, h, inPath) => {
					const r = l + w;
					const b = t + h;
					const ellipseRec = buildEmfRecord(42, [l, t, r, b]);
					const recs = inPath
						? [
								buildEmfRecord(35, [m11, m12, m21, m22, dx, dy], true),
								buildEmfRecord(59),
								ellipseRec,
								buildEmfRecord(60),
								buildEmfRecord(63, [0, 0, 200, 200]),
							]
						: [buildEmfRecord(35, [m11, m12, m21, m22, dx, dy], true), ellipseRec];

					const emf = buildEmfFromRecords(200, 200, 0, 0, recs);
					const svg = tryRenderExtendedGdiEmf(emf, {
						...parseEmfHeaderDimensions(emf),
						width: 200,
						height: 200,
					});
					expect(svg).not.toBeNull();
					expect(svg).not.toContain("<ellipse");

					const dMatch = /<path d="([^"]+)"/.exec(svg!);
					expect(dMatch).not.toBeNull();
					const d = dMatch![1]!;
					// Extract M x y and each C c1x c1y c2x c2y ex ey
					const mMatch = /^M(-?\d+(?:\.\d+)?) (-?\d+(?:\.\d+)?)/.exec(d);
					expect(mMatch).not.toBeNull();
					const cMatches = Array.from(
						d.matchAll(/C(-?\d+(?:\.\d+)?) (-?\d+(?:\.\d+)?) (-?\d+(?:\.\d+)?) (-?\d+(?:\.\d+)?) (-?\d+(?:\.\d+)?) (-?\d+(?:\.\d+)?)/g)
					);
					expect(cMatches).toHaveLength(4);

					const cxL = (l + r) / 2;
					const cyL = (t + b) / 2;
					const rxL = Math.abs(r - l) / 2;
					const ryL = Math.abs(b - t) / 2;
					const xf = (x: number, y: number): [number, number] => [
						x * m11 + y * m21 + dx,
						x * m12 + y * m22 + dy,
					];

					const expectedCardinals: Array<[number, number]> = [
						xf(cxL + rxL, cyL),
						xf(cxL, cyL + ryL),
						xf(cxL - rxL, cyL),
						xf(cxL, cyL - ryL),
						xf(cxL + rxL, cyL),
					];
					const actualCardinals: Array<[number, number]> = [
						[Number(mMatch![1]), Number(mMatch![2])],
						...cMatches.map((cm): [number, number] => [Number(cm[5]), Number(cm[6])]),
					];

					for (let i = 0; i < 5; i += 1) {
						expect(Math.abs(actualCardinals[i]![0] - expectedCardinals[i]![0])).toBeLessThanOrEqual(0.05);
						expect(Math.abs(actualCardinals[i]![1] - expectedCardinals[i]![1])).toBeLessThanOrEqual(0.05);
					}
				}
			),
			{ numRuns: 200 }
		);
	});

	it("7a. EMF+ multi-part PARGB bitmaps (positive/negative stride, repeated headers, interleaved metadata 0x4030/0x4009/0x4023) decode accurately", async () => {
		const pargbPixelArb = fc
			.integer({ min: 0, max: 255 })
			.chain((a) =>
				fc.tuple(
					fc.integer({ min: 0, max: a }),
					fc.integer({ min: 0, max: a }),
					fc.integer({ min: 0, max: a }),
					fc.constant(a)
				)
			);

		await fc.assert(
			fc.property(
				fc.integer({ min: 1, max: 6 }),
				fc.integer({ min: 1, max: 6 }),
				fc.boolean(),
				fc.constantFrom(0, 4, 8),
				fc.constantFrom(1, 2, 3),
				fc.boolean(),
				fc.array(pargbPixelArb, { minLength: 36, maxLength: 36 }),
				(w, h, negativeStride, rowPad, chunkCount, repeatTotalSizeOnMiddle, pixelPool) => {
					const absStride = w * 4 + rowPad;
					const stride = negativeStride ? -absStride : absStride;
					const pixelBuf = new Uint8Array(absStride * h);

					for (let y = 0; y < h; y += 1) {
						for (let x = 0; x < w; x += 1) {
							const [b, g, r, a] = pixelPool[(y * w + x) % pixelPool.length]!;
							const off = y * absStride + x * 4;
							pixelBuf[off] = b;
							pixelBuf[off + 1] = g;
							pixelBuf[off + 2] = r;
							pixelBuf[off + 3] = a;
						}
					}

					const fullObj = buildEmfPlusBitmapObjectData(w, h, stride, 0x000e200b, 0, pixelBuf);
					const totalSizeBuf = new Uint8Array(4);
					new DataView(totalSizeBuf.buffer).setUint32(0, fullObj.byteLength, true);

					const meta4030 = buildEmfPlusRecord(0x4030, 0, new Uint8Array([1, 2, 3, 4]));
					const meta4009 = buildEmfPlusRecord(0x4009, 0, new Uint8Array([5, 6, 7, 8]));
					const meta4023 = buildEmfPlusRecord(0x4023, 0, new Uint8Array([9, 10, 11, 12]));

					const objRecs: Uint8Array[] = [meta4030];
					const objId = 3;
					if (chunkCount === 1) {
						objRecs.push(buildEmfPlusRecord(0x4008, (5 << 8) | objId, fullObj));
					} else if (chunkCount === 2) {
						const split = Math.max(4, Math.floor(fullObj.byteLength / 2));
						objRecs.push(
							buildEmfPlusRecord(0x4008, 0x8000 | (5 << 8) | objId, concatBytes(totalSizeBuf, fullObj.subarray(0, split))),
							meta4009,
							buildEmfPlusRecord(0x4008, (5 << 8) | objId, fullObj.subarray(split))
						);
					} else {
						// 3 chunks including edge case where final chunk is exactly 4 bytes (tests repeated TotalObjectSize boundary!)
						const split1 = Math.max(4, Math.floor(fullObj.byteLength / 3));
						const split2 = Math.max(split1 + 4, fullObj.byteLength - 4);
						const midData = repeatTotalSizeOnMiddle
							? concatBytes(totalSizeBuf, fullObj.subarray(split1, split2))
							: fullObj.subarray(split1, split2);
						objRecs.push(
							buildEmfPlusRecord(0x4008, 0x8000 | (5 << 8) | objId, concatBytes(totalSizeBuf, fullObj.subarray(0, split1))),
							meta4009,
							buildEmfPlusRecord(0x4008, 0x8000 | (5 << 8) | objId, midData),
							meta4023,
							buildEmfPlusRecord(0x4008, (5 << 8) | objId, fullObj.subarray(split2))
						);
					}
					// DrawImage record referencing objId
					objRecs.push(buildEmfPlusRecord(0x401a, objId, new Uint8Array(16)));

					const emf = buildEmfFromRecords(200, 200, 5080, 5080, objRecs.map((r) => buildEmrCommentEmfPlus([r])));
					const decoded = tryDecodeEmfPlusImage(emf);
					expect(decoded).not.toBeNull();
					expect(decoded!.ext).toBe("png");
					expect(decoded!.width).toBe(w);
					expect(decoded!.height).toBe(h);

					const png = decodePngRgba(decoded!.bytes);
					expect(png.width).toBe(w);
					expect(png.height).toBe(h);

					for (let y = 0; y < h; y += 1) {
						const srcY = negativeStride ? h - 1 - y : y;
						for (let x = 0; x < w; x += 1) {
							const sOff = srcY * absStride + x * 4;
							const [b, g, r, a] = [
								pixelBuf[sOff]!,
								pixelBuf[sOff + 1]!,
								pixelBuf[sOff + 2]!,
								pixelBuf[sOff + 3]!,
							];
							const dOff = (y * w + x) * 4;
							const [dr, dg, db, da] = [
								png.rgba[dOff]!,
								png.rgba[dOff + 1]!,
								png.rgba[dOff + 2]!,
								png.rgba[dOff + 3]!,
							];
							expect(dr).toBeGreaterThanOrEqual(0);
							expect(dr).toBeLessThanOrEqual(255);
							expect(dg).toBeGreaterThanOrEqual(0);
							expect(dg).toBeLessThanOrEqual(255);
							expect(db).toBeGreaterThanOrEqual(0);
							expect(db).toBeLessThanOrEqual(255);
							expect(da).toBe(a);
							if (a === 0) {
								expect([dr, dg, db]).toEqual([0, 0, 0]);
							} else if (a === 255) {
								expect([dr, dg, db]).toEqual([r, g, b]);
							} else {
								const half = a >>> 1;
								expect(dr).toBe(Math.min(255, ((r * 255 + half) / a) | 0));
								expect(dg).toBe(Math.min(255, ((g * 255 + half) / a) | 0));
								expect(db).toBe(Math.min(255, ((b * 255 + half) / a) | 0));
							}
						}
					}
				}
			),
			{ numRuns: 150 }
		);
	});

	it("7b. EMF+ compressed PNG rasters with interleaved metadata records decode with exact dimensions", async () => {
		await fc.assert(
			fc.property(
				fc.integer({ min: 1, max: 12 }),
				fc.integer({ min: 1, max: 12 }),
				(w, h) => {
					const rgba = new Uint8Array(w * h * 4).fill(200);
					const pngBytes = rgbaToPngBytes(rgba, w, h);
					const objData = buildEmfPlusBitmapObjectData(w, h, 0, 0, 1, pngBytes);
					const emf = buildEmfFromRecords(200, 200, 5080, 5080, [
						buildEmrCommentEmfPlus([
							buildEmfPlusRecord(0x4030, 0, new Uint8Array(8)),
							buildEmfPlusRecord(0x4008, (5 << 8) | 1, objData),
							buildEmfPlusRecord(0x4009, 0, new Uint8Array(8)),
							buildEmfPlusRecord(0x4023, 0, new Uint8Array(8)),
						]),
					]);
					const res = tryDecodeEmfPlusImage(emf);
					expect(res).not.toBeNull();
					expect(res!.ext).toBe("png");
					expect(res!.width).toBe(w);
					expect(res!.height).toBe(h);
				}
			),
			{ numRuns: 150 }
		);
	});

	it("8. detectMisnamedRaster identifies exact format and dimensions for arbitrary PNG, JPEG, GIF, WebP (VP8/VP8L/VP8X), and BMP", async () => {
		await fc.assert(
			fc.property(
				fc.constantFrom("png", "jpeg", "gif87a", "gif89a", "webp-vp8", "webp-vp8l", "webp-vp8x", "bmp"),
				fc.integer({ min: 1, max: 4000 }),
				fc.integer({ min: 1, max: 4000 }),
				(fmt, rawW, rawH) => {
					const w = fmt === "bmp" ? Math.min(rawW, 16) : rawW;
					const h = fmt === "bmp" ? Math.min(rawH, 16) : rawH;
					let bytes: Uint8Array;
					let expectedExt: "png" | "jpeg" | "gif" | "webp" = "png";

					if (fmt === "png") {
						bytes = new Uint8Array(32);
						bytes.set([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52], 0);
						const v = new DataView(bytes.buffer);
						v.setUint32(16, w, false);
						v.setUint32(20, h, false);
						expectedExt = "png";
					} else if (fmt === "jpeg") {
						bytes = new Uint8Array([
							0xff, 0xd8, 0xff, 0xe0, 0x00, 0x04, 0x00, 0x00,
							0xff, 0xc0, 0x00, 0x0b, 0x08,
							(h >>> 8) & 0xff, h & 0xff,
							(w >>> 8) & 0xff, w & 0xff,
							0x01, 0x01, 0x11, 0x00, 0xff, 0xd9,
						]);
						expectedExt = "jpeg";
					} else if (fmt === "gif87a" || fmt === "gif89a") {
						bytes = new Uint8Array(14);
						bytes.set([0x47, 0x49, 0x46, 0x38, fmt === "gif87a" ? 0x37 : 0x39, 0x61], 0);
						const v = new DataView(bytes.buffer);
						v.setUint16(6, w, true);
						v.setUint16(8, h, true);
						expectedExt = "gif";
					} else if (fmt === "webp-vp8") {
						bytes = new Uint8Array(32);
						bytes.set([0x52, 0x49, 0x46, 0x46, 24, 0, 0, 0, 0x57, 0x45, 0x42, 0x50, 0x56, 0x50, 0x38, 0x20], 0);
						bytes.set([0x9d, 0x01, 0x2a], 23);
						const v = new DataView(bytes.buffer);
						v.setUint16(26, w & 0x3fff, true);
						v.setUint16(28, h & 0x3fff, true);
						expectedExt = "webp";
					} else if (fmt === "webp-vp8l") {
						bytes = new Uint8Array(28);
						bytes.set([0x52, 0x49, 0x46, 0x46, 20, 0, 0, 0, 0x57, 0x45, 0x42, 0x50, 0x56, 0x50, 0x38, 0x4c], 0);
						bytes[20] = 0x2f;
						const bits = ((w - 1) & 0x3fff) | (((h - 1) & 0x3fff) << 14);
						new DataView(bytes.buffer).setUint32(21, bits >>> 0, true);
						expectedExt = "webp";
					} else if (fmt === "webp-vp8x") {
						bytes = new Uint8Array(30);
						bytes.set([0x52, 0x49, 0x46, 0x46, 22, 0, 0, 0, 0x57, 0x45, 0x42, 0x50, 0x56, 0x50, 0x38, 0x58], 0);
						const wm1 = w - 1;
						const hm1 = h - 1;
						bytes[24] = wm1 & 0xff;
						bytes[25] = (wm1 >>> 8) & 0xff;
						bytes[26] = (wm1 >>> 16) & 0xff;
						bytes[27] = hm1 & 0xff;
						bytes[28] = (hm1 >>> 8) & 0xff;
						bytes[29] = (hm1 >>> 16) & 0xff;
						expectedExt = "webp";
					} else {
						const rowStride = Math.floor((w * 24 + 31) / 32) * 4;
						const dib = new Uint8Array(40 + rowStride * h);
						const dv = new DataView(dib.buffer);
						dv.setUint32(0, 40, true);
						dv.setInt32(4, w, true);
						dv.setInt32(8, h, true);
						dv.setUint16(12, 1, true);
						dv.setUint16(14, 24, true);
						bytes = ensureBmpHeader(dib);
						expectedExt = "png";
					}

					const res = detectMisnamedRaster(bytes);
					expect(res).not.toBeNull();
					expect(res!.ext).toBe(expectedExt);
					expect(res!.width).toBe(w);
					expect(res!.height).toBe(h);
				}
			),
			{ numRuns: 200 }
		);
	});

	it("9. Dense EMR_GRADIENTFILL deduplication emits at most K <linearGradient> defs for N rects using K distinct color pairs", async () => {
		const colorArb = fc.tuple(
			fc.integer({ min: 0, max: 255 }),
			fc.integer({ min: 0, max: 255 }),
			fc.integer({ min: 0, max: 255 })
		);
		const pairArb = fc.tuple(colorArb, colorArb);

		await fc.assert(
			fc.property(
				fc.array(pairArb, { minLength: 1, maxLength: 10 }),
				fc.integer({ min: 1, max: 40 }),
				fc.constantFrom(0, 1),
				(palette, rectCount, mode) => {
					const records: Uint8Array[] = [];
					const distinctNonSolid = new Set<string>();
					const hex = ([r, g, b]: readonly [number, number, number]): string =>
						`${r.toString(16).padStart(2, "0")}${g.toString(16).padStart(2, "0")}${b.toString(16).padStart(2, "0")}`;

					for (let i = 0; i < rectCount; i += 1) {
						const [c0, c1] = palette[i % palette.length]!;
						const h0 = hex(c0);
						const h1 = hex(c1);
						if (h0 !== h1) distinctNonSolid.add(`${mode}:${h0}:${h1}`);

						const rec = new Uint8Array(36 + 2 * 16 + 8);
						const v = new DataView(rec.buffer);
						v.setUint32(0, 118, true);
						v.setUint32(4, rec.byteLength, true);
						v.setUint32(24, 2, true);
						v.setUint32(28, 1, true);
						v.setUint32(32, mode, true);
						v.setInt32(36, i * 2, true);
						v.setInt32(40, 0, true);
						v.setUint16(44, c0[0] << 8, true);
						v.setUint16(46, c0[1] << 8, true);
						v.setUint16(48, c0[2] << 8, true);
						v.setInt32(52, i * 2 + 2, true);
						v.setInt32(56, 40, true);
						v.setUint16(60, c1[0] << 8, true);
						v.setUint16(62, c1[1] << 8, true);
						v.setUint16(64, c1[2] << 8, true);
						v.setUint32(68, 0, true);
						v.setUint32(72, 1, true);
						records.push(rec);
					}

					const emf = buildEmfFromRecords(rectCount * 2, 40, 0, 0, records);
					const svg = tryRenderExtendedGdiEmf(emf, {
						...parseEmfHeaderDimensions(emf),
						width: rectCount * 2,
						height: 40,
					});
					expect(svg).not.toBeNull();
					const doc = new DOMParser().parseFromString(svg!, "image/svg+xml");
					expect(doc.getElementsByTagName("parsererror")).toHaveLength(0);
					expect(doc.getElementsByTagName("rect")).toHaveLength(rectCount);
					const gradCount = doc.getElementsByTagName("linearGradient").length;
					expect(gradCount).toBeLessThanOrEqual(palette.length);
					expect(gradCount).toBe(distinctNonSolid.size);
				}
			),
			{ numRuns: 150 }
		);
	});
});

describe("Historical Bugs 10–14: PPTX Navigation/Focus/Rail, MCE Resolution, Excel Merged/Shift+Arrow & Word Page-Break Heading Embed", () => {
	it("10. PPTX slide jump clamping keeps index in [minSlideIndex, maxSlideIndex] and destroy() cleans up .ne-ppt-focus-mode", async () => {
		const jumpInputArb = fc.oneof(
			fc.integer({ min: -50, max: 100 }).map(String),
			fc.constantFrom("", "NaN", "abc", "Infinity", "-Infinity", "2.9", "-0")
		);
		const programmaticArb = fc.oneof(
			fc.integer({ min: -50, max: 100 }),
			fc.constantFrom(Number.NaN, Number.POSITIVE_INFINITY, Number.NEGATIVE_INFINITY, 1.7)
		);

		await fc.assert(
			fc.property(
				fc.integer({ min: 1, max: 15 }),
				fc.array(jumpInputArb, { minLength: 1, maxLength: 8 }),
				fc.array(programmaticArb, { minLength: 1, maxLength: 6 }),
				fc.array(fc.boolean(), { minLength: 1, maxLength: 5 }),
				(total, uiJumps, progJumps, focusToggles) => {
					const ancestor = document.createElement("div");
					ancestor.className = "ne-office-viewer";
					const host = document.createElement("div");
					ancestor.appendChild(host);
					document.body.appendChild(ancestor);

					const session = new PptRenderSession({
						containerEl: host,
						filePath: "deck.pptx",
						deck: makeSyntheticDeck(total),
						themeMode: "original",
						enableMathClickCopy: false,
					});

					const input = host.querySelector<HTMLInputElement>(".ne-ppt-slide-input")!;
					for (const raw of uiJumps) {
						input.value = raw;
						input.dispatchEvent(new Event("change"));
						const idx = session.getCurrentSlideIndex();
						expect(Number.isInteger(idx)).toBe(true);
						expect(idx).toBeGreaterThanOrEqual(0);
						expect(idx).toBeLessThanOrEqual(total - 1);
					}

					for (const target of progJumps) {
						session.goToSlide(target, true);
						const idx = session.getCurrentSlideIndex();
						expect(Number.isInteger(idx)).toBe(true);
						expect(idx).toBeGreaterThanOrEqual(0);
						expect(idx).toBeLessThanOrEqual(total - 1);
					}

					for (const on of focusToggles) {
						session.toggleFocusMode(on);
						expect(ancestor.classList.contains("ne-ppt-focus-mode")).toBe(on);
					}
					// Force focus mode on before destroy to guarantee cleanup invariant
					session.toggleFocusMode(true);
					expect(ancestor.classList.contains("ne-ppt-focus-mode")).toBe(true);
					session.destroy();
					expect(ancestor.classList.contains("ne-ppt-focus-mode")).toBe(false);
					ancestor.remove();
				}
			),
			{ numRuns: 150 }
		);
	});

	it("11. Issue #3: arbitrary thumbnail rail scroll events never mutate currentSlideIndex", async () => {
		await fc.assert(
			fc.property(
				fc.integer({ min: 3, max: 25 }),
				fc.integer({ min: 0, max: 24 }),
				fc.array(fc.integer({ min: 0, max: 3000 }), { minLength: 1, maxLength: 10 }),
				(total, startRaw, scrollPositions) => {
					const host = document.createElement("div");
					document.body.appendChild(host);
					const session = new PptRenderSession({
						containerEl: host,
						filePath: "deck.pptx",
						deck: makeSyntheticDeck(total),
						themeMode: "original",
						enableMathClickCopy: false,
					});

					const startIdx = startRaw % total;
					session.goToSlide(startIdx, true);
					const rail = host.querySelector<HTMLElement>(".ne-ppt-rail")!;
					for (const top of scrollPositions) {
						rail.scrollTop = top;
						rail.dispatchEvent(new Event("scroll"));
						expect(session.getCurrentSlideIndex()).toBe(startIdx);
					}

					session.destroy();
					host.remove();
				}
			),
			{ numRuns: 150 }
		);
	});

	it("12a. Issue #76: resolveMceXml preserves text + <a14:m><m:oMath> from Choice, removes AlternateContent, and is idempotent", async () => {
		const safeTextArb = fc.stringMatching(/^[A-Za-z0-9 _+-]{1,20}$/);
		await fc.assert(
			fc.property(safeTextArb, safeTextArb, safeTextArb, (prefixText, eqText, fbText) => {
				const xml = `<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
  <mc:AlternateContent xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">
    <mc:Choice Requires="a14">
      <p:txBody><a:p><a:r><a:t>${prefixText}</a:t></a:r><a14:m><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>${eqText}</m:t></m:r></m:oMath></a14:m></a:p></p:txBody>
    </mc:Choice>
    <mc:Fallback><p:txBody><a:p><a:r><a:t>${fbText}</a:t></a:r></a:p></p:txBody></mc:Fallback>
  </mc:AlternateContent>
</p:sp>`;

				const once = resolveMceXml(xml);
				const twice = resolveMceXml(once);
				expect(once).not.toContain("AlternateContent");
				expect(once).toContain(prefixText);
				expect(once).toContain(eqText);
				expect(twice).toBe(once);
			}),
			{ numRuns: 200 }
		);
	});

	it("12b. Adversarial & differential audit of resolveMceXml streaming scanner vs resolveMceDocument DOM reference", async () => {
		const safeIdArb = fc.stringMatching(/^[A-Za-z][A-Za-z0-9]{0,8}$/);

		// Differential test across adversarial well-formed MCE edge cases
		await fc.assert(
			fc.property(
				fc.constantFrom(
					"attr-gt",
					"attr-fake-requires",
					"attr-prefixed-requires",
					"nested-ac",
					"comment-cdata-ac",
					"self-closing-choice",
					"default-xmlns-mce",
					"rebound-non-mce-mc",
					"multi-xmlns",
					"numeric-entity-requires"
				),
				safeIdArb,
				safeIdArb,
				(scenario, tokA, tokB) => {
					let xml: string;
					switch (scenario) {
						case "attr-gt":
							xml = `<root xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><mc:AlternateContent data-expr="1 > 0"><mc:Choice data-cmp="x > y" Requires="a14"><ok>${tokA}</ok></mc:Choice><mc:Fallback><fb>${tokB}</fb></mc:Fallback></mc:AlternateContent></root>`;
							break;
						case "attr-fake-requires":
							xml = `<root xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><mc:AlternateContent><mc:Choice note='Requires="unsupported"' Requires="a14"><ok>${tokA}</ok></mc:Choice><mc:Fallback><fb>${tokB}</fb></mc:Fallback></mc:AlternateContent></root>`;
							break;
						case "attr-prefixed-requires":
							xml = `<root xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" xmlns:x="urn:x"><mc:AlternateContent><mc:Choice x:Requires="unsupported" Requires="a14"><ok>${tokA}</ok></mc:Choice><mc:Fallback><fb>${tokB}</fb></mc:Fallback></mc:AlternateContent></root>`;
							break;
						case "nested-ac":
							xml = `<root xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><mc:AlternateContent><mc:Choice Requires="a14"><outer><mc:AlternateContent><mc:Choice Requires="unknownNs"><bad/></mc:Choice><mc:Fallback><inner>${tokA}</inner></mc:Fallback></mc:AlternateContent></outer></mc:Choice><mc:Fallback><fb>${tokB}</fb></mc:Fallback></mc:AlternateContent></root>`;
							break;
						case "comment-cdata-ac":
							xml = `<root xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><!-- <mc:AlternateContent><mc:Choice Requires="a14"/></mc:AlternateContent> --><keep><![CDATA[<mc:AlternateContent/>]]></keep><mc:AlternateContent><mc:Choice Requires="a14"><ok>${tokA}</ok></mc:Choice><mc:Fallback><fb>${tokB}</fb></mc:Fallback></mc:AlternateContent></root>`;
							break;
						case "self-closing-choice":
							xml = `<root xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><mc:AlternateContent><mc:Choice Requires="a14"/><mc:Fallback><fb>${tokB}</fb></mc:Fallback></mc:AlternateContent><after>${tokA}</after></root>`;
							break;
						case "default-xmlns-mce":
							xml = `<root xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><AlternateContent xmlns="http://schemas.openxmlformats.org/markup-compatibility/2006"><Choice Requires="a14"><a14:m>${tokA}</a14:m></Choice><Fallback><fb>${tokB}</fb></Fallback></AlternateContent></root>`;
							break;
						case "rebound-non-mce-mc":
							xml = `<root xmlns:mc="http://example.com/not-mce"><mc:AlternateContent><mc:Choice Requires="a14"><ok>${tokA}</ok></mc:Choice></mc:AlternateContent></root>`;
							break;
						case "multi-xmlns":
							xml = `<root xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:AlternateContent xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><mc:Choice Requires="a14 m" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><a14:m><m:t>${tokA}</m:t></a14:m><w:t>${tokB}</w:t></mc:Choice></mc:AlternateContent></root>`;
							break;
						case "numeric-entity-requires":
							xml = `<root xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><mc:AlternateContent><mc:Choice Requires="&#x61;14"><ok>${tokA}</ok></mc:Choice><mc:Fallback><fb>${tokB}</fb></mc:Fallback></mc:AlternateContent></root>`;
							break;
					}

					const streamRes = resolveMceXml(xml);
					// Idempotency
					expect(resolveMceXml(streamRes)).toBe(streamRes);

					// Must parse as valid XML and match DOM resolver's chosen branch text content
					const streamDoc = new DOMParser().parseFromString(streamRes, "application/xml");
					expect(streamDoc.getElementsByTagName("parsererror")).toHaveLength(0);

					const refDoc = new DOMParser().parseFromString(xml, "application/xml");
					resolveMceDocument(refDoc);
					expect(streamDoc.documentElement.textContent).toBe(refDoc.documentElement.textContent);

					if (scenario === "rebound-non-mce-mc") {
						expect(streamRes).toContain("mc:AlternateContent");
					} else if (scenario !== "comment-cdata-ac") {
						expect(streamRes).not.toContain("AlternateContent");
					}
				}
			),
			{ numRuns: 200 }
		);

		// Fuzz strings never throw and are idempotent
		await fc.assert(
			fc.property(fc.string({ maxLength: 150 }), (raw) => {
				const once = resolveMceXml(raw);
				expect(resolveMceXml(once)).toBe(once);
			}),
			{ numRuns: 200 }
		);
	});

	it("13. Excel scrolled merged cells remain rendered mid-scroll and Shift+Arrow keeps anchor fixed with normalized bounds", async () => {
		const arrowArb = fc.constantFrom("ArrowUp", "ArrowDown", "ArrowLeft", "ArrowRight");

		await fc.assert(
			fc.property(
				fc.integer({ min: 55, max: 110 }),
				fc.integer({ min: 4, max: 8 }),
				fc.integer({ min: 0, max: 6 }),
				fc.integer({ min: 25, max: 45 }),
				fc.integer({ min: 0, max: 2 }),
				fc.array(arrowArb, { minLength: 1, maxLength: 10 }),
				(rowCount, colCount, mergeStartR, spanRows, mergeC, arrowSteps) => {
					const mergeEndR = Math.min(rowCount - 1, mergeStartR + spanRows);
					const cells = new Map<string, SheetCellData>([
						[`${mergeStartR}:${mergeC}`, { raw: "MERGED_BANNER", text: "MERGED_BANNER", type: "s" }],
					]);
					const sheet = makeSyntheticSheet(
						rowCount,
						colCount,
						[{ s: { r: mergeStartR, c: mergeC }, e: { r: mergeEndR, c: mergeC } }],
						cells
					);

					const host = document.createElement("div");
					document.body.appendChild(host);
					const grid = new VirtualExcelGrid(host, sheet, { onSelectionChange: () => {} });

					// Scroll so origin mergeStartR is well above viewport while mergeEndR is still inside
					const viewport = host.querySelector<HTMLElement>(".ne-excel-viewport")!;
					setViewportSize(viewport, 600, 260);
					const targetRow = Math.min(mergeEndR, mergeStartR + 18);
					viewport.scrollTop = sheet.rowOffsets[targetRow]!;
					grid.renderWindow();

					const mergedEls = host.querySelectorAll<HTMLElement>(".ne-excel-cell--merged");
					expect(mergedEls).toHaveLength(1);
					expect(mergedEls[0]!.getAttribute("data-r")).toBe(String(mergeStartR));
					expect(mergedEls[0]!.getAttribute("data-c")).toBe(String(mergeC));
					expect(mergedEls[0]!.textContent).toBe("MERGED_BANNER");

					// Bidirectional Shift+Arrow from anchor
					const anchorR = Math.min(rowCount - 1, 10);
					const anchorC = Math.min(colCount - 1, 2);
					grid.selectRange({ s: { r: anchorR, c: anchorC }, e: { r: anchorR, c: anchorC } }, false);
					let expectedFocusR = anchorR;
					let expectedFocusC = anchorC;

					for (const key of arrowSteps) {
						grid.containerEl.dispatchEvent(
							new KeyboardEvent("keydown", { key, shiftKey: true, bubbles: true })
						);
						if (key === "ArrowUp") expectedFocusR = Math.max(0, expectedFocusR - 1);
						else if (key === "ArrowDown") expectedFocusR = Math.min(rowCount - 1, expectedFocusR + 1);
						else if (key === "ArrowLeft") expectedFocusC = Math.max(0, expectedFocusC - 1);
						else expectedFocusC = Math.min(colCount - 1, expectedFocusC + 1);

						const sel = grid.getSelection();
						expect(sel.anchor).toEqual({ r: anchorR, c: anchorC });
						expect(sel.range).toEqual(
							normalizeRange({ s: { r: anchorR, c: anchorC }, e: { r: expectedFocusR, c: expectedFocusC } })
						);
					}

					grid.destroy();
					host.remove();
				}
			),
			{ numRuns: 150 }
		);
	});

	it("14. Word #heading embed preserves content across <w:br w:type='page'/> until next equal-or-higher heading", async () => {
		const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>`;
		const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;
		const docRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`;
		const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:pPr><w:outlineLvl w:val="1"/></w:pPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:pPr><w:outlineLvl w:val="2"/></w:pPr></w:style>
</w:styles>`;

		await fc.assert(
			fc.property(
				fc.integer({ min: 1, max: 2 }),
				fc.integer({ min: 1, max: 3 }),
				fc.boolean(),
				async (targetLevel, pageBreaksInside, includeSubheading) => {
					const stopLevel = targetLevel;
					const subLevel = Math.min(3, targetLevel + 1);
					const pXml: string[] = [
						`<w:p><w:pPr><w:pStyle w:val="Heading${targetLevel}"/></w:pPr><w:r><w:t>TargetHeading</w:t></w:r></w:p>`,
						`<w:p><w:r><w:t>BEFORE_BREAK_TOK</w:t></w:r></w:p>`,
					];
					const expectedTokens = ["TargetHeading", "BEFORE_BREAK_TOK"];
					for (let b = 0; b < pageBreaksInside; b += 1) {
						pXml.push(`<w:p><w:r><w:br w:type="page"/></w:r></w:p>`);
						const tok = `AFTER_BREAK_${b}_TOK`;
						pXml.push(`<w:p><w:r><w:t>${tok}</w:t></w:r></w:p>`);
						expectedTokens.push(tok);
					}
					if (includeSubheading && subLevel > targetLevel) {
						pXml.push(
							`<w:p><w:pPr><w:pStyle w:val="Heading${subLevel}"/></w:pPr><w:r><w:t>NestedSub</w:t></w:r></w:p>`,
							`<w:p><w:r><w:t>SUB_BODY_TOK</w:t></w:r></w:p>`
						);
						expectedTokens.push("NestedSub", "SUB_BODY_TOK");
					}
					pXml.push(
						`<w:p><w:pPr><w:pStyle w:val="Heading${stopLevel}"/></w:pPr><w:r><w:t>StopHeading</w:t></w:r></w:p>`,
						`<w:p><w:r><w:t>EXCLUDED_TAIL_TOK</w:t></w:r></w:p>`
					);

					const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>${pXml.join("")}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body>
</w:document>`;

					const docxBytes = zipSync(
						{
							"[Content_Types].xml": utf8Encoder.encode(contentTypesXml),
							"_rels/.rels": utf8Encoder.encode(rootRelsXml),
							"word/_rels/document.xml.rels": utf8Encoder.encode(docRelsXml),
							"word/styles.xml": utf8Encoder.encode(stylesXml),
							"word/document.xml": utf8Encoder.encode(documentXml),
						},
						{ level: 0 }
					);

					const host = document.createElement("div");
					document.body.appendChild(host);
					const ctx: FormatRenderContext & { target: EmbedSubpathTarget } = {
						containerEl: host,
						filePath: "docs/prop.docx",
						fileName: "prop.docx",
						extension: "docx",
						data: toArrayBuffer(docxBytes),
						themeMode: "original",
						wordLayout: "page",
						enableMathClickCopy: false,
						target: parseEmbedSubpath("#TargetHeading", "word"),
					};
					const session = await wordFormatAdapter.renderEmbed(ctx);
					const text = host.textContent ?? "";
					for (const tok of expectedTokens) expect(text).toContain(tok);
					expect(text).not.toContain("StopHeading");
					expect(text).not.toContain("EXCLUDED_TAIL_TOK");
					session.destroy();
					host.remove();
				}
			),
			{ numRuns: 24 }
		);
	});
});

// ============================================================================
// PART 2: SECURITY, PATH & FORMAT INVARIANTS (BUG #15 + IMPLICIT INVARIANTS)
// ============================================================================

describe("Security & Path Safety Invariants", () => {
	const pathChunkArb = fc.constantFrom("..", ".", "", "/", "\\", "word", "slides", "_rels", "media", "a.xml", "한글", "\0x");
	const zipPathArb = fc.oneof(
		fc.string({ maxLength: 100 }),
		fc.array(pathChunkArb, { minLength: 1, maxLength: 12 }).map((parts) => parts.join("/")),
		fc.array(pathChunkArb, { minLength: 1, maxLength: 12 }).map((parts) => parts.join("\\"))
	);

	it("15a. normalizeZipPath enforces canonical root-safe segments and idempotency", async () => {
		await fc.assert(
			fc.property(zipPathArb, (raw) => {
				const norm = normalizeZipPath(raw);
				expect(norm.startsWith("/")).toBe(false);
				expect(norm.endsWith("/")).toBe(false);
				expect(norm).not.toContain("\\");
				if (norm.length > 0) {
					const segs = norm.split("/");
					for (const s of segs) {
						expect(s.length).toBeGreaterThan(0);
						expect(s).not.toBe(".");
						expect(s).not.toBe("..");
					}
				}
				expect(normalizeZipPath(norm)).toBe(norm);
			}),
			{ numRuns: 300 }
		);
	});

	it("15b. resolveOoxmlTargetPath never escapes ZIP root and formatRelativeOoxmlTarget round-trips", async () => {
		await fc.assert(
			fc.property(zipPathArb, zipPathArb, (relsPath, target) => {
				const resolved = resolveOoxmlTargetPath(relsPath, target);
				expect(resolved.startsWith("/")).toBe(false);
				expect(resolved).not.toContain("\\");
				if (resolved.length > 0) {
					for (const seg of resolved.split("/")) {
						expect(seg).not.toBe(".");
						expect(seg).not.toBe("..");
						expect(seg.length).toBeGreaterThan(0);
					}
				}
				expect(normalizeZipPath(resolved)).toBe(resolved);
			}),
			{ numRuns: 300 }
		);

		const segArb = fc.stringMatching(/^[a-zA-Z0-9_-]{1,8}$/);
		await fc.assert(
			fc.property(
				fc.array(segArb, { minLength: 1, maxLength: 3 }),
				fc.array(segArb, { minLength: 1, maxLength: 3 }),
				fc.boolean(),
				(ownerSegs, targetSegs, isRootRel) => {
					const ownerDir = ownerSegs.slice(0, -1).join("/");
					const ownerFile = ownerSegs[ownerSegs.length - 1]!;
					const relsPath = ownerDir ? `${ownerDir}/_rels/${ownerFile}.xml.rels` : `_rels/${ownerFile}.xml.rels`;
					const targetPath = `${targetSegs.join("/")}.png`;
					const origTarget = isRootRel ? `/${targetPath}` : `../${targetPath}`;
					const formatted = formatRelativeOoxmlTarget(relsPath, origTarget, targetPath);
					expect(resolveOoxmlTargetPath(relsPath, formatted)).toBe(targetPath);
				}
			),
			{ numRuns: 200 }
		);
	});

	it("15c. sanitizeSvg blocks all XSS/script/event/external-network vectors (including CSS & fast-path edge cases) and is idempotent", async () => {
		const adversarialSvgArb = fc.oneof(
			fc.constant('<svg xmlns="http://www.w3.org/2000/svg"><script>alert(1)</script><rect width="10" height="10"/></svg>'),
			fc.constant('<svg xmlns="http://www.w3.org/2000/svg" onload="alert(1)"><rect onclick="alert(2)" OnMouseOver="alert(3)"/></svg>'),
			fc.constant('<svg xmlns="http://www.w3.org/2000/svg"><a href="javascript:alert(1)" onclick="alert(2)"><text>x</text></a></svg>'),
			fc.constant('<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink"><image xlink:href="https://evil.example/track.png"/><use href="//evil.example/x.svg#a"/></svg>'),
			fc.constant('<svg xmlns="http://www.w3.org/2000/svg"><foreignObject><body><script>alert(1)</script></body></foreignObject></svg>'),
			fc.constant('<svg xmlns="http://www.w3.org/2000/svg"><style>@import url("https://evil.example/a.css"); rect{fill:url(http://evil.example/x)}</style><rect/></svg>'),
			fc.constant('<svg xmlns="http://www.w3.org/2000/svg"><style>@import"https://evil.example/nospace.css";</style><rect/></svg>'),
			fc.constant('<svg xmlns="http://www.w3.org/2000/svg"><style>rect{fill:url("https://evil.example/a)b")}</style><rect/></svg>'),
			fc.constant('<svg xmlns="http://www.w3.org/2000/svg"><style>rect{fill:url(javascript:alert(1))}</style><rect/></svg>'),
			fc.constant('<svg xmlns="http://www.w3.org/2000/svg"><rect style="background:url(\'https://evil.example/a)b\')"/></svg>'),
			fc.constant('<svg xmlns="http://www.w3.org/2000/svg"><image href="data:image/svg+xml;base64,PHN2ZyBvbmxvYWQ9ImFsZXJ0KDEpIi8+"/></svg>'),
			fc.constant('<svg\x00xmlns="http://www.w3.org/2000/svg"><rect width="10" height="10"/></svg>'),
			fc.constant('<svg xmlns="http://www.w3.org/2000/svg" id="a" id="b"><rect width="10" height="10"/></svg>'),
			fc.constant('<svg xmlns="http://www.w3.org/2000/svg"><image xlink:href="data:image/png;base64,AA=="/></svg>'),
			fc.constant('<svg xmlns="http://www.w3.org/2000/svg"><style>rect{fill:url(\\68 ttps://evil.example/x)}</style><rect/></svg>'),
			fc.constant('<svg xmlns="http://www.w3.org/2000/svg"><a href="&#x6a;avascript:alert(1)"><text>x</text></a></svg>'),
			fc.constant('<svg xmlns="http://www.w3.org/2000/svg"><ScRiPt><![CDATA[alert(1)]]></ScRiPt></svg>'),
			fc.tuple(
				fc.constantFrom("http://evil.test/x", "https://evil.test/x", "//evil.test/x", "ftp://evil.test/x", "javascript:alert(1)"),
				fc.constantFrom("image", "use", "feImage", "rect"),
				fc.constantFrom("href", "xlink:href", "fill", "style")
			).map(([url, tag, attr]) => {
				const val = attr === "fill" ? `url(${url})` : attr === "style" ? `fill:url("${url}")` : url;
				return `<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink"><${tag} ${attr}="${val}"/></svg>`;
			}),
			fc.string({ maxLength: 140 })
		);

		await fc.assert(
			fc.property(adversarialSvgArb, (input) => {
				const out = sanitizeSvg(input);
				// Idempotency
				expect(sanitizeSvg(out)).toBe(out);
				// Output must NEVER contain raw NUL control characters
				expect(out).not.toContain("\x00");
				// Parse and check DOM invariants
				const doc = new DOMParser().parseFromString(out, "image/svg+xml");
				expect(doc.getElementsByTagName("parsererror")).toHaveLength(0);
				expect(doc.documentElement.localName.toLowerCase()).toBe("svg");

				const all = [doc.documentElement, ...Array.from(doc.documentElement.getElementsByTagName("*"))];
				for (const el of all) {
					const local = el.localName.toLowerCase();
					expect(["script", "foreignobject", "iframe", "object", "embed"]).not.toContain(local);
					for (let i = 0; i < el.attributes.length; i += 1) {
						const a = el.attributes[i]!;
						const nl = a.name.toLowerCase();
						const val = a.value;
						expect(nl.startsWith("on")).toBe(false);
						expect(val.toLowerCase()).not.toMatch(/\b(?:javascript|vbscript):/);
						if (local !== "a" && (nl === "href" || nl === "xlink:href")) {
							expect(val.trim().toLowerCase()).not.toMatch(/^(?:https?:|ftp:|file:|smb:|\/\/|\\\\|data:image\/svg)/);
						}
						if (nl === "style" || nl === "fill" || nl === "stroke" || nl === "filter") {
							expect(val.toLowerCase()).not.toMatch(/url\([^)]*(?:https?:|ftp:|file:|smb:|\/\/|\\\\|javascript:|vbscript:)/);
							expect(val.toLowerCase()).not.toContain("@import");
						}
					}
					if (local === "style") {
						const css = (el.textContent ?? "").toLowerCase();
						expect(css).not.toContain("@import");
						expect(css).not.toMatch(/url\([^)]*(?:https?:|ftp:|file:|smb:|\/\/|\\\\|javascript:|vbscript:)/);
					}
				}
			}),
			{ numRuns: 250 }
		);

		// Fast-path safe SVG property
		const colorArb = fc.stringMatching(/^#[0-9a-f]{6}$/);
		await fc.assert(
			fc.property(
				fc.integer({ min: 1, max: 1000 }),
				fc.integer({ min: 1, max: 1000 }),
				colorArb,
				(w, h, fill) => {
					const safe = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${w} ${h}" width="${w}px" height="${h}px"><rect x="0" y="0" width="${w}" height="${h}" fill="${fill}"/></svg>`;
					const rep = sanitizeSvgWithReport(safe);
					expect(rep.externalRefsBlocked).toBe(0);
					expect(rep.svg).toBe(safe);
					expect(sanitizeSvg(rep.svg)).toBe(rep.svg);
				}
			),
			{ numRuns: 150 }
		);
	});

	it("15d. ensureBmpHeader prepends exact 14-byte BM header for arbitrary valid DIBs and is idempotent", async () => {
		await fc.assert(
			fc.property(
				fc.constantFrom(12, 40, 52, 56, 64, 108, 124),
				fc.integer({ min: 1, max: 32 }),
				fc.integer({ min: 1, max: 32 }),
				fc.boolean(),
				fc.constantFrom(1, 4, 8, 16, 24, 32),
				(hdrSize, w, h, topDown, bpp) => {
					const actualBpp = hdrSize === 12 && bpp === 16 ? 24 : bpp;
					const paletteEntries = actualBpp <= 8 ? 1 << actualBpp : 0;
					const palBytes = paletteEntries * (hdrSize === 12 ? 3 : 4);
					const rowStride = Math.floor((w * actualBpp + 31) / 32) * 4;
					const dib = new Uint8Array(hdrSize + palBytes + rowStride * h);
					const dv = new DataView(dib.buffer);
					dv.setUint32(0, hdrSize, true);
					if (hdrSize === 12) {
						dv.setUint16(4, w, true);
						dv.setUint16(6, h, true);
						dv.setUint16(8, 1, true);
						dv.setUint16(10, actualBpp, true);
					} else {
						dv.setInt32(4, w, true);
						dv.setInt32(8, topDown ? -h : h, true);
						dv.setUint16(12, 1, true);
						dv.setUint16(14, actualBpp, true);
						dv.setUint32(16, 0, true);
					}

					const hdr = parseDibHeader(dib);
					expect(hdr).not.toBeNull();
					expect(isDibBuffer(dib)).toBe(true);
					expect(isBmpBuffer(dib)).toBe(false);

					const bmp = ensureBmpHeader(dib);
					expect(isBmpBuffer(bmp)).toBe(true);
					expect(bmp[0]).toBe(0x42);
					expect(bmp[1]).toBe(0x4d);
					const bv = new DataView(bmp.buffer, bmp.byteOffset, bmp.byteLength);
					expect(bv.getUint32(2, true)).toBe(bmp.byteLength);
					expect(bv.getUint32(10, true)).toBe(14 + hdr!.pixelDataOffsetInDib);
					expect(bv.getUint32(10, true)).toBeLessThanOrEqual(bmp.byteLength);
					expect(Array.from(bmp.subarray(14))).toEqual(Array.from(dib));

					// Idempotency
					const again = ensureBmpHeader(bmp);
					expect(again).toBe(bmp);
				}
			),
			{ numRuns: 250 }
		);

		// Random arbitrary buffers never throw, are idempotent, and if DIB->BMP keep bfOffBits <= byteLength
		await fc.assert(
			fc.property(
				fc.oneof(
					fc.uint8Array({ maxLength: 96 }),
					fc.constantFrom(3, 6).map((comp) => {
						const dib = new Uint8Array(44);
						const dv = new DataView(dib.buffer);
						dv.setUint32(0, 40, true);
						dv.setInt32(4, 1, true);
						dv.setInt32(8, 1, true);
						dv.setUint16(12, 1, true);
						dv.setUint16(14, 32, true);
						dv.setUint32(16, comp, true);
						return dib;
					})
				),
				(buf) => {
					const once = ensureBmpHeader(buf);
					const twice = ensureBmpHeader(once);
					expect(Array.from(twice)).toEqual(Array.from(once));
					if (isDibBuffer(buf) && isBmpBuffer(once)) {
						const offBits = new DataView(once.buffer, once.byteOffset, once.byteLength).getUint32(10, true);
						expect(offBits).toBeLessThanOrEqual(once.byteLength);
					}
				}
			),
			{ numRuns: 200 }
		);
	});

	it("15e. parseRfc4180Rows round-trips arbitrary 2D string tables and agrees with reference parser on fuzz inputs", async () => {
		const cellArb = fc.string({
			unit: fc.constantFrom("a", "b", ",", "\t", '"', "\r", "\n", " ", "한", "😀", "0"),
			maxLength: 16,
		});
		const rowArb = fc.array(cellArb, { minLength: 1, maxLength: 6 });
		const tableArb = fc.array(rowArb, { minLength: 1, maxLength: 8 });

		await fc.assert(
			fc.property(
				tableArb,
				fc.constantFrom<"," | "\t">(",", "\t"),
				fc.constantFrom<"\r\n" | "\n" | "\r">("\r\n", "\n", "\r"),
				(table, delimiter, eol) => {
					const encoded = encodeRfc4180Table(table, delimiter, eol);
					const decoded = parseRfc4180Rows(encoded, delimiter);
					expect(decoded).toEqual(table);
				}
			),
			{ numRuns: 250 }
		);

		// Differential test on arbitrary fuzz CSV/TSV strings (including malformed quotes, lone CR, trailing blank lines)
		const fuzzCsvArb = fc.string({
			unit: fc.constantFrom("a", "x", ",", "\t", '"', "\r", "\n", " "),
			maxLength: 80,
		});
		await fc.assert(
			fc.property(fuzzCsvArb, fc.constantFrom<"," | "\t">(",", "\t"), (raw, delimiter) => {
				expect(parseRfc4180Rows(raw, delimiter)).toEqual(referenceRfc4180Parse(raw, delimiter));
			}),
			{ numRuns: 300 }
		);
	});

	it("15f. ommlToLatex (parseXmlFast) never throws, blocks prototype leakage, and agrees with DOMParser on generated OMML", async () => {
		// Fuzz strings including prototype keys, entities, comments, CDATA, and deep nesting
		const fuzzOmmlArb = fc.oneof(
			fc.string({ maxLength: 160 }),
			fc.constant(`<m:oMath><m:r><m:t>&toString;&constructor;&valueOf;</m:t></m:r></m:oMath>`),
			fc.constant(`<m:oMath><m:r><m:rPr><m:sty m:val="toString"/></m:rPr><m:t>x</m:t></m:r></m:oMath>`),
			fc.constant(`<m:oMath><m:d><m:dPr><m:begChr m:val="constructor"/><m:endChr m:val="valueOf"/></m:dPr><m:e><m:r><m:t>x</m:t></m:r></m:e></m:d></m:oMath>`),
			fc.constant(`<m:oMath><m:acc><m:accPr><m:chr m:val="toString"/></m:accPr><m:e><m:r><m:t>x</m:t></m:r></m:e></m:acc></m:oMath>`),
			fc.constant(`<m:oMath><m:nary><m:naryPr><m:chr m:val="constructor"/></m:naryPr><m:e><m:r><m:t>x</m:t></m:r></m:e></m:nary></m:oMath>`),
			fc.constant(`${"<m:box>".repeat(3000)}<m:r><m:t>x</m:t></m:r>${"</m:box>".repeat(3000)}`)
		);

		await fc.assert(
			fc.property(fuzzOmmlArb, (xml) => {
				const out = ommlToLatex(xml);
				expect(typeof out).toBe("string");
				expect(out).not.toContain("[native code]");
				const all = extractAllOmmlFromXml(xml);
				expect(Array.isArray(all)).toBe(true);
			}),
			{ numRuns: 200 }
		);

		// Differential test: generated valid OMML with entities, CDATA, comments, > in attrs, self-closing tags
		const atomArb = fc.stringMatching(/^[a-zA-Z0-9]{1,5}$/);
		const entAtomArb = fc.constantFrom("x", "a &lt; b", "a &gt; b", "a &amp; b", "&#x03B1;", "&#946;", "a<!--c-->b", "<![CDATA[x+1]]>");
		const ommlXmlArb = fc.oneof(
			fc.tuple(entAtomArb, atomArb).map(
				([num, den]) =>
					`<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" data-cmp="1 > 0"><m:f><m:fPr><m:type m:val="bar"/></m:fPr><m:num><m:r><m:t>${num}</m:t></m:r></m:num><m:den><m:r><m:t>${den}</m:t></m:r></m:den></m:f></m:oMath>`
			),
			fc.tuple(atomArb, atomArb, atomArb).map(
				([base, sub, sup]) =>
					`<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:sSubSup><m:e><m:r><m:t>${base}</m:t></m:r></m:e><m:sub><m:r><m:t>${sub}</m:t></m:r></m:sub><m:sup><m:r><m:t>${sup}</m:t></m:r></m:sup></m:sSubSup></m:oMath>`
			),
			fc.tuple(atomArb, atomArb).map(
				([deg, rad]) =>
					`<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:rad><m:radPr><m:degHide m:val="0"/></m:radPr><m:deg><m:r><m:t>${deg}</m:t></m:r></m:deg><m:e><m:r><m:t>${rad}</m:t></m:r></m:e></m:rad></m:oMath>`
			),
			fc.tuple(atomArb, atomArb, atomArb, atomArb).map(
				([a, b, c, d]) =>
					`<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:d><m:dPr><m:begChr m:val="["/><m:endChr m:val="]"/></m:dPr><m:e><m:m><m:mr><m:e><m:r><m:t>${a}</m:t></m:r></m:e><m:e><m:r><m:t>${b}</m:t></m:r></m:e></m:mr><m:mr><m:e><m:r><m:t>${c}</m:t></m:r></m:e><m:e><m:r><m:t>${d}</m:t></m:r></m:e></m:mr></m:m></m:e></m:d></m:oMath>`
			)
		);

		await fc.assert(
			fc.property(ommlXmlArb, (xml) => {
				const fastLatex = ommlToLatex(xml);
				expect(fastLatex.length).toBeGreaterThan(0);
				const doc = new DOMParser().parseFromString(xml, "application/xml");
				expect(doc.getElementsByTagName("parsererror")).toHaveLength(0);
				const domLatex = ommlElementToLatex(doc.documentElement).latex;
				expect(fastLatex).toBe(domLatex);
				const extracted = extractAllOmmlFromXml(xml);
				expect(extracted.length).toBe(1);
				expect(ommlToLatex(extracted[0]!.xmlSnippet)).toBe(extracted[0]!.latex);
			}),
			{ numRuns: 200 }
		);
	});

	it("15g. hwpEquationToLatex never throws (including deep brace nesting) and terminates rapidly", async () => {
		const kwArb = fc.constantFrom(
			"OVER", "ATOP", "CHOOSE", "SQRT", "OF", "SUM", "INT", "FROM", "TO",
			"LEFT", "RIGHT", "MATRIX", "PMATRIX", "CASES", "HAT", "VEC", "BAR",
			"RM", "BOLD", "ALPHA", "BETA", "GAMMA", "SIN", "COS", "LIM", "PARTIAL",
			"{", "}", "#", "&", "^", "_", "+", "-", "=", "<=", ">=", "->", '"txt"', "x", "2"
		);

		const hwpInputArb = fc.oneof(
			fc.string({ maxLength: 160 }),
			fc.array(kwArb, { minLength: 1, maxLength: 35 }).map((toks) => toks.join(" ")),
			fc.constant(`${"{".repeat(4000)}x${"}".repeat(4000)}`),
			fc.constant("LEFT ( ".repeat(1500) + "x" + " RIGHT )".repeat(1500))
		);

		await fc.assert(
			fc.property(hwpInputArb, (script) => {
				const t0 = performance.now();
				const latex = hwpEquationToLatex(script);
				const elapsedMs = performance.now() - t0;
				expect(typeof latex).toBe("string");
				expect(elapsedMs).toBeLessThan(200);
			}),
			{ numRuns: 250 }
		);
	});

	it("15h. parseEmbedSubpath, formatEmbedSubpath & findOfficeEmbedSpansInMarkdown satisfy bounds, safety & code-exclusion invariants", async () => {
		const familyArb = fc.constantFrom<OfficeFormatFamily>("word", "ppt", "excel", "hwp", "tiff");
		const subpathArb = fc.oneof(
			fc.string({ maxLength: 100 }),
			fc.integer({ min: 0, max: 500 }).map((n) => `#slide=${n}`),
			fc.tuple(fc.integer({ min: 0, max: 500 }), fc.integer({ min: 0, max: 500 })).map(([a, b]) => `#slide=${a}-${b}`),
			fc.integer({ min: 0, max: 500 }).map((n) => `#page=${n}`),
			fc.constant(`#slide=${"9".repeat(400)}`),
			fc.constant(`#slide=1-${"9".repeat(400)}`),
			fc.constant(`#page=${"9".repeat(400)}`),
			fc.constant("#Sheet1!A1:Z99"),
			fc.constant("#'My Sheet'!$B$2:$D$10")
		);

		await fc.assert(
			fc.property(subpathArb, familyArb, (subpath, family) => {
				const parsed = parseEmbedSubpath(subpath, family);
				if (parsed.kind === "slide") {
					expect(Number.isSafeInteger(parsed.slide)).toBe(true);
					expect(parsed.slide).toBeGreaterThanOrEqual(1);
				} else if (parsed.kind === "slide-range") {
					expect(Number.isSafeInteger(parsed.startSlide)).toBe(true);
					expect(Number.isSafeInteger(parsed.endSlide)).toBe(true);
					expect(parsed.startSlide).toBeGreaterThanOrEqual(1);
					expect(parsed.startSlide).toBeLessThanOrEqual(parsed.endSlide);
				} else if (parsed.kind === "page") {
					expect(Number.isSafeInteger(parsed.page)).toBe(true);
					expect(parsed.page).toBeGreaterThanOrEqual(1);
				}
				const indices = resolvePageSubpathIndices(parsed, 10, true);
				for (const idx of indices) {
					expect(idx).toBeGreaterThanOrEqual(0);
					expect(idx).toBeLessThan(10);
				}
			}),
			{ numRuns: 250 }
		);

		// Canonical round-trip: formatEmbedSubpath -> parseEmbedSubpath
		const canonicalTargetArb: fc.Arbitrary<EmbedSubpathTarget> = fc.oneof(
			fc.integer({ min: 1, max: 500 }).map((slide): EmbedSubpathTarget => ({ kind: "slide", slide })),
			fc.tuple(fc.integer({ min: 1, max: 200 }), fc.integer({ min: 1, max: 200 })).map(
				([a, b]): EmbedSubpathTarget => ({ kind: "slide-range", startSlide: Math.min(a, b), endSlide: Math.max(a, b) })
			),
			fc.integer({ min: 1, max: 500 }).map((page): EmbedSubpathTarget => ({ kind: "page", page })),
			fc.stringMatching(/^[A-Za-z][A-Za-z0-9 ]{0,10}$/).map(
				(s): EmbedSubpathTarget => ({ kind: "sheet-range", sheet: s.trim() || "S1", range: "A1:C5" })
			)
		);
		await fc.assert(
			fc.property(canonicalTargetArb, (target) => {
				const formatted = formatEmbedSubpath(target);
				const reparsed = parseEmbedSubpath(formatted);
				expect(reparsed.kind).toBe(target.kind);
				if (target.kind === "slide" && reparsed.kind === "slide") expect(reparsed.slide).toBe(target.slide);
				if (target.kind === "page" && reparsed.kind === "page") expect(reparsed.page).toBe(target.page);
				if (target.kind === "slide-range" && reparsed.kind === "slide-range") {
					expect(reparsed.startSlide).toBe(target.startSlide);
					expect(reparsed.endSlide).toBe(target.endSlide);
				}
				if (target.kind === "sheet-range" && reparsed.kind === "sheet-range") {
					expect(reparsed.sheet).toBe(target.sheet);
					expect(reparsed.range).toBe(target.range);
				}
			}),
			{ numRuns: 200 }
		);

		// Markdown span scanner invariants
		const mdLineArb = fc.constantFrom(
			"![[deck.pptx#slide=2]]",
			"Before ![[sheet.xlsx#Sheet1!A1:B2|Alias]] after",
			"`![[inline-code.docx]]`",
			"```md",
			"~~~",
			"![[inside.pptx]]",
			"",
			"# Heading ![[doc.docx#page=1]]",
			"plain text"
		);
		await fc.assert(
			fc.property(
				fc.array(mdLineArb, { minLength: 1, maxLength: 14 }),
				fc.constantFrom("\n", "\r\n"),
				(lines, eol) => {
					const docText = lines.join(eol);
					const spans = findOfficeEmbedSpansInMarkdown(docText);
					let prevTo = -1;
					for (const s of spans) {
						expect(s.lineFrom).toBeGreaterThanOrEqual(0);
						expect(s.from).toBeGreaterThanOrEqual(s.lineFrom);
						expect(s.to).toBeGreaterThan(s.from);
						expect(s.to).toBeLessThanOrEqual(s.lineTo);
						expect(s.lineTo).toBeLessThanOrEqual(docText.length);
						expect(s.from).toBeGreaterThanOrEqual(prevTo);
						prevTo = s.to;
						const raw = docText.slice(s.from, s.to);
						expect(raw.startsWith("![[")).toBe(true);
						expect(raw.endsWith("]]")).toBe(true);
						expect(s.parsed.linkpath).not.toBe("inline-code.docx");
					}
					// parseOfficeEmbedLink never throws
					expect(parseOfficeEmbedLink(docText)).toBeDefined();
				}
			),
			{ numRuns: 200 }
		);
	});
	it("15j. sanitizeRelationshipsXml falls back to DOM for arbitrary XML namespace prefixes (hyphens/dots)", async () => {
		const prefixArb = fc.stringMatching(/^[A-Za-z_][A-Za-z0-9_.-]{0,12}$/);
		await fc.assert(
			fc.property(prefixArb, (prefix) => {
				const xml = `<${prefix}:Relationships xmlns:${prefix}="http://schemas.openxmlformats.org/package/2006/relationships"><${prefix}:Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.emf"/><${prefix}:Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="https://example.com/pixel.png" TargetMode="External"/></${prefix}:Relationships>`;
				const res = sanitizeRelationshipsXml(xml, "word/_rels/document.xml.rels", {
					renamedPartsLower: new Map([["word/media/image1.emf", "word/media/image1.svg"]]),
				});
				expect(res.changed).toBe(true);
				expect(res.xml).toContain('Target="media/image1.svg"');
				expect(res.svgRelIds.has("rId1")).toBe(true);
				expect(res.externalTrackingBlocked).toBe(1);
				expect(res.xml).not.toContain('Id="rId2"');
			}),
			{ numRuns: 100 }
		);
	});
	it("15i. sanitizeRelationshipsXml blocks XML-entity-obfuscated VBA, ActiveX, and external tracking relationships", async () => {
		const idArb = fc.stringMatching(/^rId[0-9]{1,3}$/);
		await fc.assert(
			fc.property(
				fc.constantFrom("entity-external-url", "entity-target-mode", "entity-vba-type", "entity-vba-target", "entity-activex"),
				idArb,
				(kind, rId) => {
					let relTag: string;
					if (kind === "entity-external-url") {
						relTag = `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="https&#x3a;//evil.example/tracker.png"/>`;
					} else if (kind === "entity-target-mode") {
						relTag = `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="tracker.png" TargetMode="Ext&#x65;rnal"/>`;
					} else if (kind === "entity-vba-type") {
						relTag = `<Relationship Id="${rId}" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProj&#x65;ct" Target="custom.bin"/>`;
					} else if (kind === "entity-vba-target") {
						relTag = `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="vbaProj&#x65;ct.bin"/>`;
					} else {
						relTag = `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/control" Target="activeX/activeX&#x31;.xml"/>`;
					}
					const xml = `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relTag}</Relationships>`;
					const res = sanitizeRelationshipsXml(xml, "word/_rels/document.xml.rels");
					expect(res.changed).toBe(true);
					expect(res.xml).not.toContain(`Id="${rId}"`);
					if (kind === "entity-vba-type" || kind === "entity-vba-target") expect(res.macrosStripped).toBe(true);
					else if (kind === "entity-activex") expect(res.activeXStripped).toBe(true);
					else expect(res.externalTrackingBlocked).toBeGreaterThanOrEqual(1);
					// Idempotent
					const second = sanitizeRelationshipsXml(res.xml, "word/_rels/document.xml.rels");
					expect(second.changed).toBe(false);
				}
			),
			{ numRuns: 150 }
		);
	});
});

// ============================================================================
// PART 3: IMPLICIT CODEBASE INVARIANTS (EXCEL, THEME COLORS, SLUGS, CACHE, OLE)
// ============================================================================

describe("Implicit Codebase Invariants Audit", () => {
	it("Excel: colIndexToLetter/letterToColIndex bijection, findOffsetIndex bounds with 0-width hidden tracks, parseA1Range safety & stats bounds", async () => {
		await fc.assert(
			fc.property(fc.integer({ min: 0, max: 100_000 }), (idx) => {
				const letters = colIndexToLetter(idx);
				expect(letters).toMatch(/^[A-Z]+$/);
				expect(letterToColIndex(letters)).toBe(idx);
			}),
			{ numRuns: 250 }
		);

		await fc.assert(
			fc.property(
				fc.array(fc.oneof(fc.constant(0), fc.integer({ min: 1, max: 120 })), { minLength: 1, maxLength: 50 }),
				fc.double({ min: -50, max: 4000, noNaN: true, noDefaultInfinity: true }),
				(sizes, target) => {
					const arr = Float64Array.from(sizes);
					const offsets = buildCumulativeOffsets(arr);
					const idx = findOffsetIndex(offsets, target);
					expect(idx).toBeGreaterThanOrEqual(0);
					expect(idx).toBeLessThan(sizes.length);
					const total = offsets[sizes.length]!;
					if (target > 0 && target < total) {
						expect(offsets[idx]!).toBeLessThanOrEqual(target);
						expect(target).toBeLessThan(offsets[idx + 1]!);
					}
				}
			),
			{ numRuns: 250 }
		);

		// parseA1Range round-trip + overflow safety
		await fc.assert(
			fc.property(
				fc.integer({ min: 0, max: 5000 }),
				fc.integer({ min: 0, max: 1000 }),
				fc.integer({ min: 0, max: 5000 }),
				fc.integer({ min: 0, max: 1000 }),
				(r1, c1, r2, c2) => {
					const range = normalizeRange({ s: { r: r1, c: c1 }, e: { r: r2, c: c2 } });
					const formatted = formatRangeAddress(range);
					const reparsed = parseA1Range(formatted);
					expect(reparsed).toEqual(range);
				}
			),
			{ numRuns: 200 }
		);

		await fc.assert(
			fc.property(
				fc.oneof(
					fc.string({ maxLength: 40 }),
					fc.constant(`A${"9".repeat(400)}`),
					fc.constant(`1:${"9".repeat(400)}`)
				),
				(raw) => {
					const res = parseA1Range(raw);
					if (res) {
						expect(Number.isSafeInteger(res.s.r)).toBe(true);
						expect(Number.isSafeInteger(res.s.c)).toBe(true);
						expect(Number.isSafeInteger(res.e.r)).toBe(true);
						expect(Number.isSafeInteger(res.e.c)).toBe(true);
						expect(res.s.r).toBeLessThanOrEqual(res.e.r);
						expect(res.s.c).toBeLessThanOrEqual(res.e.c);
					}
				}
			),
			{ numRuns: 200 }
		);

		// computeSelectionStats invariant: numericCount <= count and min <= avg <= max
		await fc.assert(
			fc.property(
				fc.array(fc.option(fc.double({ min: -1e5, max: 1e5, noNaN: true, noDefaultInfinity: true })), {
					minLength: 1,
					maxLength: 25,
				}),
				(vals) => {
					const cells = new Map<string, SheetCellData>();
					vals.forEach((v, i) => {
						if (v !== null) cells.set(`${i}:0`, { raw: v, text: String(v), type: "n" });
					});
					const sheet = makeSyntheticSheet(vals.length, 1, [], cells);
					const stats = computeSelectionStats(sheet, { s: { r: 0, c: 0 }, e: { r: vals.length - 1, c: 0 } });
					expect(stats.numericCount).toBeLessThanOrEqual(stats.count);
					if (stats.numericCount > 0) {
						expect(stats.min).toBeLessThanOrEqual(stats.avg + 1e-6);
						expect(stats.avg).toBeLessThanOrEqual(stats.max + 1e-6);
					}
				}
			),
			{ numRuns: 150 }
		);
	});

	it("Theme Colors: RGB<->Hex exact bijection, RGB->HSL->RGB round-trip within +-1, and prototype-key safety", async () => {
		await fc.assert(
			fc.property(
				fc.integer({ min: 0, max: 255 }),
				fc.integer({ min: 0, max: 255 }),
				fc.integer({ min: 0, max: 255 }),
				(r, g, b) => {
					const hex = rgbToHex(r, g, b);
					expect(hex).toMatch(/^#[0-9a-f]{6}$/);
					expect(hexToRgb(hex)).toEqual({ r, g, b });

					const hsl = rgbToHsl(r, g, b);
					const back = hslToRgb(hsl.h, hsl.s, hsl.l);
					expect(Math.abs(back.r - r)).toBeLessThanOrEqual(1);
					expect(Math.abs(back.g - g)).toBeLessThanOrEqual(1);
					expect(Math.abs(back.b - b)).toBeLessThanOrEqual(1);
				}
			),
			{ numRuns: 250 }
		);

		// Prototype keys must never throw or leak non-hex values
		await fc.assert(
			fc.property(
				fc.oneof(
					fc.constantFrom("constructor", "toString", "valueOf", "__proto__", "hasOwnProperty"),
					fc.string({ maxLength: 30 })
				),
				(key) => {
					const schemeHex = resolveSchemeColorHex(key, DEFAULT_OFFICE_THEME_COLORS);
					expect(schemeHex === null || /^#[0-9a-f]{6}$/.test(schemeHex)).toBe(true);

					const safeAttr = key.replace(/[<>"'&]/g, "");
					const xml = `<a:solidFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:prstClr val="${safeAttr}"/></a:solidFill>`;
					const doc = new DOMParser().parseFromString(xml, "application/xml");
					if (doc.getElementsByTagName("parsererror").length === 0) {
						const resolved = resolveDrawingColorElement(doc.documentElement, DEFAULT_OFFICE_THEME_COLORS);
						expect(resolved === null || /^#[0-9a-f]{6}$/.test(resolved.hex)).toBe(true);
					}
					const sysXml = `<a:solidFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:sysClr val="${safeAttr}"/></a:solidFill>`;
					const sysDoc = new DOMParser().parseFromString(sysXml, "application/xml");
					if (sysDoc.getElementsByTagName("parsererror").length === 0) {
						const resolvedSys = resolveDrawingColorElement(sysDoc.documentElement, DEFAULT_OFFICE_THEME_COLORS);
						expect(resolvedSys === null || /^#[0-9a-f]{6}$/.test(resolvedSys.hex)).toBe(true);
					}
				}
			),
			{ numRuns: 200 }
		);

		// parseThemeColors never throws on arbitrary XML
		await fc.assert(
			fc.property(fc.string({ maxLength: 100 }), (raw) => {
				const theme = parseThemeColors(raw);
				expect(theme.accent1).toMatch(/^#[0-9a-f]{6}$/);
			}),
			{ numRuns: 150 }
		);
	});

	it("slugifyHeading produces unique, non-empty, whitespace-free lowercase slugs", async () => {
		await fc.assert(
			fc.property(fc.array(fc.string({ maxLength: 40 }), { minLength: 1, maxLength: 20 }), (titles) => {
				const used = new Set<string>();
				const slugs = titles.map((t) => slugifyHeading(t, used));
				expect(new Set(slugs).size).toBe(titles.length);
				for (const s of slugs) {
					expect(s.length).toBeGreaterThan(0);
					expect(s).not.toMatch(/\s/);
					expect(s.startsWith("-")).toBe(false);
					expect(s.endsWith("-")).toBe(false);
				}
			}),
			{ numRuns: 200 }
		);
	});

	it("NeOfficeCacheStore enforces LRU entry/byte caps and sorted search results", async () => {
		await fc.assert(
			fc.property(
				fc.integer({ min: 1, max: 6 }),
				fc.integer({ min: 1024, max: 4096 }),
				fc.array(
					fc.tuple(
						fc.stringMatching(/^[a-z]{1,4}\.docx$/),
						fc.integer({ min: 1, max: 5 }),
						fc.integer({ min: 200, max: 2000 })
					),
					{ minLength: 1, maxLength: 15 }
				),
				async (maxEntries, maxTotalBytes, ops) => {
					const store = new NeOfficeCacheStore({
						forceMemory: true,
						maxEntries,
						maxTotalBytes,
					});
					for (const [path, mtime, bytes] of ops) {
						await store.setParsed(path, mtime, bytes, new Uint8Array(bytes), bytes);
						const stats = await store.getParsedStats();
						expect(stats.count).toBeLessThanOrEqual(maxEntries);
						if (stats.count > 1) {
							expect(stats.totalBytes).toBeLessThanOrEqual(maxTotalBytes);
						}
					}

					// Search result ordering & limit invariant
					await store.putIndexRecord({
						path: "a.docx",
						mtime: 1,
						size: 10,
						family: "word",
						title: "Alpha Report",
						sections: [
							{ locationLabel: "S1", subpath: "#s1", text: "alpha beta alpha" },
							{ locationLabel: "S2", subpath: "#s2", text: "beta gamma" },
						],
					});
					await store.putIndexRecord({
						path: "b.docx",
						mtime: 1,
						size: 10,
						family: "word",
						title: "Beta Notes",
						sections: [{ locationLabel: "S1", subpath: "#s1", text: "alpha" }],
					});
					const hits = await store.querySearchIndex("alpha beta", 2);
					expect(hits.length).toBeLessThanOrEqual(2);
					for (let i = 1; i < hits.length; i += 1) {
						expect(hits[i - 1]!.score).toBeGreaterThanOrEqual(hits[i]!.score);
					}
				}
			),
			{ numRuns: 150 }
		);
	});

	it("isSafePreviewImageUrl strictly rejects external/script/SVG URLs", async () => {
		const unsafeUrlArb = fc.oneof(
			fc.constantFrom(
				"http://evil.com/a.png",
				"https://evil.com/a.png",
				"//evil.com/a.png",
				"javascript:alert(1)",
				"vbscript:msgbox(1)",
				"data:image/svg+xml;base64,PHN2Zy8+",
				"data:text/html;base64,PHNjcmlwdD4="
			),
			fc.stringMatching(/^https?:\/\/[a-z0-9.-]{1,20}\/[a-z0-9._/-]{0,20}$/)
		);
		await fc.assert(
			fc.property(unsafeUrlArb, (url) => {
				expect(isSafePreviewImageUrl(url)).toBe(false);
			}),
			{ numRuns: 200 }
		);
	});
});
