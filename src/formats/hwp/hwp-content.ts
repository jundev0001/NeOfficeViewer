import type { HwpDocument } from "@rhwp/core";
import DOMPurify from "dompurify";
import type { DocumentOutlineItem, IndexedDocumentSection } from "../../contracts/types";
import { createMathWidget, formatLatexForClipboard, hwpEquationToLatex } from "../../core/math";
import { isExternalNetworkUrl, sanitizeSvgWithReport } from "../../core/media";
import {
	parsePageControlLayout,
	type HwpExtractedEquation,
	type HwpPageControlItem,
} from "./equation-extractor";

const SAFE_IMAGE_URL_PATTERN = /^(?:data:image\/(?:png|jpeg|jpg|gif|webp|bmp|svg\+xml);base64,|blob:)/i;

export interface HwpPageDimensions {
	width: number;
	height: number;
	pageNumber: number;
	sectionIndex: number;
}

export interface MountedSvgResult {
	svgEl: SVGSVGElement | null;
	externalRefsBlocked: number;
	svgsSanitized: number;
}

export interface ReflowedPageHtmlResult {
	element: HTMLElement;
	externalRefsBlocked: number;
}

interface RawOutlineEntry {
	level?: number;
	number?: string;
	title?: string;
	page?: number;
	section?: number;
	paragraph?: number;
}

interface RawOutlinePayload {
	outline?: RawOutlineEntry[];
}

interface RawPageInfoPayload {
	width?: number;
	height?: number;
	pageNumber?: number;
	sectionIndex?: number;
}

interface RawPageOfPositionPayload {
	ok?: boolean;
	page?: number;
}

interface RawPositionOfPagePayload {
	ok?: boolean;
	sec?: number;
	para?: number;
}

interface PositionedFlowBlock {
	top: number;
	left: number;
	order: number;
	kind: "paragraph" | "table" | "image" | "equation";
	node: HTMLElement;
}

interface ExtractedTableRows {
	rows: string[][];
}

function parsePixelStyle(styleText: string, propName: string): number | null {
	const pattern = new RegExp(`(?:^|;)\\s*${propName}\\s*:\\s*(-?\\d+(?:\\.\\d+)?)px`, "i");
	const match = pattern.exec(styleText);
	if (!match) {
		return null;
	}
	const parsed = Number.parseFloat(match[1] ?? "");
	return Number.isFinite(parsed) ? parsed : null;
}

function parseStyleValue(styleText: string, propName: string): string | null {
	const pattern = new RegExp(`(?:^|;)\\s*${propName}\\s*:\\s*([^;]+)`, "i");
	const match = pattern.exec(styleText);
	return match?.[1]?.trim() ?? null;
}

function normalizeWhitespace(text: string): string {
	return text.replace(/\u00a0/g, " ").replace(/[ \t]+/g, " ").trim();
}

export function decodeRhwpJsonText(raw: string): string {
	if (!raw) {
		return "";
	}
	const trimmed = raw.trim();
	if (trimmed.startsWith('"') && trimmed.endsWith('"')) {
		try {
			const parsed: unknown = JSON.parse(trimmed);
			if (typeof parsed === "string") {
				return parsed;
			}
		} catch {
			// Fall back to raw string when payload is plain text.
		}
	}
	return raw;
}

export function getHwpPageDimensions(doc: HwpDocument, pageIndex: number): HwpPageDimensions {
	try {
		const raw = doc.getPageInfo(pageIndex);
		const info = JSON.parse(raw) as RawPageInfoPayload;
		const width =
			typeof info.width === "number" && Number.isFinite(info.width) && info.width > 0
				? info.width
				: 793.7;
		const height =
			typeof info.height === "number" && Number.isFinite(info.height) && info.height > 0
				? info.height
				: 1122.5;
		const pageNumber =
			typeof info.pageNumber === "number" && Number.isInteger(info.pageNumber) && info.pageNumber > 0
				? info.pageNumber
				: pageIndex + 1;
		const sectionIndex =
			typeof info.sectionIndex === "number" && Number.isInteger(info.sectionIndex)
				? info.sectionIndex
				: 0;
		return { width, height, pageNumber, sectionIndex };
	} catch {
		return {
			width: 793.7,
			height: 1122.5,
			pageNumber: pageIndex + 1,
			sectionIndex: 0,
		};
	}
}

function resolveSectionStartPages(
	doc: HwpDocument,
	sectionCount: number,
	pageCount: number
): Map<number, number> {
	const startPages = new Map<number, number>();
	const docLike = doc as unknown as {
		getPageOfPosition?: (sec: number, para: number) => string;
		getPageInfo?: (page: number) => string;
		getPositionOfPage?: (page: number) => string;
	};

	if (typeof docLike.getPageOfPosition === "function") {
		for (let sec = 0; sec < sectionCount; sec += 1) {
			try {
				const parsed = JSON.parse(
					docLike.getPageOfPosition(sec, 0)
				) as RawPageOfPositionPayload;
				if (
					parsed.ok !== false &&
					typeof parsed.page === "number" &&
					Number.isInteger(parsed.page) &&
					parsed.page >= 0 &&
					parsed.page < pageCount
				) {
					startPages.set(sec, parsed.page + 1);
				}
			} catch {
				// Fall back to page-info / page-position scans below.
			}
		}
	}

	if (startPages.size < sectionCount && typeof docLike.getPageInfo === "function") {
		for (let p = 0; p < pageCount; p += 1) {
			try {
				const info = JSON.parse(docLike.getPageInfo(p)) as RawPageInfoPayload;
				if (
					typeof info.sectionIndex === "number" &&
					Number.isInteger(info.sectionIndex) &&
					info.sectionIndex >= 0 &&
					info.sectionIndex < sectionCount &&
					!startPages.has(info.sectionIndex)
				) {
					startPages.set(info.sectionIndex, p + 1);
				}
			} catch {
				// Ignore malformed page info entries.
			}
		}
	}

	if (startPages.size < sectionCount && typeof docLike.getPositionOfPage === "function") {
		for (let p = 0; p < pageCount; p += 1) {
			try {
				const pos = JSON.parse(docLike.getPositionOfPage(p)) as RawPositionOfPagePayload;
				if (
					pos.ok !== false &&
					typeof pos.sec === "number" &&
					Number.isInteger(pos.sec) &&
					pos.sec >= 0 &&
					pos.sec < sectionCount &&
					!startPages.has(pos.sec)
				) {
					startPages.set(pos.sec, p + 1);
				}
			} catch {
				// Ignore malformed page position entries.
			}
		}
	}

	return startPages;
}

export function buildHwpOutline(doc: HwpDocument): DocumentOutlineItem[] {
	const pageCount = Math.max(0, doc.pageCount());
	const items: DocumentOutlineItem[] = [];

	try {
		const raw = doc.getOutlineNavigation();
		const parsed = JSON.parse(raw) as RawOutlinePayload;
		if (Array.isArray(parsed.outline)) {
			for (let idx = 0; idx < parsed.outline.length; idx += 1) {
				const entry = parsed.outline[idx];
				if (!entry) {
					continue;
				}
				const titleCore = normalizeWhitespace(entry.title ?? "");
				const prefix = normalizeWhitespace(entry.number ?? "");
				const title = titleCore
					? prefix
						? `${prefix} ${titleCore}`
						: titleCore
					: "";
				if (!title) {
					continue;
				}
				const page = Math.min(
					Math.max(1, entry.page ?? 1),
					Math.max(1, pageCount)
				);
				const level = Math.min(6, Math.max(1, entry.level ?? 1));
				items.push({
					id: `hwp-outline-${idx + 1}`,
					title,
					level,
					subpath: `#page=${page}`,
					target: { kind: "page", page },
				});
			}
		}
	} catch {
		// Fall back to section / page outline below.
	}

	if (items.length > 0) {
		return items;
	}

	// Provide clean section/page outline items when the document has no explicit outline styles.
	const sectionCount = (() => {
		try {
			return Math.max(1, doc.getSectionCount());
		} catch {
			return 1;
		}
	})();

	if (sectionCount > 1 && pageCount > 0) {
		const sectionStartPages = resolveSectionStartPages(doc, sectionCount, pageCount);
		if (sectionStartPages.size > 0) {
			let lastResolvedPage = 1;
			for (let sec = 0; sec < sectionCount; sec += 1) {
				const resolvedPage = sectionStartPages.get(sec);
				const page = Math.min(
					pageCount,
					Math.max(1, resolvedPage ?? lastResolvedPage)
				);
				lastResolvedPage = page;
				items.push({
					id: `hwp-section-${sec + 1}`,
					title: `Section ${sec + 1}`,
					level: 1,
					subpath: `#page=${page}`,
					target: { kind: "page", page },
				});
			}
		}
	}

	if (items.length === 0 && pageCount > 0) {
		for (let p = 1; p <= pageCount; p += 1) {
			items.push({
				id: `hwp-page-${p}`,
				title: `Page ${p}`,
				level: 1,
				subpath: `#page=${p}`,
				target: { kind: "page", page: p },
			});
		}
	}

	return items;
}

/**
 * Sanitizes an `@rhwp/core` SVG string via DOMPurify + external-URL stripping and
 * safely imports it into `targetDoc` via `DOMParser` + `importNode` (zero `innerHTML`).
 */
export function mountSanitizedHwpSvg(
	rawSvg: string,
	targetDoc: Document
): MountedSvgResult {
	const sanitized = sanitizeSvgWithReport(rawSvg);
	const parser = new DOMParser();
	const parsedDoc = parser.parseFromString(sanitized.svg, "image/svg+xml");

	if (parsedDoc.getElementsByTagName("parsererror").length > 0) {
		return {
			svgEl: null,
			externalRefsBlocked: sanitized.externalRefsBlocked,
			svgsSanitized: 1,
		};
	}

	const rootEl = parsedDoc.documentElement;
	if (!rootEl || rootEl.localName.toLowerCase() !== "svg") {
		return {
			svgEl: null,
			externalRefsBlocked: sanitized.externalRefsBlocked,
			svgsSanitized: 1,
		};
	}

	if (!rootEl.getAttribute("viewBox")) {
		const w = Number.parseFloat(rootEl.getAttribute("width") ?? "");
		const h = Number.parseFloat(rootEl.getAttribute("height") ?? "");
		if (Number.isFinite(w) && Number.isFinite(h) && w > 0 && h > 0) {
			rootEl.setAttribute("viewBox", `0 0 ${w} ${h}`);
		}
	}

	const imported = targetDoc.importNode(rootEl, true) as unknown as SVGSVGElement;
	imported.classList.add("ne-hwp-page-svg");
	imported.setAttribute("preserveAspectRatio", "xMidYMin meet");
	imported.removeAttribute("width");
	imported.removeAttribute("height");

	return {
		svgEl: imported,
		externalRefsBlocked: sanitized.externalRefsBlocked,
		svgsSanitized: 1,
	};
}

function sanitizeHtmlPage(rawHtml: string): Document {
	const cleanHtml = DOMPurify.sanitize(rawHtml, {
		USE_PROFILES: { html: true },
		FORBID_TAGS: ["script", "iframe", "object", "embed", "form", "style", "link", "meta"],
		FORBID_ATTR: ["onerror", "onload", "onclick", "onmouseover", "onfocus", "onblur"],
	});
	return new DOMParser().parseFromString(cleanHtml, "text/html");
}

function applySafeInlineTextFormatting(sourceEl: Element, targetEl: HTMLElement): void {
	const style = sourceEl.getAttribute("style") ?? "";
	if (!style) {
		return;
	}
	const weight = parseStyleValue(style, "font-weight");
	if (weight === "bold" || weight === "700" || weight === "600" || weight === "800") {
		targetEl.classList.add("ne-hwp-run-bold");
	}
	const fontStyle = parseStyleValue(style, "font-style");
	if (fontStyle === "italic" || fontStyle === "oblique") {
		targetEl.classList.add("ne-hwp-run-italic");
	}
	const decoration = parseStyleValue(style, "text-decoration");
	if (decoration?.includes("underline")) {
		targetEl.classList.add("ne-hwp-run-underline");
	}
	if (decoration?.includes("line-through")) {
		targetEl.classList.add("ne-hwp-run-strike");
	}
	const fontSize = parsePixelStyle(style, "font-size");
	if (fontSize !== null && fontSize >= 18) {
		targetEl.classList.add("ne-hwp-run-large");
	}
}

function extractLineText(lineEl: Element): string {
	const runs = Array.from(lineEl.querySelectorAll(".text-run"));
	if (runs.length > 0) {
		return normalizeWhitespace(runs.map((run) => run.textContent ?? "").join(""));
	}
	return normalizeWhitespace((lineEl.textContent ?? "").replace(/\r?\n/g, " "));
}

function extractCellText(cellEl: Element): string {
	const lines = Array.from(cellEl.querySelectorAll(".text-line"));
	if (lines.length > 0) {
		return normalizeWhitespace(
			lines
				.map((line) => extractLineText(line))
				.filter((part) => part.length > 0)
				.join(" ")
		);
	}
	return normalizeWhitespace((cellEl.textContent ?? "").replace(/\r?\n/g, " "));
}

function buildFlowTable(
	tableEl: Element,
	tableControl: HwpPageControlItem | undefined,
	targetDoc: Document
): { element: HTMLTableElement; rows: string[][] } {
	const outTable = targetDoc.createElement("table");
	outTable.className = "ne-hwp-flow-table";
	const tbody = targetDoc.createElement("tbody");
	outTable.appendChild(tbody);

	const rawCells = Array.from(tableEl.querySelectorAll("td, th"));
	const rowGroups = new Map<number, Array<{ col: number; text: string; colSpan: number; rowSpan: number }>>();

	if (tableControl?.cells && tableControl.cells.length === rawCells.length && rawCells.length > 0) {
		for (let i = 0; i < rawCells.length; i += 1) {
			const cellEl = rawCells[i];
			const layoutCell = tableControl.cells[i];
			if (!cellEl || !layoutCell) {
				continue;
			}
			const text = extractCellText(cellEl);
			const rowList = rowGroups.get(layoutCell.row) ?? [];
			rowList.push({
				col: layoutCell.col,
				text,
				colSpan: Math.max(1, layoutCell.colSpan || 1),
				rowSpan: Math.max(1, layoutCell.rowSpan || 1),
			});
			rowGroups.set(layoutCell.row, rowList);
		}
	} else {
		// Group raw <td> cells emitted directly under <table> by vertical position of their inner lines.
		const nativeRows = Array.from(tableEl.querySelectorAll("tr"));
		if (nativeRows.length > 0 && nativeRows.some((tr) => tr.querySelectorAll("td, th").length > 0)) {
			// Check whether `@rhwp/core` dumped all <td> inside a single auto-wrapped <tr> by the HTML parser.
			if (nativeRows.length === 1 && rawCells.length > 1) {
				const keyed = rawCells.map((cellEl, idx) => {
					const innerLine = cellEl.querySelector(".text-line");
					const style = innerLine?.getAttribute("style") ?? cellEl.getAttribute("style") ?? "";
					const top = parsePixelStyle(style, "top") ?? idx;
					const left = parsePixelStyle(style, "left") ?? idx;
					return { cellEl, top, left };
				});

				const rowBuckets: Array<{ top: number; cells: typeof keyed }> = [];
				for (const item of keyed) {
					const existing = rowBuckets.find((bucket) => Math.abs(bucket.top - item.top) <= 4);
					if (existing) {
						existing.cells.push(item);
					} else {
						rowBuckets.push({ top: item.top, cells: [item] });
					}
				}
				rowBuckets.sort((a, b) => a.top - b.top);
				for (let r = 0; r < rowBuckets.length; r += 1) {
					const bucket = rowBuckets[r];
					if (!bucket) {
						continue;
					}
					bucket.cells.sort((a, b) => a.left - b.left);
					rowGroups.set(
						r,
						bucket.cells.map((item, c) => ({
							col: c,
							text: extractCellText(item.cellEl),
							colSpan: Math.max(1, Number.parseInt(item.cellEl.getAttribute("colspan") ?? "1", 10) || 1),
							rowSpan: Math.max(1, Number.parseInt(item.cellEl.getAttribute("rowspan") ?? "1", 10) || 1),
						}))
					);
				}
			} else {
				for (let r = 0; r < nativeRows.length; r += 1) {
					const tr = nativeRows[r];
					if (!tr) {
						continue;
					}
					const cells = Array.from(tr.querySelectorAll("td, th"));
					rowGroups.set(
						r,
						cells.map((cellEl, c) => ({
							col: c,
							text: extractCellText(cellEl),
							colSpan: Math.max(1, Number.parseInt(cellEl.getAttribute("colspan") ?? "1", 10) || 1),
							rowSpan: Math.max(1, Number.parseInt(cellEl.getAttribute("rowspan") ?? "1", 10) || 1),
						}))
					);
				}
			}
		}
	}

	const sortedRowNums = Array.from(rowGroups.keys()).sort((a, b) => a - b);
	const textRows: string[][] = [];

	for (const rowNum of sortedRowNums) {
		const cells = rowGroups.get(rowNum) ?? [];
		cells.sort((a, b) => a.col - b.col);
		const tr = targetDoc.createElement("tr");
		const textRow: string[] = [];

		for (const cell of cells) {
			const td = targetDoc.createElement("td");
			if (cell.colSpan > 1) {
				td.colSpan = cell.colSpan;
			}
			if (cell.rowSpan > 1) {
				td.rowSpan = cell.rowSpan;
			}
			td.textContent = cell.text;
			tr.appendChild(td);
			textRow.push(cell.text);
		}
		tbody.appendChild(tr);
		textRows.push(textRow);
	}

	return { element: outTable, rows: textRows };
}

/**
 * Renders an HWP page into clean, reflowable semantic HTML for Continuous Reading View,
 * replacing equation placeholders/slots with interactive `createMathWidget` elements.
 */
export function renderReflowedHwpPageHtml(
	doc: HwpDocument,
	pageIndex: number,
	pageEquations: readonly HwpExtractedEquation[],
	targetDoc: Document,
	enableMathClickCopy: boolean
): ReflowedPageHtmlResult {
	const rawHtml = doc.renderPageHtml(pageIndex);
	const parsedDoc = sanitizeHtmlPage(rawHtml);
	const controls = parsePageControlLayout(doc, pageIndex);
	const tableControls = controls.filter((c) => c.type === "table");
	let tableCursor = 0;
	let externalRefsBlocked = 0;

	const sectionEl = targetDoc.createElement("section");
	sectionEl.className = "ne-hwp-continuous-page";
	sectionEl.setAttribute("data-page-index", String(pageIndex));
	sectionEl.setAttribute("data-page-number", String(pageIndex + 1));

	// Optional header
	const rawHeader = parsedDoc.querySelector(".page-header");
	const headerText = rawHeader ? normalizeWhitespace(rawHeader.textContent ?? "") : "";
	if (headerText) {
		const headerEl = targetDoc.createElement("header");
		headerEl.className = "ne-hwp-flow-header";
		headerEl.textContent = headerText;
		sectionEl.appendChild(headerEl);
	}

	const bodyRoot = parsedDoc.querySelector(".page-body") ?? parsedDoc.body;
	const blocks: PositionedFlowBlock[] = [];
	let orderCounter = 0;
	const placedEquationIds = new Set<string>();

	// Handle explicit equation placeholder elements if present in rendered HTML.
	const rawEquationEls = Array.from(
		bodyRoot.querySelectorAll(".hwp-equation, [data-equation], [data-script]")
	);
	for (const eqEl of rawEquationEls) {
		const rawScript = (
			eqEl.getAttribute("data-script") ??
			eqEl.getAttribute("data-equation") ??
			eqEl.textContent ??
			""
		).trim();
		if (!rawScript) {
			continue;
		}
		const matchingEq = pageEquations.find(
			(eq) => !placedEquationIds.has(eq.id) && eq.script === rawScript
		);
		const latex = matchingEq?.latex ?? hwpEquationToLatex(rawScript);
		if (!latex) {
			continue;
		}
		if (matchingEq) {
			placedEquationIds.add(matchingEq.id);
		}
		const style = eqEl.getAttribute("style") ?? "";
		const top = parsePixelStyle(style, "top") ?? matchingEq?.bounds?.y ?? orderCounter * 20;
		const left = parsePixelStyle(style, "left") ?? matchingEq?.bounds?.x ?? 0;
		const widget = createMathWidget({
			latex,
			display: matchingEq?.display ?? false,
			enableClickCopy: enableMathClickCopy,
		});
		widget.setAttribute("data-hwp-script", rawScript);
		blocks.push({
			top,
			left,
			order: orderCounter++,
			kind: "equation",
			node: widget,
		});
		eqEl.remove();
	}

	// Collect tables inside page-body.
	const rawTables = Array.from(bodyRoot.querySelectorAll("table"));
	for (const tableEl of rawTables) {
		const style = tableEl.getAttribute("style") ?? "";
		const ctrl = tableControls[tableCursor];
		tableCursor += 1;
		const top = parsePixelStyle(style, "top") ?? ctrl?.y ?? orderCounter * 20;
		const left = parsePixelStyle(style, "left") ?? ctrl?.x ?? 0;
		const { element } = buildFlowTable(tableEl, ctrl, targetDoc);
		blocks.push({
			top,
			left,
			order: orderCounter++,
			kind: "table",
			node: element,
		});
	}

	// Collect images outside tables (blocking external network URLs).
	const rawImages = Array.from(bodyRoot.querySelectorAll("img"));
	for (const imgEl of rawImages) {
		if (imgEl.closest("table")) {
			continue;
		}
		const src = (imgEl.getAttribute("src") ?? "").trim();
		if (!src) {
			continue;
		}
		if (isExternalNetworkUrl(src) || !SAFE_IMAGE_URL_PATTERN.test(src)) {
			externalRefsBlocked += 1;
			continue;
		}
		const style = imgEl.getAttribute("style") ?? "";
		const top = parsePixelStyle(style, "top") ?? orderCounter * 20;
		const left = parsePixelStyle(style, "left") ?? 0;
		const figureEl = targetDoc.createElement("figure");
		figureEl.className = "ne-hwp-flow-figure";
		const cleanImg = targetDoc.createElement("img");
		cleanImg.className = "ne-hwp-flow-image";
		cleanImg.src = src;
		cleanImg.alt = imgEl.getAttribute("alt") ?? "";
		figureEl.appendChild(cleanImg);
		blocks.push({
			top,
			left,
			order: orderCounter++,
			kind: "image",
			node: figureEl,
		});
	}

	// Collect text lines outside tables and interleave inline equations at matching Y bands.
	const rawLines = Array.from(bodyRoot.querySelectorAll(".text-line")).filter(
		(line) => !line.closest("table")
	);

	for (const lineEl of rawLines) {
		const lineStyle = lineEl.getAttribute("style") ?? "";
		const lineTop = parsePixelStyle(lineStyle, "top") ?? orderCounter * 20;
		const lineHeight = parsePixelStyle(lineStyle, "height") ?? 18;
		const lineLeft = parsePixelStyle(lineStyle, "left") ?? 0;

		const lineEquations = pageEquations.filter((eq) => {
			if (placedEquationIds.has(eq.id) || !eq.bounds) {
				return false;
			}
			return Math.abs(eq.bounds.y - lineTop) <= Math.max(14, lineHeight * 0.75);
		});

		const runs = Array.from(lineEl.querySelectorAll(".text-run"));
		const linePlainText = extractLineText(lineEl);

		if (!linePlainText && lineEquations.length === 0) {
			continue;
		}

		const pEl = targetDoc.createElement("p");
		pEl.className = "ne-hwp-flow-para";

		// Interleave text runs and inline equations left-to-right by X position.
		const inlinePieces: Array<{ x: number; node: Node; isMath: boolean }> = [];

		if (runs.length > 0) {
			for (const run of runs) {
				const text = run.textContent ?? "";
				if (!text) {
					continue;
				}
				const runStyle = run.getAttribute("style") ?? "";
				const runX = parsePixelStyle(runStyle, "left") ?? lineLeft;
				const span = targetDoc.createElement("span");
				span.className = "ne-hwp-flow-run";
				applySafeInlineTextFormatting(run, span);
				span.textContent = text;
				inlinePieces.push({ x: runX, node: span, isMath: false });
			}
		} else if (linePlainText) {
			inlinePieces.push({
				x: lineLeft,
				node: targetDoc.createTextNode(linePlainText),
				isMath: false,
			});
		}

		for (const eq of lineEquations) {
			placedEquationIds.add(eq.id);
			const widget = createMathWidget({
				latex: eq.latex,
				display: false,
				enableClickCopy: enableMathClickCopy,
			});
			widget.setAttribute("data-hwp-script", eq.script);
			inlinePieces.push({
				x: eq.bounds?.x ?? lineLeft,
				node: widget,
				isMath: true,
			});
		}

		inlinePieces.sort((a, b) => a.x - b.x);
		for (let i = 0; i < inlinePieces.length; i += 1) {
			const piece = inlinePieces[i];
			if (!piece) {
				continue;
			}
			const prev = i > 0 ? inlinePieces[i - 1] : undefined;
			if (prev && (prev.isMath || piece.isMath)) {
				pEl.appendChild(targetDoc.createTextNode(" "));
			}
			pEl.appendChild(piece.node);
		}

		blocks.push({
			top: lineTop,
			left: lineLeft,
			order: orderCounter++,
			kind: "paragraph",
			node: pEl,
		});
	}

	// Place any remaining page equations (standalone block equations or fallback raw-extracted ones).
	for (const eq of pageEquations) {
		if (placedEquationIds.has(eq.id)) {
			continue;
		}
		placedEquationIds.add(eq.id);
		const widget = createMathWidget({
			latex: eq.latex,
			display: eq.display || !eq.bounds,
			enableClickCopy: enableMathClickCopy,
		});
		widget.setAttribute("data-hwp-script", eq.script);
		blocks.push({
			top: eq.bounds?.y ?? 10_000 + orderCounter,
			left: eq.bounds?.x ?? 0,
			order: orderCounter++,
			kind: "equation",
			node: widget,
		});
	}

	blocks.sort((a, b) => {
		if (Math.abs(a.top - b.top) > 3) {
			return a.top - b.top;
		}
		if (Math.abs(a.left - b.left) > 3) {
			return a.left - b.left;
		}
		return a.order - b.order;
	});

	const bodyEl = targetDoc.createElement("div");
	bodyEl.className = "ne-hwp-flow-body";
	for (const block of blocks) {
		bodyEl.appendChild(block.node);
	}

	// If HTML body had no structured nodes at all, fall back to plain page text so content is never blank.
	if (blocks.length === 0) {
		const fallbackText = decodeRhwpJsonText(doc.getPageText(pageIndex)).trim();
		if (fallbackText) {
			for (const line of fallbackText.split(/\r?\n/)) {
				const trimmed = line.trim();
				if (!trimmed) {
					continue;
				}
				const pEl = targetDoc.createElement("p");
				pEl.className = "ne-hwp-flow-para";
				pEl.textContent = trimmed;
				bodyEl.appendChild(pEl);
			}
		}
	}

	sectionEl.appendChild(bodyEl);

	const rawFooter = parsedDoc.querySelector(".page-footer");
	const footerText = rawFooter ? normalizeWhitespace(rawFooter.textContent ?? "") : "";
	if (footerText) {
		const footerEl = targetDoc.createElement("footer");
		footerEl.className = "ne-hwp-flow-footer";
		footerEl.textContent = footerText;
		sectionEl.appendChild(footerEl);
	}

	return { element: sectionEl, externalRefsBlocked };
}

function escapeMarkdownTableCell(text: string): string {
	return text.replace(/\|/g, "\\|").replace(/\r?\n/g, " ").trim();
}

function formatMarkdownTable(table: ExtractedTableRows): string {
	const nonEmptyRows = table.rows.filter((row) => row.length > 0);
	if (nonEmptyRows.length === 0) {
		return "";
	}
	const colCount = Math.max(...nonEmptyRows.map((row) => row.length));
	if (colCount <= 0) {
		return "";
	}

	const formatRow = (row: readonly string[]): string => {
		const padded: string[] = [];
		for (let c = 0; c < colCount; c += 1) {
			padded.push(escapeMarkdownTableCell(row[c] ?? ""));
		}
		return `| ${padded.join(" | ")} |`;
	};

	const lines: string[] = [];
	const headerRow = nonEmptyRows[0] ?? [];
	lines.push(formatRow(headerRow));
	lines.push(`| ${Array.from({ length: colCount }, () => "---").join(" | ")} |`);
	for (let r = 1; r < nonEmptyRows.length; r += 1) {
		lines.push(formatRow(nonEmptyRows[r] ?? []));
	}
	return lines.join("\n");
}

function extractPageMarkdownAndText(
	doc: HwpDocument,
	pageIndex: number,
	pageEquations: readonly HwpExtractedEquation[],
	headingLevelsByText: ReadonlyMap<string, number>
): { markdown: string; searchText: string } {
	const rawHtml = doc.renderPageHtml(pageIndex);
	const parsedDoc = sanitizeHtmlPage(rawHtml);
	const controls = parsePageControlLayout(doc, pageIndex);
	const tableControls = controls.filter((c) => c.type === "table");
	const bodyRoot = parsedDoc.querySelector(".page-body") ?? parsedDoc.body;

	interface MdBlock {
		top: number;
		order: number;
		md: string;
		plain: string;
	}

	const blocks: MdBlock[] = [];
	let order = 0;
	let tableIdx = 0;
	const placedEquationIds = new Set<string>();

	// Tables
	const dummyDoc = parsedDoc;
	for (const tableEl of Array.from(bodyRoot.querySelectorAll("table"))) {
		const style = tableEl.getAttribute("style") ?? "";
		const ctrl = tableControls[tableIdx];
		tableIdx += 1;
		const top = parsePixelStyle(style, "top") ?? ctrl?.y ?? order * 20;
		const { rows } = buildFlowTable(tableEl, ctrl, dummyDoc);
		const mdTable = formatMarkdownTable({ rows });
		const plainTable = rows.map((row) => row.join(" ")).join("\n").trim();
		if (mdTable) {
			blocks.push({ top, order: order++, md: mdTable, plain: plainTable });
		}
	}

	// Text lines outside tables
	const lines = Array.from(bodyRoot.querySelectorAll(".text-line")).filter(
		(line) => !line.closest("table")
	);

	for (const lineEl of lines) {
		const lineStyle = lineEl.getAttribute("style") ?? "";
		const lineTop = parsePixelStyle(lineStyle, "top") ?? order * 20;
		const lineHeight = parsePixelStyle(lineStyle, "height") ?? 18;
		const text = extractLineText(lineEl);

		const inlineEqs = pageEquations.filter((eq) => {
			if (placedEquationIds.has(eq.id) || !eq.bounds) {
				return false;
			}
			return Math.abs(eq.bounds.y - lineTop) <= Math.max(14, lineHeight * 0.75);
		});

		if (!text && inlineEqs.length === 0) {
			continue;
		}

		const mdParts: string[] = [];
		const plainParts: string[] = [];

		if (text) {
			const headingLevel = headingLevelsByText.get(text);
			if (headingLevel !== undefined) {
				mdParts.push(`${"#".repeat(Math.min(6, Math.max(1, headingLevel)))} ${text}`);
			} else {
				mdParts.push(text);
			}
			plainParts.push(text);
		}

		for (const eq of inlineEqs) {
			placedEquationIds.add(eq.id);
			mdParts.push(formatLatexForClipboard(eq.latex, false));
			plainParts.push(eq.latex);
		}

		blocks.push({
			top: lineTop,
			order: order++,
			md: mdParts.join(" "),
			plain: plainParts.join(" "),
		});
	}

	// Remaining equations on this page
	for (const eq of pageEquations) {
		if (placedEquationIds.has(eq.id)) {
			continue;
		}
		placedEquationIds.add(eq.id);
		blocks.push({
			top: eq.bounds?.y ?? 10_000 + order,
			order: order++,
			md: formatLatexForClipboard(eq.latex, eq.display),
			plain: `${eq.latex} ${eq.script}`,
		});
	}

	blocks.sort((a, b) => (Math.abs(a.top - b.top) > 3 ? a.top - b.top : a.order - b.order));

	if (blocks.length === 0) {
		const fallback = decodeRhwpJsonText(doc.getPageText(pageIndex)).trim();
		return { markdown: fallback, searchText: fallback };
	}

	return {
		markdown: blocks.map((b) => b.md).join("\n\n").trim(),
		searchText: blocks.map((b) => b.plain).join("\n").trim(),
	};
}

/**
 * Extracts Obsidian-compatible Markdown from an open `HwpDocument`, preserving
 * headings, paragraphs, Markdown tables, and converted `$...$` / `$$...$$` Hancom equations.
 */
export function extractHwpMarkdownFromDocument(
	doc: HwpDocument,
	equationsByPage: ReadonlyMap<number, readonly HwpExtractedEquation[]>,
	pageIndices?: readonly number[]
): string {
	const pageCount = Math.max(0, doc.pageCount());
	const targets =
		pageIndices && pageIndices.length > 0
			? pageIndices.filter((p) => p >= 0 && p < pageCount)
			: Array.from({ length: pageCount }, (_unused, idx) => idx);

	const headingLevels = new Map<string, number>();
	try {
		const rawOutline = doc.getOutlineNavigation();
		const parsed = JSON.parse(rawOutline) as RawOutlinePayload;
		if (Array.isArray(parsed.outline)) {
			for (const entry of parsed.outline) {
				const cleanTitle = normalizeWhitespace(entry?.title ?? "");
				if (cleanTitle) {
					headingLevels.set(cleanTitle, Math.min(6, Math.max(1, entry?.level ?? 1)));
				}
			}
		}
	} catch {
		// Outline metadata is optional.
	}

	const pageChunks: string[] = [];
	for (const pageIndex of targets) {
		const eqs = equationsByPage.get(pageIndex) ?? [];
		const { markdown } = extractPageMarkdownAndText(doc, pageIndex, eqs, headingLevels);
		if (markdown.length > 0) {
			pageChunks.push(markdown);
		}
	}

	return pageChunks.join("\n\n").trim();
}

/**
 * Extracts per-page plain text sections for vault-wide full-text search indexing
 * and in-document search.
 */
export function extractHwpSearchSectionsFromDocument(
	doc: HwpDocument,
	equationsByPage: ReadonlyMap<number, readonly HwpExtractedEquation[]>
): IndexedDocumentSection[] {
	const pageCount = Math.max(0, doc.pageCount());
	const sections: IndexedDocumentSection[] = [];
	const emptyHeadingMap = new Map<string, number>();

	for (let pageIndex = 0; pageIndex < pageCount; pageIndex += 1) {
		const eqs = equationsByPage.get(pageIndex) ?? [];
		const { searchText } = extractPageMarkdownAndText(doc, pageIndex, eqs, emptyHeadingMap);
		const pageNum = pageIndex + 1;
		sections.push({
			locationLabel: `Page ${pageNum}`,
			subpath: `#page=${pageNum}`,
			text: searchText,
		});
	}

	return sections;
}
