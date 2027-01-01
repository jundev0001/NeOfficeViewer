import type { HwpDocument } from "@rhwp/core";
import DOMPurify from "dompurify";
import type { DocumentOutlineItem, IndexedDocumentSection } from "../../contracts/types";
import { createMathWidget, formatLatexForClipboard, hwpEquationToLatex } from "../../core/math";
import { isExternalNetworkUrl, sanitizeSvgWithReport } from "../../core/media";
import { t } from "../../i18n";
import { clamp, copyTextToClipboard, escapeMarkdownTableCell, makeBtn, makeEl, showNotice, tryParseJson } from "../../utils/dom";
import { getDomParser } from "../../utils/ooxml-helpers";
import { parsePageControlLayout, type HwpExtractedEquation, type HwpPageControlItem } from "./equation-extractor";

const SAFE_IMAGE_URL_RE = /^(?:data:image\/(?:png|jpeg|jpg|gif|webp|bmp|svg\+xml);base64,|blob:)/i;

export interface HwpPageDimensions { width: number; height: number; pageNumber: number; sectionIndex: number }
export interface MountedSvgResult { svgEl: SVGSVGElement | null; externalRefsBlocked: number; svgsSanitized: number }
export interface ReflowedPageHtmlResult { element: HTMLElement; externalRefsBlocked: number }
interface RawOutlineEntry { level?: number; number?: string; title?: string; page?: number }

const normalizeWhitespace = (text: string): string => text.replace(/\u00a0/g, " ").replace(/[ \t]+/g, " ").trim();
const parseStyleValue = (style: string, prop: string): string | null =>
	new RegExp(`(?:^|;)\\s*${prop}\\s*:\\s*([^;]+)`, "i").exec(style)?.[1]?.trim() ?? null;
const parsePixelStyle = (style: string, prop: string): number | null => {
	const raw = new RegExp(`(?:^|;)\\s*${prop}\\s*:\\s*(-?\\d+(?:\\.\\d+)?)px`, "i").exec(style)?.[1];
	const v = raw !== undefined ? Number.parseFloat(raw) : Number.NaN;
	return Number.isFinite(v) ? v : null;
};

export function decodeRhwpJsonText(raw: string): string {
	const trimmed = raw.trim();
	if (trimmed.startsWith('"') && trimmed.endsWith('"')) {
		const parsed = tryParseJson<unknown>(trimmed);
		if (typeof parsed === "string") return parsed;
	}
	return raw;
}

export function getHwpPageDimensions(doc: HwpDocument, pageIndex: number): HwpPageDimensions {
	const info = tryParseJson<{ width?: number; height?: number; pageNumber?: number; sectionIndex?: number }>(
		(() => { try { return doc.getPageInfo(pageIndex); } catch { return ""; } })()
	);
	return {
		width: typeof info?.width === "number" && Number.isFinite(info.width) && info.width > 0 ? info.width : 793.7,
		height: typeof info?.height === "number" && Number.isFinite(info.height) && info.height > 0 ? info.height : 1122.5,
		pageNumber: Number.isInteger(info?.pageNumber) && (info?.pageNumber ?? 0) > 0 ? info!.pageNumber! : pageIndex + 1,
		sectionIndex: Number.isInteger(info?.sectionIndex) ? info!.sectionIndex! : 0,
	};
}

function resolveSectionStartPages(doc: HwpDocument, sectionCount: number, pageCount: number): Map<number, number> {
	const starts = new Map<number, number>();
	const d = doc as unknown as {
		getPageOfPosition?: (sec: number, para: number) => string;
		getPageInfo?: (page: number) => string;
		getPositionOfPage?: (page: number) => string;
	};
	const safeJson = <T>(fn: () => string): T | null => { try { return tryParseJson<T>(fn()); } catch { return null; } };
	if (typeof d.getPageOfPosition === "function") {
		for (let sec = 0; sec < sectionCount; sec += 1) {
			const r = safeJson<{ ok?: boolean; page?: number }>(() => d.getPageOfPosition!(sec, 0));
			if (r && r.ok !== false && Number.isInteger(r.page) && r.page! >= 0 && r.page! < pageCount) starts.set(sec, r.page! + 1);
		}
	}
	for (let p = 0; p < pageCount && starts.size < sectionCount; p += 1) {
		const info = typeof d.getPageInfo === "function" ? safeJson<{ sectionIndex?: number }>(() => d.getPageInfo!(p)) : null;
		const sec = info?.sectionIndex;
		if (Number.isInteger(sec) && sec! >= 0 && sec! < sectionCount && !starts.has(sec!)) starts.set(sec!, p + 1);
	}
	for (let p = 0; p < pageCount && starts.size < sectionCount; p += 1) {
		const pos = typeof d.getPositionOfPage === "function" ? safeJson<{ ok?: boolean; sec?: number }>(() => d.getPositionOfPage!(p)) : null;
		if (pos && pos.ok !== false && Number.isInteger(pos.sec) && pos.sec! >= 0 && pos.sec! < sectionCount && !starts.has(pos.sec!)) {
			starts.set(pos.sec!, p + 1);
		}
	}
	return starts;
}

export function buildHwpOutline(doc: HwpDocument): DocumentOutlineItem[] {
	const pageCount = Math.max(0, doc.pageCount());
	const items: DocumentOutlineItem[] = [];
	try {
		const parsed = tryParseJson<{ outline?: RawOutlineEntry[] }>(doc.getOutlineNavigation());
		(parsed?.outline ?? []).forEach((entry, idx) => {
			const titleCore = normalizeWhitespace(entry?.title ?? "");
			if (!titleCore) return;
			const prefix = normalizeWhitespace(entry?.number ?? "");
			const page = clamp(entry?.page ?? 1, 1, Math.max(1, pageCount));
			items.push({ id: `hwp-outline-${idx + 1}`, title: prefix ? `${prefix} ${titleCore}` : titleCore, level: clamp(entry?.level ?? 1, 1, 6), subpath: `#page=${page}`, target: { kind: "page", page } });
		});
	} catch { /* fall back */ }
	if (items.length > 0) return items;

	let sectionCount = 1;
	try { sectionCount = Math.max(1, doc.getSectionCount()); } catch { sectionCount = 1; }
	if (sectionCount > 1 && pageCount > 0) {
		const starts = resolveSectionStartPages(doc, sectionCount, pageCount);
		if (starts.size > 0) {
			let lastPage = 1;
			for (let sec = 0; sec < sectionCount; sec += 1) {
				const page = (lastPage = clamp(starts.get(sec) ?? lastPage, 1, pageCount));
				items.push({ id: `hwp-section-${sec + 1}`, title: `Section ${sec + 1}`, level: 1, subpath: `#page=${page}`, target: { kind: "page", page } });
			}
		}
	}
	if (items.length === 0) {
		for (let p = 1; p <= pageCount; p += 1) items.push({ id: `hwp-page-${p}`, title: `Page ${p}`, level: 1, subpath: `#page=${p}`, target: { kind: "page", page: p } });
	}
	return items;
}

export function mountSanitizedHwpSvg(rawSvg: string, targetDoc: Document): MountedSvgResult {
	const sanitized = sanitizeSvgWithReport(rawSvg);
	const parsedDoc = getDomParser().parseFromString(sanitized.svg, "image/svg+xml");
	const rootEl = parsedDoc.documentElement;
	if (!rootEl || parsedDoc.getElementsByTagName("parsererror").length > 0 || rootEl.localName.toLowerCase() !== "svg") {
		return { svgEl: null, externalRefsBlocked: sanitized.externalRefsBlocked, svgsSanitized: 1 };
	}
	if (!rootEl.getAttribute("viewBox")) {
		const w = Number.parseFloat(rootEl.getAttribute("width") ?? "");
		const h = Number.parseFloat(rootEl.getAttribute("height") ?? "");
		if (Number.isFinite(w) && Number.isFinite(h) && w > 0 && h > 0) rootEl.setAttribute("viewBox", `0 0 ${w} ${h}`);
	}
	const imported = targetDoc.importNode(rootEl, true) as unknown as SVGSVGElement;
	imported.classList.add("ne-hwp-page-svg");
	imported.setAttribute("preserveAspectRatio", "xMidYMin meet");
	imported.removeAttribute("width");
	imported.removeAttribute("height");
	return { svgEl: imported, externalRefsBlocked: sanitized.externalRefsBlocked, svgsSanitized: 1 };
}

function sanitizeHtmlPage(rawHtml: string): Document {
	const clean = DOMPurify.sanitize(rawHtml, {
		USE_PROFILES: { html: true },
		FORBID_TAGS: ["script", "iframe", "object", "embed", "form", "style", "link", "meta"],
		FORBID_ATTR: ["onerror", "onload", "onclick", "onmouseover", "onfocus", "onblur"],
	});
	return getDomParser().parseFromString(clean, "text/html");
}

function applySafeInlineTextFormatting(sourceEl: Element, targetEl: HTMLElement): void {
	const style = sourceEl.getAttribute("style") ?? "";
	if (!style) return;
	const w = parseStyleValue(style, "font-weight");
	if (w === "bold" || w === "600" || w === "700" || w === "800") targetEl.classList.add("ne-hwp-run-bold");
	const fs = parseStyleValue(style, "font-style");
	if (fs === "italic" || fs === "oblique") targetEl.classList.add("ne-hwp-run-italic");
	const dec = parseStyleValue(style, "text-decoration");
	if (dec?.includes("underline")) targetEl.classList.add("ne-hwp-run-underline");
	if (dec?.includes("line-through")) targetEl.classList.add("ne-hwp-run-strike");
	const size = parsePixelStyle(style, "font-size");
	if (size !== null && size >= 18) targetEl.classList.add("ne-hwp-run-large");
}

const extractLineText = (lineEl: Element): string => {
	const runs = Array.from(lineEl.querySelectorAll(".text-run"));
	return runs.length > 0 ? normalizeWhitespace(runs.map((r) => r.textContent ?? "").join("")) : normalizeWhitespace((lineEl.textContent ?? "").replace(/\r?\n/g, " "));
};
const extractCellText = (cellEl: Element): string => {
	const lines = Array.from(cellEl.querySelectorAll(".text-line"));
	return lines.length > 0 ? normalizeWhitespace(lines.map(extractLineText).filter(Boolean).join(" ")) : normalizeWhitespace((cellEl.textContent ?? "").replace(/\r?\n/g, " "));
};

function buildFlowTable(tableEl: Element, tableControl: HwpPageControlItem | undefined, targetDoc: Document): { element: HTMLTableElement; rows: string[][] } {
	const outTable = makeEl(targetDoc, "table", "ne-hwp-flow-table");
	const tbody = createEl("tbody");
	outTable.appendChild(tbody);
	const rawCells = Array.from(tableEl.querySelectorAll("td, th"));
	const rowGroups = new Map<number, Array<{ col: number; text: string; colSpan: number; rowSpan: number }>>();
	const readSpan = (el: Element, attr: string) => Math.max(1, Number.parseInt(el.getAttribute(attr) ?? "1", 10) || 1);
	const toCell = (cellEl: Element, col: number) => ({ col, text: extractCellText(cellEl), colSpan: readSpan(cellEl, "colspan"), rowSpan: readSpan(cellEl, "rowspan") });

	if (tableControl?.cells && tableControl.cells.length === rawCells.length && rawCells.length > 0) {
		rawCells.forEach((cellEl, i) => {
			const lc = tableControl.cells![i];
			if (!lc) return;
			const list = rowGroups.get(lc.row) ?? [];
			list.push({ col: lc.col, text: extractCellText(cellEl), colSpan: Math.max(1, lc.colSpan || 1), rowSpan: Math.max(1, lc.rowSpan || 1) });
			rowGroups.set(lc.row, list);
		});
	} else {
		const nativeRows = Array.from(tableEl.querySelectorAll("tr"));
		if (nativeRows.length === 1 && rawCells.length > 1) {
			const buckets: Array<{ top: number; cells: Array<{ cellEl: Element; left: number }> }> = [];
			rawCells.forEach((cellEl, idx) => {
				const st = cellEl.querySelector(".text-line")?.getAttribute("style") ?? cellEl.getAttribute("style") ?? "";
				const top = parsePixelStyle(st, "top") ?? idx;
				const left = parsePixelStyle(st, "left") ?? idx;
				const b = buckets.find((x) => Math.abs(x.top - top) <= 4);
				if (b) b.cells.push({ cellEl, left });
				else buckets.push({ top, cells: [{ cellEl, left }] });
			});
			buckets.sort((a, b) => a.top - b.top).forEach((bucket, r) => {
				rowGroups.set(r, bucket.cells.sort((a, b) => a.left - b.left).map((item, c) => toCell(item.cellEl, c)));
			});
		} else {
			nativeRows.forEach((tr, r) => {
				const cells = Array.from(tr.querySelectorAll("td, th"));
				if (cells.length > 0) rowGroups.set(r, cells.map((cellEl, c) => toCell(cellEl, c)));
			});
		}
	}

	const textRows: string[][] = [];
	for (const rowNum of Array.from(rowGroups.keys()).sort((a, b) => a - b)) {
		const tr = createEl("tr");
		const textRow: string[] = [];
		for (const cell of (rowGroups.get(rowNum) ?? []).sort((a, b) => a.col - b.col)) {
			const td = makeEl(targetDoc, "td", undefined, cell.text);
			if (cell.colSpan > 1) td.colSpan = cell.colSpan;
			if (cell.rowSpan > 1) td.rowSpan = cell.rowSpan;
			tr.appendChild(td);
			textRow.push(cell.text);
		}
		tbody.appendChild(tr);
		textRows.push(textRow);
	}
	return { element: outTable, rows: textRows };
}

const findLineEquations = (eqs: readonly HwpExtractedEquation[], placed: ReadonlySet<string>, lineTop: number, lineH: number) =>
	eqs.filter((eq) => !placed.has(eq.id) && eq.bounds && Math.abs(eq.bounds.y - lineTop) <= Math.max(14, lineH * 0.75));

export async function copyImageElementAsPng(img: HTMLImageElement): Promise<boolean> {
	if (
		typeof navigator === "undefined" ||
		!navigator.clipboard ||
		typeof navigator.clipboard.write !== "function" ||
		typeof ClipboardItem !== "function"
	) {
		showNotice(t("tiff.copyPageImageUnsupported"));
		return false;
	}
	const width = img.naturalWidth || img.width;
	const height = img.naturalHeight || img.height;
	if (!Number.isFinite(width) || !Number.isFinite(height) || width <= 0 || height <= 0) {
		showNotice(t("tiff.copyPageImageFailed"));
		return false;
	}
	try {
		const canvas = createEl("canvas");
		canvas.width = width;
		canvas.height = height;
		const ctx = canvas.getContext("2d");
		if (!ctx) {
			showNotice(t("tiff.copyPageImageFailed"));
			return false;
		}
		ctx.drawImage(img, 0, 0, width, height);
		const blob = await new Promise<Blob | null>((resolve) => {
			if (typeof canvas.toBlob !== "function") {
				resolve(null);
				return;
			}
			canvas.toBlob((result) => resolve(result), "image/png");
		});
		if (!blob) {
			showNotice(t("tiff.copyPageImageFailed"));
			return false;
		}
		await navigator.clipboard.write([new ClipboardItem({ "image/png": blob })]);
		showNotice(t("hwp.copiedImage"));
		return true;
	} catch {
		showNotice(t("tiff.copyPageImageFailed"));
		return false;
	}
}

export function renderReflowedHwpPageHtml(
	doc: HwpDocument,
	pageIndex: number,
	pageEquations: readonly HwpExtractedEquation[],
	targetDoc: Document,
	enableMathClickCopy: boolean
): ReflowedPageHtmlResult {
	const parsedDoc = sanitizeHtmlPage(doc.renderPageHtml(pageIndex));
	const tableControls = parsePageControlLayout(doc, pageIndex).filter((c) => c.type === "table");
	let externalRefsBlocked = 0;

	const sectionEl = makeEl(targetDoc, "section", "ne-hwp-continuous-page", undefined, { "data-page-index": String(pageIndex), "data-page-number": String(pageIndex + 1) });
	const headerText = normalizeWhitespace(parsedDoc.querySelector(".page-header")?.textContent ?? "");
	if (headerText) sectionEl.appendChild(makeEl(targetDoc, "header", "ne-hwp-flow-header", headerText));

	const bodyRoot = parsedDoc.querySelector(".page-body") ?? parsedDoc.body;
	const blocks: Array<{ top: number; left: number; order: number; node: HTMLElement }> = [];
	let order = 0;
	const placedIds = new Set<string>();

	for (const eqEl of Array.from(bodyRoot.querySelectorAll(".hwp-equation, [data-equation], [data-script]"))) {
		const rawScript = (eqEl.getAttribute("data-script") ?? eqEl.getAttribute("data-equation") ?? eqEl.textContent ?? "").trim();
		const matchEq = rawScript ? pageEquations.find((e) => !placedIds.has(e.id) && e.script === rawScript) : undefined;
		const latex = matchEq?.latex ?? (rawScript ? hwpEquationToLatex(rawScript) : "");
		if (!latex) continue;
		if (matchEq) placedIds.add(matchEq.id);
		const st = eqEl.getAttribute("style") ?? "";
		const widget = createMathWidget({ latex, display: matchEq?.display ?? false, enableClickCopy: enableMathClickCopy });
		widget.setAttribute("data-hwp-script", rawScript);
		blocks.push({ top: parsePixelStyle(st, "top") ?? matchEq?.bounds?.y ?? order * 20, left: parsePixelStyle(st, "left") ?? matchEq?.bounds?.x ?? 0, order: order++, node: widget });
		eqEl.remove();
	}

	Array.from(bodyRoot.querySelectorAll("table")).forEach((tableEl, idx) => {
		const st = tableEl.getAttribute("style") ?? "";
		const ctrl = tableControls[idx];
		const { element: tableNode, rows } = buildFlowTable(tableEl, ctrl, targetDoc);
		const wrapEl = makeEl(targetDoc, "div", "ne-hwp-flow-table-wrap");
		const markdown = hwpTableRowsToMarkdown(rows);
		if (markdown) {
			const copyBtn = makeBtn(
				targetDoc,
				"ne-office-btn ne-hwp-table-copy-btn",
				t("hwp.copyTable"),
				() => {
					void copyTextToClipboard(hwpTableRowsToMarkdown(rows), t("hwp.copiedTable"));
				},
				{ "aria-label": t("hwp.copyTableAria"), title: t("hwp.copyTableAria") }
			);
			wrapEl.appendChild(copyBtn);
		}
		wrapEl.appendChild(tableNode);
		blocks.push({ top: parsePixelStyle(st, "top") ?? ctrl?.y ?? order * 20, left: parsePixelStyle(st, "left") ?? ctrl?.x ?? 0, order: order++, node: wrapEl });
	});

	for (const imgEl of Array.from(bodyRoot.querySelectorAll("img"))) {
		if (imgEl.closest("table")) continue;
		const src = (imgEl.getAttribute("src") ?? "").trim();
		if (!src) continue;
		if (isExternalNetworkUrl(src) || !SAFE_IMAGE_URL_RE.test(src)) { externalRefsBlocked += 1; continue; }
		const st = imgEl.getAttribute("style") ?? "";
		const fig = makeEl(targetDoc, "figure", "ne-hwp-flow-figure");
		const wrapEl = makeEl(targetDoc, "div", "ne-hwp-flow-image-wrap");
		const flowImg = makeEl(targetDoc, "img", "ne-hwp-flow-image", undefined, { src, alt: imgEl.getAttribute("alt") ?? "" });
		const copyBtn = makeBtn(
			targetDoc,
			"ne-office-btn ne-hwp-image-copy-btn",
			t("hwp.copyImageAria"),
			() => {
				void copyImageElementAsPng(flowImg);
			},
			{ "aria-label": t("hwp.copyImageAria"), title: t("hwp.copyImageAria") }
		);
		wrapEl.append(copyBtn, flowImg);
		fig.appendChild(wrapEl);
		blocks.push({ top: parsePixelStyle(st, "top") ?? order * 20, left: parsePixelStyle(st, "left") ?? 0, order: order++, node: fig });
	}

	for (const lineEl of Array.from(bodyRoot.querySelectorAll(".text-line")).filter((l) => !l.closest("table"))) {
		const st = lineEl.getAttribute("style") ?? "";
		const lineTop = parsePixelStyle(st, "top") ?? order * 20;
		const lineLeft = parsePixelStyle(st, "left") ?? 0;
		const lineEqs = findLineEquations(pageEquations, placedIds, lineTop, parsePixelStyle(st, "height") ?? 18);
		const runs = Array.from(lineEl.querySelectorAll(".text-run"));
		const plain = extractLineText(lineEl);
		if (!plain && lineEqs.length === 0) continue;

		const pEl = makeEl(targetDoc, "p", "ne-hwp-flow-para");
		const pieces: Array<{ x: number; node: Node; isMath: boolean }> = [];
		if (runs.length > 0) {
			for (const run of runs) {
				const text = run.textContent ?? "";
				if (!text) continue;
				const span = makeEl(targetDoc, "span", "ne-hwp-flow-run", text);
				applySafeInlineTextFormatting(run, span);
				pieces.push({ x: parsePixelStyle(run.getAttribute("style") ?? "", "left") ?? lineLeft, node: span, isMath: false });
			}
		} else if (plain) pieces.push({ x: lineLeft, node: targetDoc.createTextNode(plain), isMath: false });
		for (const eq of lineEqs) {
			placedIds.add(eq.id);
			const widget = createMathWidget({ latex: eq.latex, display: false, enableClickCopy: enableMathClickCopy });
			widget.setAttribute("data-hwp-script", eq.script);
			pieces.push({ x: eq.bounds?.x ?? lineLeft, node: widget, isMath: true });
		}
		pieces.sort((a, b) => a.x - b.x).forEach((piece, i) => {
			if (i > 0 && (pieces[i - 1]?.isMath || piece.isMath)) pEl.appendChild(targetDoc.createTextNode(" "));
			pEl.appendChild(piece.node);
		});
		blocks.push({ top: lineTop, left: lineLeft, order: order++, node: pEl });
	}

	for (const eq of pageEquations) {
		if (placedIds.has(eq.id)) continue;
		placedIds.add(eq.id);
		const widget = createMathWidget({ latex: eq.latex, display: eq.display || !eq.bounds, enableClickCopy: enableMathClickCopy });
		widget.setAttribute("data-hwp-script", eq.script);
		blocks.push({ top: eq.bounds?.y ?? 10_000 + order, left: eq.bounds?.x ?? 0, order: order++, node: widget });
	}

	blocks.sort((a, b) => (Math.abs(a.top - b.top) > 3 ? a.top - b.top : Math.abs(a.left - b.left) > 3 ? a.left - b.left : a.order - b.order));
	const bodyEl = makeEl(targetDoc, "div", "ne-hwp-flow-body");
	for (const b of blocks) bodyEl.appendChild(b.node);
	if (blocks.length === 0) {
		for (const line of decodeRhwpJsonText(doc.getPageText(pageIndex)).trim().split(/\r?\n/)) {
			if (line.trim()) bodyEl.appendChild(makeEl(targetDoc, "p", "ne-hwp-flow-para", line.trim()));
		}
	}
	sectionEl.appendChild(bodyEl);
	const footerText = normalizeWhitespace(parsedDoc.querySelector(".page-footer")?.textContent ?? "");
	if (footerText) sectionEl.appendChild(makeEl(targetDoc, "footer", "ne-hwp-flow-footer", footerText));
	return { element: sectionEl, externalRefsBlocked };
}

export function hwpTableRowsToMarkdown(rows: readonly (readonly string[])[]): string {
	const nonEmpty = rows.filter((r) => r.length > 0);
	const colCount = nonEmpty.length > 0 ? Math.max(...nonEmpty.map((r) => r.length)) : 0;
	if (colCount <= 0) return "";
	const fmt = (row: readonly string[]) => `| ${Array.from({ length: colCount }, (_, c) => escapeMarkdownTableCell(row[c] ?? "", " ")).join(" | ")} |`;
	return [fmt(nonEmpty[0]!), `| ${Array<string>(colCount).fill("---").join(" | ")} |`, ...nonEmpty.slice(1).map(fmt)].join("\n");
}

function extractPageMarkdownAndText(
	doc: HwpDocument,
	pageIndex: number,
	pageEquations: readonly HwpExtractedEquation[],
	headingLevels: ReadonlyMap<string, number>
): { markdown: string; searchText: string } {
	const parsedDoc = sanitizeHtmlPage(doc.renderPageHtml(pageIndex));
	const tableControls = parsePageControlLayout(doc, pageIndex).filter((c) => c.type === "table");
	const bodyRoot = parsedDoc.querySelector(".page-body") ?? parsedDoc.body;
	const blocks: Array<{ top: number; order: number; md: string; plain: string }> = [];
	let order = 0;
	const placedIds = new Set<string>();

	Array.from(bodyRoot.querySelectorAll("table")).forEach((tableEl, idx) => {
		const ctrl = tableControls[idx];
		const top = parsePixelStyle(tableEl.getAttribute("style") ?? "", "top") ?? ctrl?.y ?? order * 20;
		const { rows } = buildFlowTable(tableEl, ctrl, parsedDoc);
		const mdTable = hwpTableRowsToMarkdown(rows);
		if (mdTable) blocks.push({ top, order: order++, md: mdTable, plain: rows.map((r) => r.join(" ")).join("\n").trim() });
	});

	for (const lineEl of Array.from(bodyRoot.querySelectorAll(".text-line")).filter((l) => !l.closest("table"))) {
		const st = lineEl.getAttribute("style") ?? "";
		const lineTop = parsePixelStyle(st, "top") ?? order * 20;
		const text = extractLineText(lineEl);
		const inlineEqs = findLineEquations(pageEquations, placedIds, lineTop, parsePixelStyle(st, "height") ?? 18);
		if (!text && inlineEqs.length === 0) continue;
		const mdParts: string[] = [];
		const plainParts: string[] = [];
		if (text) {
			const lvl = headingLevels.get(text);
			mdParts.push(lvl !== undefined ? `${"#".repeat(clamp(lvl, 1, 6))} ${text}` : text);
			plainParts.push(text);
		}
		for (const eq of inlineEqs) { placedIds.add(eq.id); mdParts.push(formatLatexForClipboard(eq.latex, false)); plainParts.push(eq.latex); }
		blocks.push({ top: lineTop, order: order++, md: mdParts.join(" "), plain: plainParts.join(" ") });
	}

	for (const eq of pageEquations) {
		if (placedIds.has(eq.id)) continue;
		placedIds.add(eq.id);
		blocks.push({ top: eq.bounds?.y ?? 10_000 + order, order: order++, md: formatLatexForClipboard(eq.latex, eq.display), plain: `${eq.latex} ${eq.script}` });
	}
	blocks.sort((a, b) => (Math.abs(a.top - b.top) > 3 ? a.top - b.top : a.order - b.order));
	if (blocks.length === 0) {
		const fallback = decodeRhwpJsonText(doc.getPageText(pageIndex)).trim();
		return { markdown: fallback, searchText: fallback };
	}
	return { markdown: blocks.map((b) => b.md).join("\n\n").trim(), searchText: blocks.map((b) => b.plain).join("\n").trim() };
}

export function extractHwpMarkdownFromDocument(
	doc: HwpDocument,
	equationsByPage: ReadonlyMap<number, readonly HwpExtractedEquation[]>,
	pageIndices?: readonly number[]
): string {
	const pageCount = Math.max(0, doc.pageCount());
	const targets = pageIndices?.length ? pageIndices.filter((p) => p >= 0 && p < pageCount) : Array.from({ length: pageCount }, (_, i) => i);
	const headingLevels = new Map<string, number>();
	try {
		for (const entry of tryParseJson<{ outline?: RawOutlineEntry[] }>(doc.getOutlineNavigation())?.outline ?? []) {
			const clean = normalizeWhitespace(entry?.title ?? "");
			if (clean) headingLevels.set(clean, clamp(entry?.level ?? 1, 1, 6));
		}
	} catch { /* optional */ }
	return targets.map((p) => extractPageMarkdownAndText(doc, p, equationsByPage.get(p) ?? [], headingLevels).markdown).filter(Boolean).join("\n\n").trim();
}

export function extractHwpSearchSectionsFromDocument(
	doc: HwpDocument,
	equationsByPage: ReadonlyMap<number, readonly HwpExtractedEquation[]>
): IndexedDocumentSection[] {
	const emptyHeadings = new Map<string, number>();
	return Array.from({ length: Math.max(0, doc.pageCount()) }, (_, p) => ({
		locationLabel: `Page ${p + 1}`,
		subpath: `#page=${p + 1}`,
		text: extractPageMarkdownAndText(doc, p, equationsByPage.get(p) ?? [], emptyHeadings).searchText,
	}));
}
