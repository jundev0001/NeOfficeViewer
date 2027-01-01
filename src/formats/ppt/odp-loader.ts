import { CorruptedDocumentError } from "../../contracts/types";
import { createSafeMediaUrl, makeEl, revokeBlobUrls, setCssVars } from "../../utils/dom";
import {
	extractOdfInlineText,
	normalizeOdfColor,
	openOdfPackage,
	parseOdfLengthToPx,
	sanitizeOdfImageAsset,
	type OpenedOdfPackage,
} from "../../utils/odf-helpers";
import {
	findDirectChild,
	findFirstDescendant,
	getAttrByLocalName,
	getDirectChildren,
	getLocalName,
} from "../../utils/ooxml-helpers";
import type { LoadedPptDeck, PptSlideModel } from "./pptx-loader";

const DEFAULT_ODP_WIDTH = 960;
const DEFAULT_ODP_HEIGHT = 540;
const MAX_STYLE_DEPTH = 16;
const MAX_TABLE_ROW_REPEAT = 64;
const MAX_TABLE_COL_REPEAT = 32;
const SHAPE_TAG_NAMES = new Set([
	"custom-shape",
	"rect",
	"ellipse",
	"circle",
	"polygon",
	"caption",
]);
const IGNORED_NOTES_FRAME_CLASSES = new Set([
	"page",
	"page-number",
	"header",
	"footer",
	"date-time",
]);
const IGNORED_NOTES_INLINE_TAGS = new Set([
	"page-number",
	"page-count",
	"date",
	"time",
	"annotation",
	"note-body",
]);
const PCT_SIZE_RE = /^\s*(\d+(?:\.\d+)?)\s*%\s*$/;
const TRANSLATE_RE = /translate\(\s*([^,\s)]+)(?:[\s,]+([^)\s]+))?\s*\)/i;
const MULTI_WS_RE = /[\r\n\t ]+/g;

type OdpTextAlign = "left" | "center" | "right" | "justify";

interface OdpTextStyle {
	bold?: boolean;
	italic?: boolean;
	underline?: boolean;
	strike?: boolean;
	fontSizePx?: number;
	fontSizePct?: number;
	color?: string;
}

interface OdpParagraphStyle {
	textAlign?: OdpTextAlign;
}

interface OdpGraphicStyle {
	fill?: string;
	fillColor?: string;
	stroke?: string;
	strokeColor?: string;
}

interface OdpPageStyle {
	fill?: string;
	fillColor?: string;
}

interface OdpStyleEntry {
	name: string;
	family: string;
	parentName?: string;
	text: OdpTextStyle;
	paragraph: OdpParagraphStyle;
	graphic: OdpGraphicStyle;
	page: OdpPageStyle;
	cellBgColor?: string;
}

interface ResolvedOdpStyle {
	text: OdpTextStyle;
	paragraph: OdpParagraphStyle;
	graphic: OdpGraphicStyle;
	page: OdpPageStyle;
	cellBgColor?: string;
}

interface OdpStyleRegistry {
	byFamilyAndName: Map<string, OdpStyleEntry>;
	byName: Map<string, OdpStyleEntry>;
	pageLayouts: Map<string, { width: number; height: number }>;
	firstPageLayout: { width: number; height: number } | null;
	masterPages: Map<string, { pageLayoutName?: string; styleName?: string }>;
	firstMasterPage: { pageLayoutName?: string; styleName?: string } | null;
}

interface OdpRun {
	text: string;
	style: OdpTextStyle;
	isLineBreak?: boolean;
	isExplicitSpace?: boolean;
}

interface OdpParagraphBlock {
	kind: "paragraph";
	align?: OdpTextAlign;
	runs: OdpRun[];
}

interface OdpListItem {
	blocks: OdpBlock[];
}

interface OdpListBlock {
	kind: "list";
	items: OdpListItem[];
}

type OdpBlock = OdpParagraphBlock | OdpListBlock;

interface OdpTableCell {
	blocks: OdpBlock[];
	colSpan: number;
	rowSpan: number;
	bgColor?: string;
}

interface OdpTableRow {
	cells: OdpTableCell[];
	isHeader: boolean;
}

interface OdpTableModel {
	rows: OdpTableRow[];
}

interface OdpImageRef {
	assetPath: string;
	alt: string;
}

interface OdpFrameModel {
	x?: number;
	y?: number;
	width?: number;
	height?: number;
	hasExplicitBounds: boolean;
	presentationClass: string;
	fillColor?: string;
	strokeColor?: string;
	blocks?: OdpBlock[];
	image?: OdpImageRef;
	table?: OdpTableModel;
}

interface ParsedOdpSlide {
	model: PptSlideModel;
	backgroundColor?: string;
	frames: OdpFrameModel[];
}

interface CachedOdpMedia {
	bytes: Uint8Array;
	mimeType: string;
}

function clampFontSizePx(px: number): number {
	return Math.min(200, Math.max(6, Number(px.toFixed(2))));
}

function parseFontWeight(raw: string | null): boolean | undefined {
	if (!raw) return undefined;
	const norm = raw.trim().toLowerCase();
	if (norm === "bold" || norm === "bolder") return true;
	if (norm === "normal" || norm === "lighter") return false;
	const numeric = Number.parseInt(norm, 10);
	if (Number.isFinite(numeric)) return numeric >= 600;
	return undefined;
}

function parseFontStyle(raw: string | null): boolean | undefined {
	if (!raw) return undefined;
	const norm = raw.trim().toLowerCase();
	if (norm === "italic" || norm === "oblique") return true;
	if (norm === "normal") return false;
	return undefined;
}

function parseDecorationFlag(raw: string | null): boolean | undefined {
	if (!raw) return undefined;
	const norm = raw.trim().toLowerCase();
	if (!norm) return undefined;
	return norm !== "none";
}

function parseTextAlign(raw: string | null): OdpTextAlign | undefined {
	if (!raw) return undefined;
	const norm = raw.trim().toLowerCase();
	if (norm === "center") return "center";
	if (norm === "right" || norm === "end") return "right";
	if (norm === "justify") return "justify";
	if (norm === "left" || norm === "start") return "left";
	return undefined;
}

function parseTextProps(el: Element): OdpTextStyle {
	const out: OdpTextStyle = {};
	const bold = parseFontWeight(getAttrByLocalName(el, "font-weight"));
	if (bold !== undefined) out.bold = bold;
	const italic = parseFontStyle(getAttrByLocalName(el, "font-style"));
	if (italic !== undefined) out.italic = italic;
	const underline = parseDecorationFlag(getAttrByLocalName(el, "text-underline-style"));
	if (underline !== undefined) out.underline = underline;
	const strike = parseDecorationFlag(getAttrByLocalName(el, "text-line-through-style"));
	if (strike !== undefined) out.strike = strike;
	const color = normalizeOdfColor(getAttrByLocalName(el, "color"));
	if (color) out.color = color;

	const rawSize = getAttrByLocalName(el, "font-size");
	if (rawSize) {
		const px = parseOdfLengthToPx(rawSize);
		if (px !== undefined && px > 0) {
			out.fontSizePx = clampFontSizePx(px);
		} else {
			const pctMatch = PCT_SIZE_RE.exec(rawSize);
			if (pctMatch) {
				const pct = Number.parseFloat(pctMatch[1] ?? "");
				if (Number.isFinite(pct) && pct > 0) out.fontSizePct = pct;
			}
		}
	}
	return out;
}

function parseParagraphProps(el: Element): OdpParagraphStyle {
	const out: OdpParagraphStyle = {};
	const align = parseTextAlign(getAttrByLocalName(el, "text-align"));
	if (align) out.textAlign = align;
	return out;
}

function parseGraphicProps(el: Element): OdpGraphicStyle {
	const out: OdpGraphicStyle = {};
	const fill = getAttrByLocalName(el, "fill")?.trim().toLowerCase();
	if (fill) out.fill = fill;
	const fillColor = normalizeOdfColor(getAttrByLocalName(el, "fill-color"));
	if (fillColor) out.fillColor = fillColor;
	const stroke = getAttrByLocalName(el, "stroke")?.trim().toLowerCase();
	if (stroke) out.stroke = stroke;
	const strokeColor = normalizeOdfColor(getAttrByLocalName(el, "stroke-color"));
	if (strokeColor) out.strokeColor = strokeColor;
	return out;
}

function parseDrawingPageProps(el: Element): OdpPageStyle {
	const out: OdpPageStyle = {};
	const fill = getAttrByLocalName(el, "fill")?.trim().toLowerCase();
	if (fill) out.fill = fill;
	const fillColor =
		normalizeOdfColor(getAttrByLocalName(el, "fill-color")) ??
		normalizeOdfColor(getAttrByLocalName(el, "background-color"));
	if (fillColor) out.fillColor = fillColor;
	return out;
}

function mergeTextStyle(base: OdpTextStyle, override: OdpTextStyle): OdpTextStyle {
	const merged: OdpTextStyle = { ...base };
	if (override.bold !== undefined) merged.bold = override.bold;
	if (override.italic !== undefined) merged.italic = override.italic;
	if (override.underline !== undefined) merged.underline = override.underline;
	if (override.strike !== undefined) merged.strike = override.strike;
	if (override.color !== undefined) merged.color = override.color;
	if (override.fontSizePx !== undefined) {
		merged.fontSizePx = override.fontSizePx;
		merged.fontSizePct = undefined;
	} else if (override.fontSizePct !== undefined) {
		if (base.fontSizePx !== undefined) {
			merged.fontSizePx = clampFontSizePx((base.fontSizePx * override.fontSizePct) / 100);
		} else {
			merged.fontSizePct = override.fontSizePct;
		}
	}
	return merged;
}

function mergeGraphicStyle(base: OdpGraphicStyle, override: OdpGraphicStyle): OdpGraphicStyle {
	const merged: OdpGraphicStyle = { ...base };
	if (override.fill !== undefined) {
		merged.fill = override.fill;
		if (override.fill === "none") merged.fillColor = undefined;
	}
	if (override.fillColor !== undefined && override.fill !== "none") {
		merged.fillColor = override.fillColor;
	}
	if (override.stroke !== undefined) {
		merged.stroke = override.stroke;
		if (override.stroke === "none") merged.strokeColor = undefined;
	}
	if (override.strokeColor !== undefined && override.stroke !== "none") {
		merged.strokeColor = override.strokeColor;
	}
	return merged;
}

function mergePageStyle(base: OdpPageStyle, override: OdpPageStyle): OdpPageStyle {
	const merged: OdpPageStyle = { ...base };
	if (override.fill !== undefined) {
		merged.fill = override.fill;
		if (override.fill === "none") merged.fillColor = undefined;
	}
	if (override.fillColor !== undefined && override.fill !== "none") {
		merged.fillColor = override.fillColor;
	}
	return merged;
}

function parseStyleElement(el: Element): OdpStyleEntry | null {
	const name = getAttrByLocalName(el, "name")?.trim();
	if (!name) return null;
	const family = getAttrByLocalName(el, "family")?.trim().toLowerCase() ?? "";
	const parentName = getAttrByLocalName(el, "parent-style-name")?.trim() || undefined;
	let text: OdpTextStyle = {};
	let paragraph: OdpParagraphStyle = {};
	let graphic: OdpGraphicStyle = {};
	let page: OdpPageStyle = {};
	let cellBgColor: string | undefined;

	for (const child of getDirectChildren(el)) {
		const local = getLocalName(child);
		if (local === "text-properties") {
			text = mergeTextStyle(text, parseTextProps(child));
		} else if (local === "paragraph-properties") {
			paragraph = { ...paragraph, ...parseParagraphProps(child) };
		} else if (local === "graphic-properties") {
			graphic = mergeGraphicStyle(graphic, parseGraphicProps(child));
		} else if (local === "drawing-page-properties") {
			page = mergePageStyle(page, parseDrawingPageProps(child));
		} else if (local === "table-cell-properties") {
			const bg = normalizeOdfColor(getAttrByLocalName(child, "background-color"));
			if (bg) cellBgColor = bg;
		}
	}

	return { name, family, parentName, text, paragraph, graphic, page, cellBgColor };
}

function collectStylesFromDoc(doc: Document, registry: OdpStyleRegistry): void {
	const all = doc.getElementsByTagName("*");
	for (let i = 0; i < all.length; i += 1) {
		const el = all[i];
		if (!el) continue;
		const local = getLocalName(el);
		if (local === "style") {
			const entry = parseStyleElement(el);
			if (!entry) continue;
			if (entry.family) {
				registry.byFamilyAndName.set(`${entry.family}:${entry.name}`, entry);
			}
			registry.byName.set(entry.name, entry);
		} else if (local === "page-layout") {
			const layoutName = getAttrByLocalName(el, "name")?.trim() ?? "";
			const props = findDirectChild(el, "page-layout-properties") ?? findFirstDescendant(el, "page-layout-properties");
			if (!props) continue;
			const w = parseOdfLengthToPx(getAttrByLocalName(props, "page-width"));
			const h = parseOdfLengthToPx(getAttrByLocalName(props, "page-height"));
			if (w !== undefined && h !== undefined && w > 0 && h > 0) {
				const dims = { width: w, height: h };
				if (layoutName) registry.pageLayouts.set(layoutName, dims);
				registry.firstPageLayout ??= dims;
			}
		} else if (local === "master-page") {
			const masterName = getAttrByLocalName(el, "name")?.trim() ?? "";
			const pageLayoutName = getAttrByLocalName(el, "page-layout-name")?.trim() || undefined;
			const styleName = getAttrByLocalName(el, "style-name")?.trim() || undefined;
			const info = { pageLayoutName, styleName };
			if (masterName) registry.masterPages.set(masterName, info);
			registry.firstMasterPage ??= info;
		}
	}
}

function buildStyleRegistry(stylesDoc: Document | null, contentDoc: Document): OdpStyleRegistry {
	const registry: OdpStyleRegistry = {
		byFamilyAndName: new Map(),
		byName: new Map(),
		pageLayouts: new Map(),
		firstPageLayout: null,
		masterPages: new Map(),
		firstMasterPage: null,
	};
	if (stylesDoc) collectStylesFromDoc(stylesDoc, registry);
	collectStylesFromDoc(contentDoc, registry);
	return registry;
}

function findRawStyleEntry(
	registry: OdpStyleRegistry,
	name: string,
	preferredFamilies: readonly string[]
): OdpStyleEntry | undefined {
	for (const family of preferredFamilies) {
		const hit = registry.byFamilyAndName.get(`${family}:${name}`);
		if (hit) return hit;
	}
	return registry.byName.get(name);
}

function resolveNamedStyle(
	registry: OdpStyleRegistry,
	name: string | null | undefined,
	preferredFamilies: readonly string[],
	visited?: Set<string>,
	depth = 0
): ResolvedOdpStyle {
	const empty: ResolvedOdpStyle = { text: {}, paragraph: {}, graphic: {}, page: {} };
	if (!name || depth >= MAX_STYLE_DEPTH) return empty;
	const trimmed = name.trim();
	if (!trimmed) return empty;
	const entry = findRawStyleEntry(registry, trimmed, preferredFamilies);
	if (!entry) return empty;

	const key = `${entry.family}:${entry.name}`;
	const seen = visited ?? new Set<string>();
	if (seen.has(key)) return empty;
	seen.add(key);

	const parentFamilies = entry.family ? [entry.family, ...preferredFamilies] : preferredFamilies;
	const parent = entry.parentName
		? resolveNamedStyle(registry, entry.parentName, parentFamilies, seen, depth + 1)
		: empty;

	return {
		text: mergeTextStyle(parent.text, entry.text),
		paragraph: { ...parent.paragraph, ...entry.paragraph },
		graphic: mergeGraphicStyle(parent.graphic, entry.graphic),
		page: mergePageStyle(parent.page, entry.page),
		cellBgColor: entry.cellBgColor ?? parent.cellBgColor,
	};
}

function mergeResolvedStyles(base: ResolvedOdpStyle, next: ResolvedOdpStyle): ResolvedOdpStyle {
	return {
		text: mergeTextStyle(base.text, next.text),
		paragraph: { ...base.paragraph, ...next.paragraph },
		graphic: mergeGraphicStyle(base.graphic, next.graphic),
		page: mergePageStyle(base.page, next.page),
		cellBgColor: next.cellBgColor ?? base.cellBgColor,
	};
}

function getElementStyleRefs(el: Element): {
	presentationStyle?: string;
	drawStyle?: string;
	textStyle?: string;
	tableStyle?: string;
} {
	const refs: {
		presentationStyle?: string;
		drawStyle?: string;
		textStyle?: string;
		tableStyle?: string;
	} = {};
	for (let i = 0; i < el.attributes.length; i += 1) {
		const attr = el.attributes[i];
		if (!attr) continue;
		const fullName = attr.name;
		const local = attr.localName || (fullName.includes(":") ? fullName.slice(fullName.indexOf(":") + 1) : fullName);
		const prefix = fullName.includes(":") ? fullName.slice(0, fullName.indexOf(":")) : "";
		const val = attr.value.trim();
		if (!val) continue;
		if (local === "style-name") {
			if (prefix === "presentation") refs.presentationStyle = val;
			else if (prefix === "table") refs.tableStyle = val;
			else if (prefix === "text") refs.textStyle = val;
			else refs.drawStyle = val;
		} else if (local === "text-style-name") {
			refs.textStyle = val;
		}
	}
	return refs;
}

function resolveFrameStyle(el: Element, registry: OdpStyleRegistry): ResolvedOdpStyle {
	const refs = getElementStyleRefs(el);
	let style: ResolvedOdpStyle = { text: {}, paragraph: {}, graphic: {}, page: {} };
	if (refs.presentationStyle) {
		style = mergeResolvedStyles(style, resolveNamedStyle(registry, refs.presentationStyle, ["presentation", "graphic"]));
	}
	if (refs.drawStyle) {
		style = mergeResolvedStyles(style, resolveNamedStyle(registry, refs.drawStyle, ["graphic", "presentation"]));
	}
	if (refs.textStyle) {
		style = mergeResolvedStyles(style, resolveNamedStyle(registry, refs.textStyle, ["paragraph", "text"]));
	}
	return style;
}

function parseTransformTranslate(raw: string | null): { tx?: number; ty?: number } {
	if (!raw) return {};
	const match = TRANSLATE_RE.exec(raw);
	if (!match) return {};
	const tx = parseOdfLengthToPx(match[1]);
	const ty = match[2] ? parseOdfLengthToPx(match[2]) : 0;
	return { tx, ty };
}

function collectParagraphRuns(
	node: Node,
	inheritedTextStyle: OdpTextStyle,
	registry: OdpStyleRegistry,
	out: OdpRun[]
): void {
	if (node.nodeType === 3) {
		const raw = node.nodeValue ?? "";
		if (!raw) return;
		const normalized = raw.replace(MULTI_WS_RE, " ");
		if (normalized) {
			out.push({ text: normalized, style: inheritedTextStyle });
		}
		return;
	}
	if (node.nodeType !== 1) return;
	const el = node as Element;
	const local = getLocalName(el);
	if (local === "annotation" || local === "note-body") return;
	if (local === "s") {
		const countRaw = getAttrByLocalName(el, "c");
		const count = Math.min(Math.max(Number.parseInt(countRaw ?? "1", 10) || 1, 1), 256);
		out.push({ text: " ".repeat(count), style: inheritedTextStyle, isExplicitSpace: true });
		return;
	}
	if (local === "tab") {
		out.push({ text: "\t", style: inheritedTextStyle, isExplicitSpace: true });
		return;
	}
	if (local === "line-break") {
		out.push({ text: "\n", style: inheritedTextStyle, isLineBreak: true });
		return;
	}

	let nextStyle = inheritedTextStyle;
	if (local === "span") {
		const spanStyleName = getAttrByLocalName(el, "style-name");
		if (spanStyleName) {
			const resolved = resolveNamedStyle(registry, spanStyleName, ["text", "paragraph"]);
			nextStyle = mergeTextStyle(inheritedTextStyle, resolved.text);
		}
	}

	for (let i = 0; i < el.childNodes.length; i += 1) {
		const child = el.childNodes[i];
		if (child) collectParagraphRuns(child, nextStyle, registry, out);
	}
}

function trimEdgeWhitespaceRuns(runs: OdpRun[]): OdpRun[] {
	const cleaned = runs.slice();
	while (cleaned.length > 0) {
		const first = cleaned[0];
		if (!first || first.isExplicitSpace || first.isLineBreak) break;
		const trimmedStart = first.text.replace(/^ +/, "");
		if (trimmedStart.length === 0) {
			cleaned.shift();
		} else {
			cleaned[0] = { ...first, text: trimmedStart };
			break;
		}
	}
	while (cleaned.length > 0) {
		const lastIdx = cleaned.length - 1;
		const last = cleaned[lastIdx];
		if (!last || last.isExplicitSpace || last.isLineBreak) break;
		const trimmedEnd = last.text.replace(/ +$/, "");
		if (trimmedEnd.length === 0) {
			cleaned.pop();
		} else {
			cleaned[lastIdx] = { ...last, text: trimmedEnd };
			break;
		}
	}
	return cleaned;
}

function parseParagraphElement(
	el: Element,
	baseTextStyle: OdpTextStyle,
	baseParagraphStyle: OdpParagraphStyle,
	registry: OdpStyleRegistry
): OdpParagraphBlock {
	const styleName = getAttrByLocalName(el, "style-name");
	const resolved = styleName
		? resolveNamedStyle(registry, styleName, ["paragraph", "text"])
		: { text: {}, paragraph: {}, graphic: {}, page: {} };
	const textStyle = mergeTextStyle(baseTextStyle, resolved.text);
	const align = resolved.paragraph.textAlign ?? baseParagraphStyle.textAlign;
	const runs: OdpRun[] = [];
	for (let i = 0; i < el.childNodes.length; i += 1) {
		const child = el.childNodes[i];
		if (child) collectParagraphRuns(child, textStyle, registry, runs);
	}
	return {
		kind: "paragraph",
		align,
		runs: trimEdgeWhitespaceRuns(runs),
	};
}

function parseListElement(
	listEl: Element,
	baseTextStyle: OdpTextStyle,
	baseParagraphStyle: OdpParagraphStyle,
	registry: OdpStyleRegistry
): OdpListBlock {
	const items: OdpListItem[] = [];
	for (const child of getDirectChildren(listEl)) {
		const local = getLocalName(child);
		if (local !== "list-item" && local !== "list-header") continue;
		const itemBlocks = parseTextContainerBlocks(child, baseTextStyle, baseParagraphStyle, registry);
		if (itemBlocks.length > 0) {
			items.push({ blocks: itemBlocks });
		}
	}
	return { kind: "list", items };
}

function parseTextContainerBlocks(
	containerEl: Element,
	baseTextStyle: OdpTextStyle,
	baseParagraphStyle: OdpParagraphStyle,
	registry: OdpStyleRegistry
): OdpBlock[] {
	const blocks: OdpBlock[] = [];
	for (const child of getDirectChildren(containerEl)) {
		const local = getLocalName(child);
		if (local === "p" || local === "h") {
			blocks.push(parseParagraphElement(child, baseTextStyle, baseParagraphStyle, registry));
		} else if (local === "list") {
			const listBlock = parseListElement(child, baseTextStyle, baseParagraphStyle, registry);
			if (listBlock.items.length > 0) blocks.push(listBlock);
		}
	}
	return blocks;
}

function extractBlocksPlainLines(blocks: readonly OdpBlock[], out: string[], listDepth = 0): void {
	for (const block of blocks) {
		if (block.kind === "paragraph") {
			const line = block.runs.map((r) => r.text).join("").trim();
			if (line) {
				out.push(listDepth > 0 ? `${"  ".repeat(listDepth - 1)}- ${line}` : line);
			}
		} else {
			for (const item of block.items) {
				extractBlocksPlainLines(item.blocks, out, listDepth + 1);
			}
		}
	}
}

function parsePositiveIntAttr(el: Element, localName: string, fallback = 1): number {
	const raw = getAttrByLocalName(el, localName);
	if (!raw) return fallback;
	const parsed = Number.parseInt(raw, 10);
	return Number.isSafeInteger(parsed) && parsed >= 1 ? parsed : fallback;
}

function parseTableRow(
	rowEl: Element,
	isHeader: boolean,
	baseTextStyle: OdpTextStyle,
	registry: OdpStyleRegistry
): OdpTableRow {
	const rawEntries: Array<{ cell: OdpTableCell; repeat: number; hasText: boolean }> = [];
	for (const child of getDirectChildren(rowEl)) {
		const local = getLocalName(child);
		if (local !== "table-cell") continue;
		const cellStyleName = getAttrByLocalName(child, "style-name");
		const resolved = cellStyleName
			? resolveNamedStyle(registry, cellStyleName, ["table-cell", "paragraph", "text"])
			: { text: {}, paragraph: {}, graphic: {}, page: {} };
		const cellTextStyle = mergeTextStyle(baseTextStyle, resolved.text);
		const blocks = parseTextContainerBlocks(child, cellTextStyle, resolved.paragraph, registry);
		const lines: string[] = [];
		extractBlocksPlainLines(blocks, lines);
		const colSpan = parsePositiveIntAttr(child, "number-columns-spanned", 1);
		const rowSpan = parsePositiveIntAttr(child, "number-rows-spanned", 1);
		const repeat = Math.min(parsePositiveIntAttr(child, "number-columns-repeated", 1), MAX_TABLE_COL_REPEAT);
		const cellBgColor =
			resolved.cellBgColor ??
			(resolved.graphic.fill === "none" ? undefined : resolved.graphic.fillColor);
		rawEntries.push({
			cell: {
				blocks,
				colSpan,
				rowSpan,
				bgColor: cellBgColor,
			},
			repeat,
			hasText: lines.length > 0 || Boolean(cellBgColor),
		});
	}

	// Avoid expanding trailing empty repeated cells (common in OpenDocument exports).
	const cells: OdpTableCell[] = [];
	for (let i = 0; i < rawEntries.length; i += 1) {
		const entry = rawEntries[i];
		if (!entry) continue;
		const isTrailingEmpty = !entry.hasText && i === rawEntries.length - 1;
		const count = isTrailingEmpty ? 1 : entry.repeat;
		for (let r = 0; r < count; r += 1) {
			cells.push(entry.cell);
		}
	}
	return { cells, isHeader };
}

function parseTableElement(
	tableEl: Element,
	baseTextStyle: OdpTextStyle,
	registry: OdpStyleRegistry
): OdpTableModel | null {
	const rows: OdpTableRow[] = [];
	const pushRowElement = (rowEl: Element, isHeader: boolean): void => {
		const parsed = parseTableRow(rowEl, isHeader, baseTextStyle, registry);
		if (parsed.cells.length === 0) return;
		const repeat = Math.min(parsePositiveIntAttr(rowEl, "number-rows-repeated", 1), MAX_TABLE_ROW_REPEAT);
		const hasAnyContent = parsed.cells.some((c) => {
			if (c.bgColor) return true;
			const cellLines: string[] = [];
			extractBlocksPlainLines(c.blocks, cellLines);
			return cellLines.length > 0;
		});
		const count = hasAnyContent ? repeat : 1;
		for (let i = 0; i < count; i += 1) {
			rows.push(parsed);
		}
	};

	for (const child of getDirectChildren(tableEl)) {
		const local = getLocalName(child);
		if (local === "table-header-rows") {
			for (const headerRow of getDirectChildren(child)) {
				if (getLocalName(headerRow) === "table-row") {
					pushRowElement(headerRow, true);
				}
			}
		} else if (local === "table-row") {
			pushRowElement(child, false);
		}
	}

	return rows.length > 0 ? { rows } : null;
}

function extractTablePlainLines(table: OdpTableModel, out: string[]): void {
	for (const row of table.rows) {
		const cellTexts = row.cells.map((cell) => {
			const cellLines: string[] = [];
			extractBlocksPlainLines(cell.blocks, cellLines);
			return cellLines.join(" ").trim();
		});
		if (cellTexts.some(Boolean)) {
			out.push(cellTexts.join(" | "));
		}
	}
}

function extractNotesNodeText(node: Node, out: string[]): void {
	if (node.nodeType === 3) {
		if (node.nodeValue) out.push(node.nodeValue);
		return;
	}
	if (node.nodeType !== 1) return;
	const el = node as Element;
	const local = getLocalName(el);
	if (IGNORED_NOTES_INLINE_TAGS.has(local)) return;
	if (local === "s") {
		const countRaw = getAttrByLocalName(el, "c");
		const count = Math.min(Math.max(Number.parseInt(countRaw ?? "1", 10) || 1, 1), 256);
		out.push(" ".repeat(count));
		return;
	}
	if (local === "tab") {
		out.push("\t");
		return;
	}
	if (local === "line-break") {
		out.push("\n");
		return;
	}
	for (let i = 0; i < el.childNodes.length; i += 1) {
		const child = el.childNodes[i];
		if (child) extractNotesNodeText(child, out);
	}
}

function collectNotesTextFromBox(textBoxEl: Element, lines: string[]): void {
	for (const child of getDirectChildren(textBoxEl)) {
		const local = getLocalName(child);
		if (local === "p" || local === "h") {
			const parts: string[] = [];
			for (let i = 0; i < child.childNodes.length; i += 1) {
				const node = child.childNodes[i];
				if (node) extractNotesNodeText(node, parts);
			}
			const text = parts.join("").replace(MULTI_WS_RE, " ").trim();
			if (text) lines.push(text);
		} else if (local === "list") {
			for (const item of getDirectChildren(child)) {
				const itemLocal = getLocalName(item);
				if (itemLocal === "list-item" || itemLocal === "list-header") {
					collectNotesTextFromBox(item, lines);
				}
			}
		}
	}
}

function extractSpeakerNotes(pageEl: Element): string {
	const notesEl = findDirectChild(pageEl, "notes");
	if (!notesEl) return "";

	const allElements = notesEl.getElementsByTagName("*");
	const explicitNotesBoxes: Element[] = [];
	const fallbackBoxes: Element[] = [];

	for (let i = 0; i < allElements.length; i += 1) {
		const el = allElements[i];
		if (!el || getLocalName(el) !== "frame") continue;
		const frameClass = getAttrByLocalName(el, "class")?.trim().toLowerCase() ?? "";
		const textBox = findDirectChild(el, "text-box");
		if (!textBox) continue;
		if (frameClass === "notes") {
			explicitNotesBoxes.push(textBox);
		} else if (!IGNORED_NOTES_FRAME_CLASSES.has(frameClass)) {
			fallbackBoxes.push(textBox);
		}
	}

	const boxes = explicitNotesBoxes.length > 0 ? explicitNotesBoxes : fallbackBoxes;
	const lines: string[] = [];
	for (const box of boxes) {
		collectNotesTextFromBox(box, lines);
	}
	return lines.join("\n").trim();
}

function extractFrameAltText(frameEl: Element): string {
	const titleEl = findDirectChild(frameEl, "title");
	if (titleEl) {
		const text = extractOdfInlineText(titleEl).trim();
		if (text) return text;
	}
	const descEl = findDirectChild(frameEl, "desc");
	if (descEl) {
		const text = extractOdfInlineText(descEl).trim();
		if (text) return text;
	}
	return getAttrByLocalName(frameEl, "name")?.trim() ?? "";
}

function resolveCachedOdpImage(
	pkg: OpenedOdfPackage,
	rawHref: string | null,
	mediaCache: Map<string, CachedOdpMedia>
): string | null {
	const internalPath = pkg.resolveInternalHref(rawHref);
	if (!internalPath) return null;
	if (mediaCache.has(internalPath)) return internalPath;
	const rawBytes = pkg.getBytes(internalPath);
	if (!rawBytes || rawBytes.byteLength === 0) return null;
	const sanitized = sanitizeOdfImageAsset(internalPath, rawBytes, pkg.sanitizationReport);
	mediaCache.set(internalPath, { bytes: sanitized.bytes, mimeType: sanitized.mimeType });
	return internalPath;
}

function extractElementBounds(
	el: Element,
	offsetX: number,
	offsetY: number
): {
	x?: number;
	y?: number;
	width?: number;
	height?: number;
	hasExplicitBounds: boolean;
} {
	const translate = parseTransformTranslate(getAttrByLocalName(el, "transform"));
	const rawX = parseOdfLengthToPx(getAttrByLocalName(el, "x")) ?? translate.tx;
	const rawY = parseOdfLengthToPx(getAttrByLocalName(el, "y")) ?? translate.ty;
	const width = parseOdfLengthToPx(getAttrByLocalName(el, "width"));
	const height = parseOdfLengthToPx(getAttrByLocalName(el, "height"));
	const x = rawX !== undefined ? rawX + offsetX : undefined;
	const y = rawY !== undefined ? rawY + offsetY : undefined;
	const hasExplicitBounds = x !== undefined || y !== undefined || width !== undefined || height !== undefined;
	return { x, y, width, height, hasExplicitBounds };
}

function collectSlideFrames(
	containerEl: Element,
	pkg: OpenedOdfPackage,
	registry: OdpStyleRegistry,
	mediaCache: Map<string, CachedOdpMedia>,
	outFrames: OdpFrameModel[],
	bodyLines: string[],
	titleHolder: { title: string },
	offsetX = 0,
	offsetY = 0
): void {
	for (const child of getDirectChildren(containerEl)) {
		const local = getLocalName(child);
		if (local === "notes") continue;

		if (local === "g") {
			const groupTranslate = parseTransformTranslate(getAttrByLocalName(child, "transform"));
			collectSlideFrames(
				child,
				pkg,
				registry,
				mediaCache,
				outFrames,
				bodyLines,
				titleHolder,
				offsetX + (groupTranslate.tx ?? 0),
				offsetY + (groupTranslate.ty ?? 0)
			);
			continue;
		}

		if (local === "frame") {
			const bounds = extractElementBounds(child, offsetX, offsetY);
			const presentationClass = getAttrByLocalName(child, "class")?.trim().toLowerCase() ?? "";
			const resolved = resolveFrameStyle(child, registry);
			const fillColor = resolved.graphic.fill === "none" ? undefined : resolved.graphic.fillColor;
			const strokeColor = resolved.graphic.stroke === "none" ? undefined : resolved.graphic.strokeColor;

			let blocks: OdpBlock[] | undefined;
			let image: OdpImageRef | undefined;
			let table: OdpTableModel | undefined;

			for (const frameChild of getDirectChildren(child)) {
				const childLocal = getLocalName(frameChild);
				if (childLocal === "text-box") {
					const parsedBlocks = parseTextContainerBlocks(
						frameChild,
						resolved.text,
						resolved.paragraph,
						registry
					);
					if (parsedBlocks.length > 0) {
						blocks = blocks ? [...blocks, ...parsedBlocks] : parsedBlocks;
					}
				} else if (childLocal === "image") {
					const href = getAttrByLocalName(frameChild, "href");
					const assetPath = resolveCachedOdpImage(pkg, href, mediaCache);
					if (assetPath && !image) {
						image = { assetPath, alt: extractFrameAltText(child) };
					}
				} else if (childLocal === "table") {
					const parsedTable = parseTableElement(frameChild, resolved.text, registry);
					if (parsedTable) table = parsedTable;
				}
			}

			if (blocks) {
				const frameLines: string[] = [];
				extractBlocksPlainLines(blocks, frameLines);
				if (presentationClass === "title" && !titleHolder.title && frameLines.length > 0) {
					titleHolder.title = frameLines.join(" ").trim();
				}
				bodyLines.push(...frameLines);
			}
			if (table) {
				extractTablePlainLines(table, bodyLines);
			}

			if (blocks || image || table || fillColor || strokeColor) {
				outFrames.push({
					...bounds,
					presentationClass,
					fillColor,
					strokeColor,
					blocks,
					image,
					table,
				});
			}
			continue;
		}

		if (SHAPE_TAG_NAMES.has(local)) {
			const bounds = extractElementBounds(child, offsetX, offsetY);
			const presentationClass = getAttrByLocalName(child, "class")?.trim().toLowerCase() ?? "";
			const resolved = resolveFrameStyle(child, registry);
			const fillColor = resolved.graphic.fill === "none" ? undefined : resolved.graphic.fillColor;
			const strokeColor = resolved.graphic.stroke === "none" ? undefined : resolved.graphic.strokeColor;
			const parsedBlocks = parseTextContainerBlocks(child, resolved.text, resolved.paragraph, registry);
			const blocks = parsedBlocks.length > 0 ? parsedBlocks : undefined;

			if (blocks) {
				const shapeLines: string[] = [];
				extractBlocksPlainLines(blocks, shapeLines);
				if (presentationClass === "title" && !titleHolder.title && shapeLines.length > 0) {
					titleHolder.title = shapeLines.join(" ").trim();
				}
				bodyLines.push(...shapeLines);
			}

			if (blocks || fillColor || strokeColor) {
				outFrames.push({
					...bounds,
					presentationClass,
					fillColor,
					strokeColor,
					blocks,
				});
			}
			continue;
		}

		if (local === "table") {
			const table = parseTableElement(child, {}, registry);
			if (table) {
				extractTablePlainLines(table, bodyLines);
				outFrames.push({
					hasExplicitBounds: false,
					presentationClass: "",
					table,
				});
			}
		}
	}
}

function resolveSlideDimensions(
	registry: OdpStyleRegistry,
	firstPageEl: Element
): { width: number; height: number } {
	const masterName = getAttrByLocalName(firstPageEl, "master-page-name")?.trim();
	const master = (masterName ? registry.masterPages.get(masterName) : undefined) ?? registry.firstMasterPage;
	const layoutDims =
		(master?.pageLayoutName ? registry.pageLayouts.get(master.pageLayoutName) : undefined) ??
		registry.firstPageLayout;
	if (!layoutDims || layoutDims.width <= 0 || layoutDims.height <= 0) {
		return { width: DEFAULT_ODP_WIDTH, height: DEFAULT_ODP_HEIGHT };
	}
	return {
		width: Math.max(1, Math.round(layoutDims.width)),
		height: Math.max(1, Math.round(layoutDims.height)),
	};
}

function resolveSlideBackgroundColor(pageEl: Element, registry: OdpStyleRegistry): string | undefined {
	const pageStyleName = getAttrByLocalName(pageEl, "style-name")?.trim();
	if (pageStyleName) {
		const resolved = resolveNamedStyle(registry, pageStyleName, ["drawing-page"]);
		if (resolved.page.fill === "none") return undefined;
		if (resolved.page.fillColor) return resolved.page.fillColor;
	}
	const masterName = getAttrByLocalName(pageEl, "master-page-name")?.trim();
	const master = (masterName ? registry.masterPages.get(masterName) : undefined) ?? registry.firstMasterPage;
	if (master?.styleName) {
		const masterResolved = resolveNamedStyle(registry, master.styleName, ["drawing-page"]);
		if (masterResolved.page.fill !== "none" && masterResolved.page.fillColor) {
			return masterResolved.page.fillColor;
		}
	}
	return undefined;
}

function renderRunElement(doc: Document, run: OdpRun): HTMLElement {
	if (run.isLineBreak) {
		return makeEl(doc, "br");
	}
	const classes = ["ne-odp-run"];
	if (run.style.bold) classes.push("ne-odp-bold");
	if (run.style.italic) classes.push("ne-odp-italic");
	if (run.style.underline) classes.push("ne-odp-underline");
	if (run.style.strike) classes.push("ne-odp-strike");

	const span = makeEl(doc, "span", classes.join(" "), run.text);
	const vars: Record<string, string> = {};
	if (run.style.color) vars["--ne-odp-color"] = run.style.color;
	if (run.style.fontSizePx !== undefined) vars["--ne-odp-font-size"] = `${run.style.fontSizePx}px`;
	if (Object.keys(vars).length > 0) setCssVars(span, vars);
	return span;
}

function renderBlocksInto(doc: Document, container: HTMLElement, blocks: readonly OdpBlock[]): void {
	for (const block of blocks) {
		if (block.kind === "paragraph") {
			const classes = ["ne-odp-p"];
			if (block.align === "center") classes.push("ne-odp-align-center");
			else if (block.align === "right") classes.push("ne-odp-align-right");
			else if (block.align === "justify") classes.push("ne-odp-align-justify");
			const pEl = makeEl(doc, "p", classes.join(" "));
			for (const run of block.runs) {
				pEl.appendChild(renderRunElement(doc, run));
			}
			container.appendChild(pEl);
		} else {
			const ulEl = makeEl(doc, "ul", "ne-odp-list");
			for (const item of block.items) {
				const liEl = makeEl(doc, "li", "ne-odp-list-item");
				renderBlocksInto(doc, liEl, item.blocks);
				ulEl.appendChild(liEl);
			}
			container.appendChild(ulEl);
		}
	}
}

function renderTableElement(doc: Document, table: OdpTableModel): HTMLTableElement {
	const tableEl = makeEl(doc, "table", "ne-odp-table");
	const headerRows = table.rows.filter((r) => r.isHeader);
	const bodyRows = table.rows.filter((r) => !r.isHeader);

	const appendRows = (sectionEl: HTMLElement, rows: readonly OdpTableRow[], cellTag: "th" | "td"): void => {
		for (const row of rows) {
			const trEl = makeEl(doc, "tr");
			for (const cell of row.cells) {
				const attrs: Record<string, string> = {};
				if (cell.colSpan > 1) attrs.colspan = String(cell.colSpan);
				if (cell.rowSpan > 1) attrs.rowspan = String(cell.rowSpan);
				const cellEl = makeEl(doc, cellTag, undefined, undefined, Object.keys(attrs).length > 0 ? attrs : undefined);
				if (cell.bgColor) {
					setCssVars(cellEl, { "--ne-odp-cell-bg": cell.bgColor });
				}
				renderBlocksInto(doc, cellEl, cell.blocks);
				trEl.appendChild(cellEl);
			}
			sectionEl.appendChild(trEl);
		}
	};

	if (headerRows.length > 0) {
		const theadEl = makeEl(doc, "thead");
		appendRows(theadEl, headerRows, "th");
		tableEl.appendChild(theadEl);
	}
	if (bodyRows.length > 0) {
		const tbodyEl = makeEl(doc, "tbody");
		appendRows(tbodyEl, bodyRows, "td");
		tableEl.appendChild(tbodyEl);
	}
	return tableEl;
}

function loadOdpDeckSync(input: ArrayBuffer | Uint8Array): LoadedPptDeck {
	const pkg = openOdfPackage(input, "odp");
	const rootEl = pkg.contentDoc.documentElement;
	const bodyEl = findDirectChild(rootEl, "body") ?? findFirstDescendant(rootEl, "body");
	const presentationEl = bodyEl
		? (findDirectChild(bodyEl, "presentation") ?? findFirstDescendant(bodyEl, "presentation"))
		: null;

	const pageElements = presentationEl
		? getDirectChildren(presentationEl).filter((el) => getLocalName(el) === "page")
		: [];

	if (pageElements.length === 0) {
		throw new CorruptedDocumentError(
			"No slides (<draw:page>) found in .odp OpenDocument presentation.",
			"odp"
		);
	}

	const registry = buildStyleRegistry(pkg.stylesDoc, pkg.contentDoc);
	const { width, height } = resolveSlideDimensions(registry, pageElements[0]!);
	const mediaCache = new Map<string, CachedOdpMedia>();
	const deckBlobUrls = new Set<string>();

	const parsedSlides: ParsedOdpSlide[] = pageElements.map((pageEl, idx) => {
		const slideNumber = idx + 1;
		const frames: OdpFrameModel[] = [];
		const bodyLines: string[] = [];
		const titleHolder = { title: "" };

		collectSlideFrames(pageEl, pkg, registry, mediaCache, frames, bodyLines, titleHolder);

		const pageName = getAttrByLocalName(pageEl, "name")?.trim() ?? "";
		const firstLine = bodyLines[0]?.replace(/^- /, "").trim().slice(0, 80) ?? "";
		const title = titleHolder.title || pageName || firstLine || `Slide ${slideNumber}`;
		const speakerNotes = extractSpeakerNotes(pageEl);

		const model: PptSlideModel = {
			index: idx,
			slideNumber,
			title,
			bodyText: bodyLines.join("\n").trim(),
			speakerNotes,
			equations: [],
			mathPlaceholders: new Map(),
		};

		return {
			model,
			backgroundColor: resolveSlideBackgroundColor(pageEl, registry),
			frames,
		};
	});

	const renderSlideElement: LoadedPptDeck["renderSlideElement"] = (slideIndex, doc) => {
		const slide = parsedSlides[slideIndex];
		if (!slide) {
			return {
				element: makeEl(doc, "div", "ne-ppt-empty-slide", "Slide not found."),
				ready: Promise.resolve(),
				dispose: () => {},
			};
		}

		const slideBlobUrls = new Set<string>();
		const slideEl = makeEl(doc, "div", "ne-odp-slide");
		const slideVars: Record<string, string> = {
			"--ne-odp-w": `${width}px`,
			"--ne-odp-h": `${height}px`,
		};
		if (slide.backgroundColor) {
			slideVars["--ne-odp-bg"] = slide.backgroundColor;
		}
		setCssVars(slideEl, slideVars);

		for (const frame of slide.frames) {
			const frameClasses = ["ne-odp-frame"];
			if (!frame.hasExplicitBounds) frameClasses.push("ne-odp-frame--flow");
			if (frame.presentationClass === "title") frameClasses.push("ne-odp-frame--title");
			else if (frame.presentationClass === "subtitle") frameClasses.push("ne-odp-frame--subtitle");
			if (frame.strokeColor) frameClasses.push("ne-odp-frame--stroked");

			const frameEl = makeEl(doc, "div", frameClasses.join(" "));
			const frameVars: Record<string, string> = {};
			if (frame.x !== undefined) frameVars["--ne-odp-x"] = `${Number(frame.x.toFixed(2))}px`;
			if (frame.y !== undefined) frameVars["--ne-odp-y"] = `${Number(frame.y.toFixed(2))}px`;
			if (frame.width !== undefined) frameVars["--ne-odp-fw"] = `${Number(frame.width.toFixed(2))}px`;
			if (frame.height !== undefined) frameVars["--ne-odp-fh"] = `${Number(frame.height.toFixed(2))}px`;
			if (frame.fillColor) frameVars["--ne-odp-fill"] = frame.fillColor;
			if (frame.strokeColor) frameVars["--ne-odp-stroke"] = frame.strokeColor;
			if (Object.keys(frameVars).length > 0) setCssVars(frameEl, frameVars);

			if (frame.image) {
				const asset = mediaCache.get(frame.image.assetPath);
				if (asset) {
					const url = createSafeMediaUrl(asset.bytes, asset.mimeType, slideBlobUrls);
					if (url.startsWith("blob:")) deckBlobUrls.add(url);
					const imgEl = makeEl(doc, "img", "ne-odp-image", undefined, {
						src: url,
						alt: frame.image.alt,
					});
					frameEl.appendChild(imgEl);
				}
			}

			if (frame.blocks && frame.blocks.length > 0) {
				const textBoxEl = makeEl(doc, "div", "ne-odp-text-box");
				renderBlocksInto(doc, textBoxEl, frame.blocks);
				frameEl.appendChild(textBoxEl);
			}

			if (frame.table) {
				frameEl.appendChild(renderTableElement(doc, frame.table));
			}

			slideEl.appendChild(frameEl);
		}

		let disposed = false;
		return {
			element: slideEl,
			ready: Promise.resolve(),
			dispose: () => {
				if (disposed) return;
				disposed = true;
				revokeBlobUrls(slideBlobUrls);
				for (const url of slideBlobUrls) {
					deckBlobUrls.delete(url);
				}
				slideBlobUrls.clear();
			},
		};
	};

	return {
		kind: "odp",
		width,
		height,
		slides: parsedSlides.map((s) => s.model),
		sanitizationReport: pkg.sanitizationReport,
		renderSlideElement,
		disposeDeck: () => {
			if (deckBlobUrls.size > 0) {
				revokeBlobUrls(deckBlobUrls);
				deckBlobUrls.clear();
			}
			mediaCache.clear();
		},
	};
}

export function loadOdpDeck(input: ArrayBuffer | Uint8Array): Promise<LoadedPptDeck> {
	try {
		return Promise.resolve(loadOdpDeckSync(input));
	} catch (error) {
		return Promise.reject(error instanceof Error ? error : new Error(String(error)));
	}
}
