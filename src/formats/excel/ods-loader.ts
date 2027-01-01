import { CorruptedDocumentError } from "../../contracts/types";
import { DEFAULT_OFFICE_THEME_COLORS } from "../../core/ooxml-charts";
import { clamp } from "../../utils/dom";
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
import {
	buildCumulativeOffsets,
	DEFAULT_COL_WIDTH_PX,
	DEFAULT_ROW_HEIGHT_PX,
	type CellBorderEdge,
	type CellBorders,
	type CellBorderStyle,
	type CellHyperlink,
	type CellRange,
	type CellStyleMeta,
	type ParsedSheetModel,
	type SheetCellData,
	type SheetImageAsset,
} from "./excel-utils";
import type { ParsedWorkbookModel } from "./workbook-loader";

const MAX_COL_STYLE_SLOTS = 1024;
const MAX_SHEET_COLS = 512;
const MAX_SHEET_ROWS = 50_000;
const MAX_CELL_COL_REPEAT = 256;
const MAX_EMPTY_ROW_SKIP = MAX_SHEET_ROWS;
const MAX_TOTAL_SHEET_CELLS = 250_000;
const MAX_GROUP_DEPTH = 32;

const MIN_COL_WIDTH_PX = 48;
const MAX_COL_WIDTH_PX = 420;
const MIN_ROW_HEIGHT_PX = 20;
const MAX_ROW_HEIGHT_PX = 220;

const SAFE_EXTERNAL_SCHEME_RE = /^(?:https?:\/\/|mailto:)/i;

interface RawOdsBorders {
	top?: CellBorderEdge | null;
	right?: CellBorderEdge | null;
	bottom?: CellBorderEdge | null;
	left?: CellBorderEdge | null;
}

interface RawOdsCellStyle {
	parentName?: string;
	bold?: boolean;
	italic?: boolean;
	underline?: boolean;
	strike?: boolean;
	textColor?: string | null;
	bgColor?: string | null;
	align?: "left" | "center" | "right" | null;
	valign?: "top" | "middle" | "bottom" | null;
	wrapText?: boolean;
	borders?: RawOdsBorders;
}

interface RawOdsLengthStyle {
	parentName?: string;
	px?: number;
}

interface OdsStyleCatalog {
	resolveCellStyle(name: string | null | undefined): CellStyleMeta | undefined;
	resolveColWidth(name: string | null | undefined): number | undefined;
	resolveRowHeight(name: string | null | undefined): number | undefined;
}

interface OdsColumnSpec {
	width: number;
	defaultCellStyle?: CellStyleMeta;
}

interface ParsedRowCellEntry {
	col: number;
	cell: SheetCellData;
}

interface ParsedRowMergeEntry {
	col: number;
	colSpan: number;
	rowSpan: number;
}

function parsePositiveInt(raw: string | null | undefined, fallback = 1): number {
	if (!raw) return fallback;
	const n = Number.parseInt(raw.trim(), 10);
	return Number.isSafeInteger(n) && n > 0 ? n : fallback;
}

function hasAsciiControlChar(value: string): boolean {
	for (let i = 0; i < value.length; i += 1) {
		const code = value.charCodeAt(i);
		if (code <= 0x1f || code === 0x7f) return true;
	}
	return false;
}

const ODS_CALC_SHEET_RANGE_RE =
	/^\$?(?:'((?:[^']|'')+)'|([^.!$][^.!]*))\.\s*(\$?[A-Za-z]{1,3}\$?\d+(?::\.?\$?[A-Za-z]{1,3}\$?\d+)?)$/;
const ODS_CALC_LOCAL_RANGE_RE =
	/^\.(\$?[A-Za-z]{1,3}\$?\d+(?::\.?\$?[A-Za-z]{1,3}\$?\d+)?)$/;

function normalizeOdsInternalTarget(body: string): string {
	const localMatch = ODS_CALC_LOCAL_RANGE_RE.exec(body);
	if (localMatch) {
		const range = (localMatch[1] ?? "").replace(/:\./, ":");
		if (range) return `#${range}`;
	}
	const sheetMatch = ODS_CALC_SHEET_RANGE_RE.exec(body);
	if (!sheetMatch) return `#${body}`;
	const quotedSheet = sheetMatch[1];
	const plainSheet = sheetMatch[2];
	const range = (sheetMatch[3] ?? "").replace(/:\./, ":");
	const sheetPart = quotedSheet !== undefined ? `'${quotedSheet}'` : (plainSheet ?? "").trim();
	if (!sheetPart || !range) return `#${body}`;
	return `#${sheetPart}!${range}`;
}

function parseSafeOdsHyperlink(
	rawHref: string | null | undefined,
	rawTitle?: string | null
): CellHyperlink | undefined {
	if (!rawHref) return undefined;
	const target = rawHref.trim();
	if (!target || hasAsciiControlChar(target)) return undefined;
	const tooltip = rawTitle?.trim() || undefined;

	if (target.startsWith("#")) {
		const body = target.slice(1).trim();
		if (!body) return undefined;
		const normalized = normalizeOdsInternalTarget(body);
		return tooltip ? { target: normalized, tooltip, internal: true } : { target: normalized, internal: true };
	}

	if (!SAFE_EXTERNAL_SCHEME_RE.test(target)) return undefined;
	try {
		const proto = new URL(target).protocol.toLowerCase();
		if (proto !== "http:" && proto !== "https:" && proto !== "mailto:") return undefined;
	} catch {
		return undefined;
	}
	return tooltip ? { target, tooltip, internal: false } : { target, internal: false };
}

function normalizeOdsFormula(raw: string | null | undefined): string | undefined {
	if (!raw) return undefined;
	const trimmed = raw.trim();
	if (!trimmed) return undefined;
	const stripped = trimmed
		.replace(/^(?:of|oooc|msoxl):=?/i, "")
		.replace(/^=+/, "");
	if (!stripped) return undefined;
	return `=${stripped}`;
}

function parseOdsColorOrClear(raw: string | null | undefined): string | null | undefined {
	if (raw === null || raw === undefined) return undefined;
	const trimmed = raw.trim();
	if (!trimmed) return undefined;
	const lower = trimmed.toLowerCase();
	if (lower === "transparent" || lower === "none") return null;
	return normalizeOdfColor(trimmed);
}

function parseOdsBorderEdge(raw: string | null | undefined): CellBorderEdge | null | undefined {
	if (raw === null || raw === undefined) return undefined;
	const trimmed = raw.trim();
	if (!trimmed) return undefined;
	const lower = trimmed.toLowerCase();
	if (lower === "none" || lower === "hidden") return null;

	const tokens = trimmed.split(/\s+/);
	let color: string | undefined;
	let styleKeyword: string | undefined;
	let widthKeyword: "thin" | "medium" | "thick" | undefined;
	let widthPx: number | undefined;

	for (const tok of tokens) {
		const tokLower = tok.toLowerCase();
		if (tokLower === "none" || tokLower === "hidden") return null;
		const parsedColor = normalizeOdfColor(tok);
		if (parsedColor) {
			color = parsedColor;
			continue;
		}
		if (tokLower === "thin" || tokLower === "medium" || tokLower === "thick") {
			widthKeyword = tokLower;
			continue;
		}
		if (
			tokLower === "solid" ||
			tokLower === "dashed" ||
			tokLower === "dotted" ||
			tokLower === "double" ||
			tokLower === "groove" ||
			tokLower === "ridge" ||
			tokLower === "inset" ||
			tokLower === "outset" ||
			tokLower === "dash-dot" ||
			tokLower === "dash-dot-dot" ||
			tokLower === "fine-dashed"
		) {
			styleKeyword = tokLower;
			continue;
		}
		const px = parseOdfLengthToPx(tok);
		if (px !== undefined) {
			widthPx = px;
		}
	}

	if (widthPx !== undefined && widthPx <= 0) return null;

	let style: CellBorderStyle;
	if (
		styleKeyword === "dashed" ||
		styleKeyword === "dash-dot" ||
		styleKeyword === "dash-dot-dot" ||
		styleKeyword === "fine-dashed"
	) {
		style = "dashed";
	} else if (styleKeyword === "dotted") {
		style = "dotted";
	} else if (styleKeyword === "double") {
		style = "double";
	} else if (widthKeyword) {
		style = widthKeyword;
	} else if (widthPx !== undefined) {
		style = widthPx >= 3 ? "thick" : widthPx >= 1.75 ? "medium" : "thin";
	} else if (styleKeyword) {
		style = "thin";
	} else {
		return undefined;
	}

	return color ? { style, color } : { style };
}

function parseOdsTextAlign(raw: string | null | undefined): "left" | "center" | "right" | undefined {
	if (!raw) return undefined;
	switch (raw.trim().toLowerCase()) {
		case "left":
		case "start":
		case "justify":
			return "left";
		case "center":
			return "center";
		case "right":
		case "end":
			return "right";
		default:
			return undefined;
	}
}

function parseOdsVerticalAlign(raw: string | null | undefined): "top" | "middle" | "bottom" | undefined {
	if (!raw) return undefined;
	switch (raw.trim().toLowerCase()) {
		case "top":
			return "top";
		case "middle":
		case "center":
			return "middle";
		case "bottom":
			return "bottom";
		default:
			return undefined;
	}
}

function parseOdsFontWeight(raw: string | null | undefined): boolean | undefined {
	if (!raw) return undefined;
	const lower = raw.trim().toLowerCase();
	if (lower === "bold" || lower === "bolder") return true;
	if (lower === "normal" || lower === "lighter") return false;
	const weight = Number.parseInt(lower, 10);
	if (Number.isFinite(weight)) return weight >= 600;
	return undefined;
}

function parseOdsFontStyle(raw: string | null | undefined): boolean | undefined {
	if (!raw) return undefined;
	const lower = raw.trim().toLowerCase();
	if (lower === "italic" || lower === "oblique") return true;
	if (lower === "normal") return false;
	return undefined;
}

function parseOdsLineDecoration(raw: string | null | undefined): boolean | undefined {
	if (!raw) return undefined;
	const lower = raw.trim().toLowerCase();
	if (!lower) return undefined;
	return lower !== "none";
}

function parseRawCellStyleElement(styleEl: Element, parentName: string | undefined): RawOdsCellStyle {
	const raw: RawOdsCellStyle = parentName ? { parentName } : {};

	const cellProps = findDirectChild(styleEl, "table-cell-properties");
	if (cellProps) {
		const bgColor = parseOdsColorOrClear(getAttrByLocalName(cellProps, "background-color"));
		if (bgColor !== undefined) raw.bgColor = bgColor;

		const valign = parseOdsVerticalAlign(getAttrByLocalName(cellProps, "vertical-align"));
		if (valign !== undefined) raw.valign = valign;

		const wrapOption = getAttrByLocalName(cellProps, "wrap-option")?.trim().toLowerCase();
		if (wrapOption === "wrap") raw.wrapText = true;
		else if (wrapOption === "no-wrap") raw.wrapText = false;

		const borderAll = parseOdsBorderEdge(getAttrByLocalName(cellProps, "border"));
		const borderTop = parseOdsBorderEdge(getAttrByLocalName(cellProps, "border-top"));
		const borderRight = parseOdsBorderEdge(getAttrByLocalName(cellProps, "border-right"));
		const borderBottom = parseOdsBorderEdge(getAttrByLocalName(cellProps, "border-bottom"));
		const borderLeft = parseOdsBorderEdge(getAttrByLocalName(cellProps, "border-left"));

		const top = borderTop !== undefined ? borderTop : borderAll;
		const right = borderRight !== undefined ? borderRight : borderAll;
		const bottom = borderBottom !== undefined ? borderBottom : borderAll;
		const left = borderLeft !== undefined ? borderLeft : borderAll;
		if (top !== undefined || right !== undefined || bottom !== undefined || left !== undefined) {
			const borders: RawOdsBorders = {};
			if (top !== undefined) borders.top = top;
			if (right !== undefined) borders.right = right;
			if (bottom !== undefined) borders.bottom = bottom;
			if (left !== undefined) borders.left = left;
			raw.borders = borders;
		}
	}

	const textProps = findDirectChild(styleEl, "text-properties");
	if (textProps) {
		const bold = parseOdsFontWeight(getAttrByLocalName(textProps, "font-weight"));
		if (bold !== undefined) raw.bold = bold;

		const italic = parseOdsFontStyle(getAttrByLocalName(textProps, "font-style"));
		if (italic !== undefined) raw.italic = italic;

		const underline = parseOdsLineDecoration(
			getAttrByLocalName(textProps, "text-underline-style") ??
				getAttrByLocalName(textProps, "text-underline-type")
		);
		if (underline !== undefined) raw.underline = underline;

		const strike = parseOdsLineDecoration(
			getAttrByLocalName(textProps, "text-line-through-style") ??
				getAttrByLocalName(textProps, "text-line-through-type")
		);
		if (strike !== undefined) raw.strike = strike;

		const textColor = parseOdsColorOrClear(getAttrByLocalName(textProps, "color"));
		if (textColor !== undefined) raw.textColor = textColor;
	}

	const paraProps = findDirectChild(styleEl, "paragraph-properties");
	if (paraProps) {
		const align = parseOdsTextAlign(getAttrByLocalName(paraProps, "text-align"));
		if (align !== undefined) raw.align = align;
	}

	return raw;
}

function mergeRawCellStyles(parent: RawOdsCellStyle, child: RawOdsCellStyle): RawOdsCellStyle {
	const merged: RawOdsCellStyle = { ...parent };
	if (child.bold !== undefined) merged.bold = child.bold;
	if (child.italic !== undefined) merged.italic = child.italic;
	if (child.underline !== undefined) merged.underline = child.underline;
	if (child.strike !== undefined) merged.strike = child.strike;
	if (child.textColor !== undefined) merged.textColor = child.textColor;
	if (child.bgColor !== undefined) merged.bgColor = child.bgColor;
	if (child.align !== undefined) merged.align = child.align;
	if (child.valign !== undefined) merged.valign = child.valign;
	if (child.wrapText !== undefined) merged.wrapText = child.wrapText;

	if (parent.borders || child.borders) {
		const borders: RawOdsBorders = parent.borders ? { ...parent.borders } : {};
		if (child.borders) {
			if (child.borders.top !== undefined) borders.top = child.borders.top;
			if (child.borders.right !== undefined) borders.right = child.borders.right;
			if (child.borders.bottom !== undefined) borders.bottom = child.borders.bottom;
			if (child.borders.left !== undefined) borders.left = child.borders.left;
		}
		merged.borders = borders;
	}
	return merged;
}

function finalizeCellStyle(raw: RawOdsCellStyle): CellStyleMeta | undefined {
	const out: CellStyleMeta = {};
	let hasAny = false;

	if (raw.bold) { out.bold = true; hasAny = true; }
	if (raw.italic) { out.italic = true; hasAny = true; }
	if (raw.underline) { out.underline = true; hasAny = true; }
	if (raw.strike) { out.strike = true; hasAny = true; }
	if (raw.textColor) { out.textColor = raw.textColor; hasAny = true; }
	if (raw.bgColor) { out.bgColor = raw.bgColor; hasAny = true; }
	if (raw.align) { out.align = raw.align; hasAny = true; }
	if (raw.valign) { out.valign = raw.valign; hasAny = true; }
	if (raw.wrapText) { out.wrapText = true; hasAny = true; }

	if (raw.borders) {
		const b: CellBorders = {};
		let hasBorder = false;
		if (raw.borders.top) { b.top = raw.borders.top; hasBorder = true; }
		if (raw.borders.right) { b.right = raw.borders.right; hasBorder = true; }
		if (raw.borders.bottom) { b.bottom = raw.borders.bottom; hasBorder = true; }
		if (raw.borders.left) { b.left = raw.borders.left; hasBorder = true; }
		if (hasBorder) {
			out.borders = b;
			hasAny = true;
		}
	}

	return hasAny ? out : undefined;
}

function hasVisualBoxStyle(style: CellStyleMeta | undefined): boolean {
	if (!style) return false;
	return Boolean(
		style.bgColor ||
			(style.borders &&
				(style.borders.top || style.borders.right || style.borders.bottom || style.borders.left))
	);
}

function applyDefaultCellAlign(
	style: CellStyleMeta | undefined,
	cellType: SheetCellData["type"]
): CellStyleMeta | undefined {
	if (style?.align) return style;
	const defaultAlign = cellType === "n" ? "right" : cellType === "b" ? "center" : undefined;
	if (!defaultAlign) return style;
	return style ? { ...style, align: defaultAlign } : { align: defaultAlign };
}

function collectStyleElementsFromDoc(
	doc: Document | null,
	rawCellStyles: Map<string, RawOdsCellStyle>,
	rawColStyles: Map<string, RawOdsLengthStyle>,
	rawRowStyles: Map<string, RawOdsLengthStyle>
): void {
	const root = doc?.documentElement;
	if (!root) return;

	const containers: Element[] = [];
	for (const child of getDirectChildren(root)) {
		const local = getLocalName(child);
		if (local === "styles" || local === "automatic-styles") {
			containers.push(child);
		}
	}

	for (const container of containers) {
		for (const el of getDirectChildren(container)) {
			if (getLocalName(el) !== "style") continue;
			const name = getAttrByLocalName(el, "name")?.trim();
			const family = getAttrByLocalName(el, "family")?.trim().toLowerCase();
			if (!name || !family) continue;
			const parentName = getAttrByLocalName(el, "parent-style-name")?.trim() || undefined;

			if (family === "table-cell") {
				rawCellStyles.set(name, parseRawCellStyleElement(el, parentName));
			} else if (family === "table-column") {
				const colProps = findDirectChild(el, "table-column-properties");
				const px = colProps ? parseOdfLengthToPx(getAttrByLocalName(colProps, "column-width")) : undefined;
				const clampedPx = px !== undefined && px > 0 ? clamp(Math.round(px), MIN_COL_WIDTH_PX, MAX_COL_WIDTH_PX) : undefined;
				rawColStyles.set(name, { parentName, px: clampedPx });
			} else if (family === "table-row") {
				const rowProps = findDirectChild(el, "table-row-properties");
				const rawLen = rowProps
					? (getAttrByLocalName(rowProps, "row-height") ?? getAttrByLocalName(rowProps, "min-row-height"))
					: null;
				const px = parseOdfLengthToPx(rawLen);
				const clampedPx = px !== undefined && px > 0 ? clamp(Math.round(px), MIN_ROW_HEIGHT_PX, MAX_ROW_HEIGHT_PX) : undefined;
				rawRowStyles.set(name, { parentName, px: clampedPx });
			}
		}
	}
}

function buildOdsStyleCatalog(stylesDoc: Document | null, contentDoc: Document): OdsStyleCatalog {
	const rawCellStyles = new Map<string, RawOdsCellStyle>();
	const rawColStyles = new Map<string, RawOdsLengthStyle>();
	const rawRowStyles = new Map<string, RawOdsLengthStyle>();

	collectStyleElementsFromDoc(stylesDoc, rawCellStyles, rawColStyles, rawRowStyles);
	collectStyleElementsFromDoc(contentDoc, rawCellStyles, rawColStyles, rawRowStyles);

	const resolvedRawCellCache = new Map<string, RawOdsCellStyle>();
	const resolvedCellCache = new Map<string, CellStyleMeta | undefined>();
	const resolvedColCache = new Map<string, number | undefined>();
	const resolvedRowCache = new Map<string, number | undefined>();

	const resolveRawCell = (name: string, visiting: Set<string>): RawOdsCellStyle => {
		const cached = resolvedRawCellCache.get(name);
		if (cached) return cached;
		if (visiting.has(name)) return {};

		const entry = rawCellStyles.get(name);
		if (!entry) return {};

		visiting.add(name);
		const parent =
			entry.parentName && entry.parentName !== name
				? resolveRawCell(entry.parentName, visiting)
				: undefined;
		visiting.delete(name);

		const merged = parent ? mergeRawCellStyles(parent, entry) : entry;
		resolvedRawCellCache.set(name, merged);
		return merged;
	};

	const resolveLength = (
		name: string,
		rawMap: Map<string, RawOdsLengthStyle>,
		cache: Map<string, number | undefined>,
		visiting: Set<string>
	): number | undefined => {
		if (cache.has(name)) return cache.get(name);
		if (visiting.has(name)) return undefined;

		const entry = rawMap.get(name);
		if (!entry) {
			cache.set(name, undefined);
			return undefined;
		}
		if (entry.px !== undefined) {
			cache.set(name, entry.px);
			return entry.px;
		}

		visiting.add(name);
		const inherited =
			entry.parentName && entry.parentName !== name
				? resolveLength(entry.parentName, rawMap, cache, visiting)
				: undefined;
		visiting.delete(name);

		cache.set(name, inherited);
		return inherited;
	};

	return {
		resolveCellStyle(name: string | null | undefined): CellStyleMeta | undefined {
			const key = name?.trim();
			if (!key) return undefined;
			if (resolvedCellCache.has(key)) return resolvedCellCache.get(key);
			const finalized = finalizeCellStyle(resolveRawCell(key, new Set<string>()));
			resolvedCellCache.set(key, finalized);
			return finalized;
		},
		resolveColWidth(name: string | null | undefined): number | undefined {
			const key = name?.trim();
			if (!key) return undefined;
			return resolveLength(key, rawColStyles, resolvedColCache, new Set<string>());
		},
		resolveRowHeight(name: string | null | undefined): number | undefined {
			const key = name?.trim();
			if (!key) return undefined;
			return resolveLength(key, rawRowStyles, resolvedRowCache, new Set<string>());
		},
	};
}

function findFirstHyperlinkInElement(el: Element): CellHyperlink | undefined {
	const local = getLocalName(el);
	if (local === "annotation" || local === "note-body") return undefined;
	if (local === "a") {
		const link = parseSafeOdsHyperlink(
			getAttrByLocalName(el, "href"),
			getAttrByLocalName(el, "title")
		);
		if (link) return link;
	}
	for (let i = 0; i < el.childNodes.length; i += 1) {
		const child = el.childNodes[i];
		if (!child || child.nodeType !== 1) continue;
		const nested = findFirstHyperlinkInElement(child as Element);
		if (nested) return nested;
	}
	return undefined;
}

function collectFrameImage(
	frameEl: Element,
	pkg: OpenedOdfPackage,
	images: SheetImageAsset[],
	seenPaths: Set<string>
): void {
	const imageEl = findDirectChild(frameEl, "image");
	if (!imageEl) return;
	const href = getAttrByLocalName(imageEl, "href");
	const resolved = pkg.resolveInternalHref(href);
	if (!resolved) return;
	const lower = resolved.toLowerCase();
	if (seenPaths.has(lower)) return;
	const rawBytes = pkg.getBytes(resolved);
	if (!rawBytes) return;

	seenPaths.add(lower);
	const sanitized = sanitizeOdfImageAsset(resolved, rawBytes, pkg.sanitizationReport);
	const frameName = getAttrByLocalName(frameEl, "name")?.trim();
	const baseName = resolved.split("/").pop() ?? `image-${images.length + 1}.${sanitized.ext}`;
	images.push({
		id: `img-${images.length + 1}`,
		name: frameName || baseName,
		mimeType: sanitized.mimeType,
		bytes: sanitized.bytes,
	});
}

function collectFramesFromSubtree(
	el: Element,
	pkg: OpenedOdfPackage,
	images: SheetImageAsset[],
	seenPaths: Set<string>
): void {
	const local = getLocalName(el);
	if (local === "annotation" || local === "note-body") return;
	if (local === "frame") {
		collectFrameImage(el, pkg, images, seenPaths);
		return;
	}
	for (let i = 0; i < el.childNodes.length; i += 1) {
		const child = el.childNodes[i];
		if (!child || child.nodeType !== 1) continue;
		collectFramesFromSubtree(child as Element, pkg, images, seenPaths);
	}
}

function walkTableColumns(
	parentEl: Element,
	styles: OdsStyleCatalog,
	colSpecs: OdsColumnSpec[],
	depth = 0
): void {
	if (depth > MAX_GROUP_DEPTH || colSpecs.length >= MAX_COL_STYLE_SLOTS) return;
	for (const child of getDirectChildren(parentEl)) {
		if (colSpecs.length >= MAX_COL_STYLE_SLOTS) return;
		const local = getLocalName(child);
		if (local === "table-column") {
			const repeat = parsePositiveInt(getAttrByLocalName(child, "number-columns-repeated"), 1);
			const visibility = getAttrByLocalName(child, "visibility")?.trim().toLowerCase();
			const isHidden = visibility === "collapse" || visibility === "filter";
			const styleWidth = styles.resolveColWidth(getAttrByLocalName(child, "style-name"));
			const width = isHidden ? 0 : (styleWidth ?? DEFAULT_COL_WIDTH_PX);
			const defaultCellStyle = styles.resolveCellStyle(getAttrByLocalName(child, "default-cell-style-name"));
			const spec: OdsColumnSpec = defaultCellStyle ? { width, defaultCellStyle } : { width };
			const count = Math.min(repeat, MAX_COL_STYLE_SLOTS - colSpecs.length);
			for (let i = 0; i < count; i += 1) {
				colSpecs.push(spec);
			}
		} else if (
			local === "table-header-columns" ||
			local === "table-column-group" ||
			local === "table-columns"
		) {
			walkTableColumns(child, styles, colSpecs, depth + 1);
		}
	}
}

function parseCellContent(
	cellEl: Element,
	pkg: OpenedOdfPackage,
	images: SheetImageAsset[],
	seenImagePaths: Set<string>
): SheetCellData | null {
	const paragraphs: string[] = [];
	let hyperlink: CellHyperlink | undefined;

	for (const child of getDirectChildren(cellEl)) {
		const local = getLocalName(child);
		if (local === "p" || local === "h") {
			paragraphs.push(extractOdfInlineText(child));
			if (!hyperlink) hyperlink = findFirstHyperlinkInElement(child);
			collectFramesFromSubtree(child, pkg, images, seenImagePaths);
		} else if (local === "frame") {
			collectFrameImage(child, pkg, images, seenImagePaths);
		} else if (local === "list") {
			for (const item of getDirectChildren(child)) {
				if (getLocalName(item) !== "list-item") continue;
				for (const sub of getDirectChildren(item)) {
					const subLocal = getLocalName(sub);
					if (subLocal === "p" || subLocal === "h") {
						paragraphs.push(extractOdfInlineText(sub));
						if (!hyperlink) hyperlink = findFirstHyperlinkInElement(sub);
					}
				}
			}
		}
	}

	const paragraphText = paragraphs.join("\n");
	const formula = normalizeOdsFormula(getAttrByLocalName(cellEl, "formula"));
	const valueType = (getAttrByLocalName(cellEl, "value-type") ?? "").trim().toLowerCase();

	if (valueType === "float" || valueType === "currency" || valueType === "percentage") {
		const valAttr = getAttrByLocalName(cellEl, "value");
		const num = valAttr !== null ? Number.parseFloat(valAttr.trim()) : Number.NaN;
		if (Number.isFinite(num)) {
			const text = paragraphText.length > 0 ? paragraphText : String(num);
			return {
				raw: num,
				text,
				type: "n",
				formula,
				hyperlink,
			};
		}
	}

	if (valueType === "boolean") {
		const boolAttr = getAttrByLocalName(cellEl, "boolean-value");
		if (boolAttr !== null || paragraphText.length > 0) {
			const rawBool =
				boolAttr !== null
					? boolAttr.trim().toLowerCase() === "true"
					: paragraphText.trim().toLowerCase() === "true";
			const text = paragraphText.length > 0 ? paragraphText : rawBool ? "TRUE" : "FALSE";
			return {
				raw: rawBool,
				text,
				type: "b",
				formula,
				hyperlink,
			};
		}
	}

	if (valueType === "date") {
		const dateAttr = getAttrByLocalName(cellEl, "date-value")?.trim() ?? "";
		const text = paragraphText.length > 0 ? paragraphText : dateAttr;
		if (text.length > 0 || dateAttr.length > 0) {
			const parsedDate = dateAttr ? new Date(dateAttr) : null;
			const raw: Date | string =
				parsedDate && !Number.isNaN(parsedDate.getTime()) ? parsedDate : dateAttr || text;
			return {
				raw,
				text,
				type: "d",
				formula,
				hyperlink,
			};
		}
	}

	if (valueType === "time") {
		const timeAttr = getAttrByLocalName(cellEl, "time-value")?.trim() ?? "";
		const text = paragraphText.length > 0 ? paragraphText : timeAttr;
		if (text.length > 0) {
			return {
				raw: text,
				text,
				type: "s",
				formula,
				hyperlink,
			};
		}
	}

	const strAttr = getAttrByLocalName(cellEl, "string-value") ?? "";
	const text = paragraphText.length > 0 ? paragraphText : strAttr;
	if (text.length > 0 || formula || hyperlink) {
		return {
			raw: text,
			text,
			type: text.length > 0 ? "s" : "z",
			formula,
			hyperlink,
		};
	}

	return null;
}

function parseOdsTable(
	tableEl: Element,
	sheetIndex: number,
	styles: OdsStyleCatalog,
	pkg: OpenedOdfPackage
): ParsedSheetModel {
	const name = getAttrByLocalName(tableEl, "name")?.trim() || `Sheet ${sheetIndex + 1}`;
	const colSpecs: OdsColumnSpec[] = [];
	walkTableColumns(tableEl, styles, colSpecs);

	const cells = new Map<string, SheetCellData>();
	const merges: CellRange[] = [];
	const rowHeightMap = new Map<number, number>();
	const images: SheetImageAsset[] = [];
	const seenImagePaths = new Set<string>();

	for (const child of getDirectChildren(tableEl)) {
		if (getLocalName(child) === "shapes") {
			collectFramesFromSubtree(child, pkg, images, seenImagePaths);
		}
	}

	let currentRow = 0;
	let lastNonEmptyRow = -1;
	let lastNonEmptyCol = -1;

	const processRowElement = (rowEl: Element): void => {
		if (currentRow >= MAX_SHEET_ROWS) return;

		const rowRepeat = parsePositiveInt(getAttrByLocalName(rowEl, "number-rows-repeated"), 1);
		const rowVisibility = getAttrByLocalName(rowEl, "visibility")?.trim().toLowerCase();
		const isRowHidden = rowVisibility === "collapse" || rowVisibility === "filter";
		const resolvedHeight = isRowHidden
			? 0
			: styles.resolveRowHeight(getAttrByLocalName(rowEl, "style-name"));
		const rowDefaultStyleName = getAttrByLocalName(rowEl, "default-cell-style-name")?.trim() || null;
		const rowDefaultStyle = rowDefaultStyleName ? styles.resolveCellStyle(rowDefaultStyleName) : undefined;

		const rowEntries: ParsedRowCellEntry[] = [];
		const rowMerges: ParsedRowMergeEntry[] = [];
		let col = 0;

		for (const cellEl of getDirectChildren(rowEl)) {
			const local = getLocalName(cellEl);
			if (local === "covered-table-cell") {
				const covRepeat = parsePositiveInt(getAttrByLocalName(cellEl, "number-columns-repeated"), 1);
				col += covRepeat;
				continue;
			}
			if (local !== "table-cell") continue;

			const colRepeat = parsePositiveInt(getAttrByLocalName(cellEl, "number-columns-repeated"), 1);
			if (col >= MAX_SHEET_COLS) {
				col += colRepeat;
				continue;
			}

			const colSpan = parsePositiveInt(getAttrByLocalName(cellEl, "number-columns-spanned"), 1);
			const rowSpan = parsePositiveInt(getAttrByLocalName(cellEl, "number-rows-spanned"), 1);
			const hasMerge = colSpan > 1 || rowSpan > 1;

			const explicitStyleName = getAttrByLocalName(cellEl, "style-name")?.trim() || null;
			const explicitStyle = explicitStyleName ? styles.resolveCellStyle(explicitStyleName) : undefined;
			const parsedContent = parseCellContent(cellEl, pkg, images, seenImagePaths);
			const hasStyledBox =
				!parsedContent &&
				hasVisualBoxStyle(explicitStyle) &&
				colRepeat <= MAX_CELL_COL_REPEAT &&
				rowRepeat <= MAX_CELL_COL_REPEAT;

			if (!parsedContent && !hasStyledBox && !hasMerge) {
				// Empty cell (including LibreOffice 16384 trailing blanks): advance column without allocating.
				col += colRepeat;
				continue;
			}

			const maxCopies = hasMerge ? 1 : Math.min(colRepeat, MAX_CELL_COL_REPEAT, MAX_SHEET_COLS - col);
			for (let dc = 0; dc < maxCopies; dc += 1) {
				const targetCol = col + dc;
				if (targetCol >= MAX_SHEET_COLS) break;

				if (parsedContent) {
					const baseStyle = explicitStyleName
						? explicitStyle
						: rowDefaultStyleName
							? rowDefaultStyle
							: colSpecs[targetCol]?.defaultCellStyle;
					const finalStyle = applyDefaultCellAlign(baseStyle, parsedContent.type);
					const cellData: SheetCellData = finalStyle ? { ...parsedContent, style: finalStyle } : { ...parsedContent };
					rowEntries.push({ col: targetCol, cell: cellData });
				} else if (explicitStyle) {
					rowEntries.push({ col: targetCol, cell: { text: "", type: "z", style: explicitStyle } });
				}

				if (hasMerge) {
					rowMerges.push({ col: targetCol, colSpan, rowSpan });
				}
			}

			col += colRepeat;
		}

		if (rowEntries.length === 0 && rowMerges.length === 0) {
			// Empty row (including LibreOffice 1048576 trailing blank rows): skip without inflating rowCount.
			const skip = Math.min(rowRepeat, MAX_EMPTY_ROW_SKIP, MAX_SHEET_ROWS - currentRow);
			if (resolvedHeight !== undefined && skip <= MAX_CELL_COL_REPEAT) {
				for (let dr = 0; dr < skip; dr += 1) {
					rowHeightMap.set(currentRow + dr, resolvedHeight);
				}
			}
			currentRow += skip;
			return;
		}

		const repeatCount = Math.min(rowRepeat, MAX_SHEET_ROWS - currentRow);
		for (let dr = 0; dr < repeatCount; dr += 1) {
			const targetRow = currentRow + dr;
			if (targetRow >= MAX_SHEET_ROWS) break;

			let rowHadOutput = false;
			for (let i = 0; i < rowEntries.length; i += 1) {
				const entry = rowEntries[i];
				if (!entry) continue;
				if (cells.size < MAX_TOTAL_SHEET_CELLS) {
					cells.set(`${targetRow}:${entry.col}`, dr === 0 ? entry.cell : { ...entry.cell });
					rowHadOutput = true;
					if (entry.col > lastNonEmptyCol) lastNonEmptyCol = entry.col;
				}
			}

			for (let i = 0; i < rowMerges.length; i += 1) {
				const m = rowMerges[i];
				if (!m) continue;
				if (m.rowSpan > 1 && dr > 0) continue;
				const endR = Math.min(targetRow + m.rowSpan - 1, MAX_SHEET_ROWS - 1);
				const endC = Math.min(m.col + m.colSpan - 1, MAX_SHEET_COLS - 1);
				merges.push({ s: { r: targetRow, c: m.col }, e: { r: endR, c: endC } });
				rowHadOutput = true;
				if (endR > lastNonEmptyRow) lastNonEmptyRow = endR;
				if (endC > lastNonEmptyCol) lastNonEmptyCol = endC;
			}

			if (rowHadOutput && targetRow > lastNonEmptyRow) {
				lastNonEmptyRow = targetRow;
			}
			if (resolvedHeight !== undefined) {
				rowHeightMap.set(targetRow, resolvedHeight);
			}
			if (cells.size >= MAX_TOTAL_SHEET_CELLS) break;
		}

		currentRow += repeatCount;
	};

	const walkTableRows = (parentEl: Element, depth = 0): void => {
		if (depth > MAX_GROUP_DEPTH || currentRow >= MAX_SHEET_ROWS) return;
		for (const child of getDirectChildren(parentEl)) {
			if (currentRow >= MAX_SHEET_ROWS) return;
			const local = getLocalName(child);
			if (local === "table-row") {
				processRowElement(child);
			} else if (
				local === "table-header-rows" ||
				local === "table-row-group" ||
				local === "table-rows"
			) {
				walkTableRows(child, depth + 1);
			}
		}
	};

	walkTableRows(tableEl);

	const rowCount = clamp(Math.max(1, lastNonEmptyRow + 1), 1, MAX_SHEET_ROWS);
	const colCount = clamp(Math.max(1, lastNonEmptyCol + 1), 1, MAX_SHEET_COLS);

	const colWidths = new Float64Array(colCount);
	for (let c = 0; c < colCount; c += 1) {
		colWidths[c] = colSpecs[c]?.width ?? DEFAULT_COL_WIDTH_PX;
	}

	const rowHeights = new Float64Array(rowCount);
	for (let r = 0; r < rowCount; r += 1) {
		rowHeights[r] = rowHeightMap.get(r) ?? DEFAULT_ROW_HEIGHT_PX;
	}

	const getCell = (r: number, c: number): SheetCellData | undefined => {
		if (r < 0 || c < 0 || r >= rowCount || c >= colCount) return undefined;
		return cells.get(`${r}:${c}`);
	};

	return {
		name,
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
		images,
		getCell,
	};
}

export function loadOdsWorkbook(input: ArrayBuffer | Uint8Array): ParsedWorkbookModel {
	const pkg = openOdfPackage(input, "ods");
	const styles = buildOdsStyleCatalog(pkg.stylesDoc, pkg.contentDoc);

	const contentRoot = pkg.contentDoc.documentElement;
	const bodyEl = contentRoot ? findDirectChild(contentRoot, "body") : null;
	const spreadsheetEl =
		(bodyEl ? findDirectChild(bodyEl, "spreadsheet") : null) ??
		(contentRoot ? findFirstDescendant(contentRoot, "spreadsheet") : null);

	const tableEls = spreadsheetEl
		? getDirectChildren(spreadsheetEl).filter((el) => getLocalName(el) === "table")
		: [];

	if (tableEls.length === 0) {
		throw new CorruptedDocumentError("No worksheets found in .ods spreadsheet.", "ods");
	}

	const sheets = tableEls.map((tableEl, idx) => parseOdsTable(tableEl, idx, styles, pkg));

	return {
		sheets,
		theme: DEFAULT_OFFICE_THEME_COLORS,
		sanitizationReport: pkg.sanitizationReport,
	};
}
