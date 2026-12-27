import {
	DEFAULT_OFFICE_THEME_COLORS,
	hexToRgb,
	hslToRgb,
	rgbToHex,
	rgbToHsl,
	type OfficeThemeColors,
	type ThemeColorSlot,
} from "../../core/ooxml-charts";
import { clamp, utf8Decoder } from "../../utils/dom";
import { findDirectChild, getDirectChildren, parseXmlDoc } from "../../utils/ooxml-helpers";
import type { CellBorderEdge, CellBorders, CellBorderStyle, CellStyleMeta } from "./excel-utils";

const MAX_SCAN_SHEET_BYTES = 8 * 1024 * 1024;
const MAX_SCANNED_STYLE_ENTRIES = 200_000;

/**
 * OOXML SpreadsheetML theme index mapping (ECMA-376 Part 1, 18.8.3).
 * Note: indices 0/1 and 2/3 are swapped relative to DrawingML's dk1/lt1 order.
 */
const THEME_INDEX_TO_SLOT: readonly ThemeColorSlot[] = [
	"lt1",
	"dk1",
	"lt2",
	"dk2",
	"accent1",
	"accent2",
	"accent3",
	"accent4",
	"accent5",
	"accent6",
	"hlink",
	"folHlink",
];

/** Standard Excel BIFF8 64-color indexed palette (indices 0..63; 64/65 are auto fg/bg). */
const BIFF8_INDEXED_COLORS: readonly string[] = [
	"#000000", "#ffffff", "#ff0000", "#00ff00", "#0000ff", "#ffff00", "#ff00ff", "#00ffff",
	"#000000", "#ffffff", "#ff0000", "#00ff00", "#0000ff", "#ffff00", "#ff00ff", "#00ffff",
	"#800000", "#008000", "#000080", "#808000", "#800080", "#008080", "#c0c0c0", "#808080",
	"#9999ff", "#993366", "#ffffcc", "#ccffff", "#660066", "#ff8080", "#0066cc", "#ccccff",
	"#000080", "#ff00ff", "#ffff00", "#00ffff", "#800080", "#800000", "#008080", "#0000ff",
	"#00ccff", "#ccffff", "#ccffcc", "#ffff99", "#99ccff", "#ff99cc", "#cc99ff", "#ffcc99",
	"#3366ff", "#33cccc", "#99cc00", "#ffcc00", "#ff9900", "#ff6600", "#666699", "#969696",
	"#003366", "#339966", "#003300", "#333300", "#993300", "#993366", "#333399", "#333333",
];

interface ParsedFontMeta {
	bold?: boolean;
	italic?: boolean;
	underline?: boolean;
	strike?: boolean;
	textColor?: string;
}

function normalizeOoxmlHex(raw: string | null | undefined): string | undefined {
	if (!raw) return undefined;
	const cleaned = raw.replace(/^#/, "").trim();
	if (/^[0-9a-fA-F]{6}$/.test(cleaned)) return `#${cleaned.toLowerCase()}`;
	if (/^[0-9a-fA-F]{8}$/.test(cleaned)) return `#${cleaned.slice(2).toLowerCase()}`;
	return undefined;
}

/**
 * Applies the ECMA-376 SpreadsheetML CT_Color HLS tint formula (tint in [-1, 1]):
 * - tint < 0: L' = L * (1 + tint)
 * - tint > 0: L' = L * (1 - tint) + tint
 */
export function applyOoxmlTint(hexColor: string, tint: number): string {
	if (!Number.isFinite(tint) || tint === 0) return hexColor;
	const t = clamp(tint, -1, 1);
	const { r, g, b } = hexToRgb(hexColor);
	const { h, s, l } = rgbToHsl(r, g, b);
	const nextL = t < 0 ? l * (1 + t) : l * (1 - t) + t;
	const out = hslToRgb(h, s, clamp(nextL, 0, 1));
	return rgbToHex(out.r, out.g, out.b);
}

function parseBoolAttr(raw: string | null): boolean {
	if (raw === null) return false;
	const v = raw.trim().toLowerCase();
	return v === "1" || v === "true";
}

function parseOoxmlBoolElement(parent: Element, localName: string): boolean {
	const el = findDirectChild(parent, localName);
	if (!el) return false;
	const val = el.getAttribute("val");
	if (val === null) return true;
	const norm = val.trim().toLowerCase();
	return norm !== "0" && norm !== "false";
}

function parseUnderlineElement(parent: Element): boolean {
	const el = findDirectChild(parent, "u");
	if (!el) return false;
	const val = el.getAttribute("val");
	if (val === null) return true;
	const norm = val.trim().toLowerCase();
	return norm !== "none" && norm !== "0" && norm !== "false";
}

export function resolveOoxmlColor(
	colorEl: Element | null | undefined,
	theme: OfficeThemeColors = DEFAULT_OFFICE_THEME_COLORS,
	indexedPalette: readonly string[] = BIFF8_INDEXED_COLORS
): string | undefined {
	if (!colorEl) return undefined;
	if (parseBoolAttr(colorEl.getAttribute("auto"))) return undefined;

	let baseHex: string | undefined;
	const rgbAttr = colorEl.getAttribute("rgb");
	const themeAttr = colorEl.getAttribute("theme");
	const indexedAttr = colorEl.getAttribute("indexed");

	if (rgbAttr !== null) {
		baseHex = normalizeOoxmlHex(rgbAttr);
	} else if (themeAttr !== null) {
		const idx = Number.parseInt(themeAttr.trim(), 10);
		const slot = Number.isInteger(idx) ? THEME_INDEX_TO_SLOT[idx] : undefined;
		if (slot) baseHex = theme[slot];
	} else if (indexedAttr !== null) {
		const idx = Number.parseInt(indexedAttr.trim(), 10);
		if (Number.isInteger(idx) && idx >= 0 && idx < 64) {
			baseHex = indexedPalette[idx] ?? BIFF8_INDEXED_COLORS[idx];
		}
	}

	if (!baseHex) return undefined;

	const tintAttr = colorEl.getAttribute("tint");
	if (tintAttr !== null) {
		const tint = Number.parseFloat(tintAttr.trim());
		if (Number.isFinite(tint) && tint !== 0) {
			return applyOoxmlTint(baseHex, tint);
		}
	}
	return baseHex;
}

function mapOoxmlBorderStyle(raw: string | null): CellBorderStyle | undefined {
	if (!raw) return undefined;
	switch (raw.trim().toLowerCase()) {
		case "thin":
		case "hair":
			return "thin";
		case "medium":
			return "medium";
		case "thick":
			return "thick";
		case "dashed":
		case "mediumdashed":
		case "dashdot":
		case "mediumdashdot":
		case "dashdotdot":
		case "mediumdashdotdot":
		case "slantdashdot":
			return "dashed";
		case "dotted":
			return "dotted";
		case "double":
			return "double";
		default:
			return undefined;
	}
}

function parseIndexedPaletteOverrides(root: Element): readonly string[] {
	const colorsEl = findDirectChild(root, "colors");
	const indexedEl = colorsEl ? findDirectChild(colorsEl, "indexedColors") : null;
	if (!indexedEl) return BIFF8_INDEXED_COLORS;
	const overrides = [...BIFF8_INDEXED_COLORS];
	const children = getDirectChildren(indexedEl);
	for (let i = 0; i < children.length && i < 64; i += 1) {
		const hex = normalizeOoxmlHex(children[i]?.getAttribute("rgb"));
		if (hex) overrides[i] = hex;
	}
	return overrides;
}

function parseBorderEdge(
	sideEl: Element | null,
	theme: OfficeThemeColors,
	palette: readonly string[]
): CellBorderEdge | undefined {
	if (!sideEl) return undefined;
	const style = mapOoxmlBorderStyle(sideEl.getAttribute("style"));
	if (!style) return undefined;
	const color = resolveOoxmlColor(findDirectChild(sideEl, "color"), theme, palette);
	return color ? { style, color } : { style };
}

function parseHorizontalAlign(raw: string | null): CellStyleMeta["align"] {
	if (!raw) return undefined;
	switch (raw.trim().toLowerCase()) {
		case "left":
			return "left";
		case "center":
		case "centercontinuous":
			return "center";
		case "right":
			return "right";
		default:
			return undefined;
	}
}

function parseVerticalAlign(raw: string | null): CellStyleMeta["valign"] {
	if (!raw) return undefined;
	switch (raw.trim().toLowerCase()) {
		case "top":
			return "top";
		case "center":
		case "middle":
		case "distributed":
		case "justify":
			return "middle";
		case "bottom":
			return "bottom";
		default:
			return undefined;
	}
}

export function hasNonEmptyCellStyle(style: CellStyleMeta | undefined): boolean {
	if (!style) return false;
	return Boolean(
		style.bold ||
			style.italic ||
			style.underline ||
			style.strike ||
			style.textColor ||
			style.bgColor ||
			style.align ||
			style.valign ||
			style.wrapText ||
			(style.borders &&
				(style.borders.top || style.borders.right || style.borders.bottom || style.borders.left))
	);
}

/**
 * Parses `xl/styles.xml` into an array of resolved `CellStyleMeta` entries
 * indexed directly by `<cellXfs>` position (`s="N"`).
 */
export function parseOoxmlStylesXml(
	stylesXml: string | null | undefined,
	theme: OfficeThemeColors = DEFAULT_OFFICE_THEME_COLORS
): CellStyleMeta[] {
	if (!stylesXml || !stylesXml.includes("cellXfs")) return [];
	const doc = parseXmlDoc(stylesXml);
	if (!doc?.documentElement) return [];
	const root = doc.documentElement;
	const palette = parseIndexedPaletteOverrides(root);

	// 1. Parse <fonts>
	const fonts: ParsedFontMeta[] = [];
	const fontsEl = findDirectChild(root, "fonts");
	if (fontsEl) {
		for (const fontEl of getDirectChildren(fontsEl)) {
			const meta: ParsedFontMeta = {};
			if (parseOoxmlBoolElement(fontEl, "b")) meta.bold = true;
			if (parseOoxmlBoolElement(fontEl, "i")) meta.italic = true;
			if (parseUnderlineElement(fontEl)) meta.underline = true;
			if (parseOoxmlBoolElement(fontEl, "strike")) meta.strike = true;
			const textColor = resolveOoxmlColor(findDirectChild(fontEl, "color"), theme, palette);
			if (textColor) meta.textColor = textColor;
			fonts.push(meta);
		}
	}

	// 2. Parse <fills>
	const fills: Array<string | undefined> = [];
	const fillsEl = findDirectChild(root, "fills");
	if (fillsEl) {
		for (const fillEl of getDirectChildren(fillsEl)) {
			const patternFill = findDirectChild(fillEl, "patternFill");
			if (!patternFill) {
				fills.push(undefined);
				continue;
			}
			const patternType = (patternFill.getAttribute("patternType") ?? "").trim().toLowerCase();
			if (!patternType || patternType === "none") {
				fills.push(undefined);
				continue;
			}
			const fg = resolveOoxmlColor(findDirectChild(patternFill, "fgColor"), theme, palette);
			const bg = resolveOoxmlColor(findDirectChild(patternFill, "bgColor"), theme, palette);
			fills.push(patternType === "solid" ? (fg ?? bg) : (bg ?? fg));
		}
	}

	// 3. Parse <borders>
	const bordersList: Array<CellBorders | undefined> = [];
	const bordersEl = findDirectChild(root, "borders");
	if (bordersEl) {
		for (const borderEl of getDirectChildren(bordersEl)) {
			const top = parseBorderEdge(findDirectChild(borderEl, "top"), theme, palette);
			const right = parseBorderEdge(
				findDirectChild(borderEl, "right") ?? findDirectChild(borderEl, "end"),
				theme,
				palette
			);
			const bottom = parseBorderEdge(findDirectChild(borderEl, "bottom"), theme, palette);
			const left = parseBorderEdge(
				findDirectChild(borderEl, "left") ?? findDirectChild(borderEl, "start"),
				theme,
				palette
			);
			if (top || right || bottom || left) {
				const b: CellBorders = {};
				if (top) b.top = top;
				if (right) b.right = right;
				if (bottom) b.bottom = bottom;
				if (left) b.left = left;
				bordersList.push(b);
			} else {
				bordersList.push(undefined);
			}
		}
	}

	// 4. Parse <cellXfs>
	const resolved: CellStyleMeta[] = [];
	const cellXfsEl = findDirectChild(root, "cellXfs");
	if (!cellXfsEl) return resolved;

	for (const xfEl of getDirectChildren(cellXfsEl)) {
		const style: CellStyleMeta = {};
		const fontId = Number.parseInt(xfEl.getAttribute("fontId") ?? "-1", 10);
		if (Number.isInteger(fontId) && fontId >= 0) {
			const font = fonts[fontId];
			if (font) {
				if (font.bold) style.bold = true;
				if (font.italic) style.italic = true;
				if (font.underline) style.underline = true;
				if (font.strike) style.strike = true;
				if (font.textColor) style.textColor = font.textColor;
			}
		}

		const fillId = Number.parseInt(xfEl.getAttribute("fillId") ?? "-1", 10);
		if (Number.isInteger(fillId) && fillId >= 0) {
			const bgColor = fills[fillId];
			if (bgColor) style.bgColor = bgColor;
		}

		const borderId = Number.parseInt(xfEl.getAttribute("borderId") ?? "-1", 10);
		if (Number.isInteger(borderId) && borderId >= 0) {
			const borders = bordersList[borderId];
			if (borders) style.borders = borders;
		}

		const alignEl = findDirectChild(xfEl, "alignment");
		if (alignEl) {
			const hAlign = parseHorizontalAlign(alignEl.getAttribute("horizontal"));
			if (hAlign) style.align = hAlign;
			const vAlign = parseVerticalAlign(alignEl.getAttribute("vertical"));
			if (vAlign) style.valign = vAlign;
			if (parseBoolAttr(alignEl.getAttribute("wrapText"))) style.wrapText = true;
		}

		resolved.push(style);
	}

	return resolved;
}

const SHEET_DATA_OPEN_RE = /<(?:\w+:)?sheetData\b[^>]*>/;
const SHEET_DATA_CLOSE_RE = /<\/(?:\w+:)?sheetData>/g;
const CELL_TAG_PREFIX_RE = /^<(?:\w+:)?c\s/;
const CELL_REF_ATTR_RE = /\br=["']([A-Za-z]{1,3}\d+)["']/;

/**
 * Zero-DOM fast scanner extracting `cellRef -> styleIndex` for cells with explicit `s="N"` (`N > 0`).
 * Immediately returns an empty map when `styles` has no non-empty styled entries or the sheet XML
 * exceeds 8 MB, avoiding DOMParser overhead on massive worksheets.
 */
export function scanWorksheetStyleIndices(
	sheetBytes: Uint8Array,
	styles: readonly CellStyleMeta[]
): Map<string, number> {
	const result = new Map<string, number>();
	if (sheetBytes.byteLength === 0 || sheetBytes.byteLength > MAX_SCAN_SHEET_BYTES || styles.length === 0) {
		return result;
	}

	const nonEmpty = new Uint8Array(styles.length);
	let hasAnyStyled = false;
	for (let i = 0; i < styles.length; i += 1) {
		if (hasNonEmptyCellStyle(styles[i])) {
			nonEmpty[i] = 1;
			hasAnyStyled = true;
		}
	}
	if (!hasAnyStyled) return result;

	const xml = utf8Decoder.decode(sheetBytes);
	let scanStart = 0;
	let scanEnd = xml.length;

	const openMatch = SHEET_DATA_OPEN_RE.exec(xml);
	if (openMatch) {
		if (openMatch[0].endsWith("/>")) return result;
		scanStart = openMatch.index + openMatch[0].length;
		const plainCloseIdx = xml.lastIndexOf("</sheetData>");
		if (plainCloseIdx >= scanStart) {
			scanEnd = plainCloseIdx;
		} else {
			SHEET_DATA_CLOSE_RE.lastIndex = scanStart;
			const closeMatch = SHEET_DATA_CLOSE_RE.exec(xml);
			if (closeMatch) scanEnd = closeMatch.index;
		}
	}

	const styleAttrRe = /\ss=["'](\d+)["']/g;
	styleAttrRe.lastIndex = scanStart;

	const defaultStyled = nonEmpty[0] === 1;
	for (let m = styleAttrRe.exec(xml); m !== null && m.index < scanEnd; m = styleAttrRe.exec(xml)) {
		const styleIdx = Number.parseInt(m[1] ?? "0", 10);
		if (styleIdx < 0 || styleIdx >= nonEmpty.length || (!defaultStyled && nonEmpty[styleIdx] === 0)) continue;

		const tagStart = xml.lastIndexOf("<", m.index);
		if (tagStart < scanStart) continue;
		const tagEnd = xml.indexOf(">", tagStart);
		if (tagEnd < 0 || tagEnd < m.index) continue;

		const openTag = xml.slice(tagStart, tagEnd + 1);
		if (!CELL_TAG_PREFIX_RE.test(openTag)) continue;

		const refMatch = CELL_REF_ATTR_RE.exec(openTag);
		if (!refMatch?.[1]) continue;

		result.set(refMatch[1].toUpperCase(), styleIdx);
		if (result.size >= MAX_SCANNED_STYLE_ENTRIES) break;
	}

	return result;
}
