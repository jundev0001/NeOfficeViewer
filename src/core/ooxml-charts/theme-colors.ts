import { findFirstDescendant, getAttr, getDirectChildren, getLocalName, parseXml } from "./xml-utils";

export type ThemeColorSlot =
	| "dk1" | "lt1" | "dk2" | "lt2"
	| "accent1" | "accent2" | "accent3" | "accent4" | "accent5" | "accent6"
	| "hlink" | "folHlink";

export interface OfficeThemeColors {
	name: string;
	dk1: string; lt1: string; dk2: string; lt2: string;
	accent1: string; accent2: string; accent3: string; accent4: string; accent5: string; accent6: string;
	hlink: string; folHlink: string;
}

export interface DrawingColorTransforms {
	lumMod?: number; lumOff?: number; tint?: number; shade?: number;
	satMod?: number; satOff?: number; alpha?: number;
}

export interface ColorTransformStep {
	kind: "lumMod" | "lumOff" | "tint" | "shade" | "satMod" | "satOff" | "alpha";
	value: number;
}

export interface ResolvedColor { hex: string; css: string; alpha: number; r: number; g: number; b: number; }

export const DEFAULT_OFFICE_THEME_COLORS: Readonly<OfficeThemeColors> = {
	name: "Office",
	dk1: "#000000", lt1: "#ffffff", dk2: "#44546a", lt2: "#e7e6e6",
	accent1: "#4472c4", accent2: "#ed7d31", accent3: "#a5a5a5",
	accent4: "#ffc000", accent5: "#5b9bd5", accent6: "#70ad47",
	hlink: "#0563c1", folHlink: "#954f72",
};

const nullMap = <T>(entries: Record<string, T>): Readonly<Record<string, T>> =>
	Object.assign(Object.create(null) as Record<string, T>, entries);

const SYSTEM_COLORS: Readonly<Record<string, string>> = nullMap({
	windowtext: "#000000", window: "#ffffff", windowframe: "#646464", btntext: "#000000",
	btnface: "#f0f0f0", graytext: "#6d6d6d", highlight: "#0078d7", highlighttext: "#ffffff", captiontext: "#000000",
});

const PRESET_COLORS: Readonly<Record<string, string>> = nullMap({
	black: "#000000", white: "#ffffff", red: "#ff0000", green: "#008000", blue: "#0000ff",
	yellow: "#ffff00", cyan: "#00ffff", magenta: "#ff00ff", gray: "#808080", grey: "#808080",
	ltgray: "#d3d3d3", dkgray: "#a9a9a9", silver: "#c0c0c0", navy: "#000080", teal: "#008080",
	maroon: "#800000", purple: "#800080", olive: "#808000", orange: "#ffa500", dkblue: "#00008b",
	ltblue: "#add8e6", dkgreen: "#006400", ltgreen: "#90ee90", dkred: "#8b0000", medblue: "#0000cd",
	steelblue: "#4682b4", cornflowerblue: "#6495ed", slategray: "#708090", transparent: "#ffffff",
});

const SCHEME_ALIAS: Readonly<Record<string, ThemeColorSlot>> = nullMap({
	dk1: "dk1", lt1: "lt1", dk2: "dk2", lt2: "lt2", tx1: "dk1", bg1: "lt1", tx2: "dk2", bg2: "lt2",
	accent1: "accent1", accent2: "accent2", accent3: "accent3", accent4: "accent4", accent5: "accent5", accent6: "accent6",
	hlink: "hlink", folhlink: "folHlink",
});

const THEME_SLOTS: readonly ThemeColorSlot[] = [
	"dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink",
];
const COLOR_TAGS = new Set(["srgbClr", "schemeClr", "sysClr", "prstClr"]);
const TRANSFORM_KINDS: readonly ColorTransformStep["kind"][] = [
	"satMod", "satOff", "lumMod", "lumOff", "tint", "shade", "alpha",
];

const clampByte = (v: number): number => Math.max(0, Math.min(255, Math.round(v)));
const clamp01 = (v: number): number => Math.max(0, Math.min(1, v));

export function normalizeHexColor(raw: string): string | null {
	const cleaned = raw.trim().replace(/^#/, "");
	if (/^[0-9a-fA-F]{6}$/.test(cleaned)) return `#${cleaned.toLowerCase()}`;
	if (/^[0-9a-fA-F]{3}$/.test(cleaned)) {
		return `#${cleaned.split("").map((c) => c + c).join("").toLowerCase()}`;
	}
	return null;
}

export function hexToRgb(hex: string): { r: number; g: number; b: number } {
	const n = Number.parseInt((normalizeHexColor(hex) ?? "#000000").slice(1), 16);
	return { r: (n >>> 16) & 0xff, g: (n >>> 8) & 0xff, b: n & 0xff };
}

export function rgbToHex(r: number, g: number, b: number): string {
	return `#${[r, g, b].map((v) => clampByte(v).toString(16).padStart(2, "0")).join("")}`;
}

export function rgbToHsl(rByte: number, gByte: number, bByte: number): { h: number; s: number; l: number } {
	const r = clampByte(rByte) / 255, g = clampByte(gByte) / 255, b = clampByte(bByte) / 255;
	const max = Math.max(r, g, b), min = Math.min(r, g, b), l = (max + min) / 2, d = max - min;
	if (d === 0) return { h: 0, s: 0, l };
	const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
	const h = (max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4) / 6;
	return { h, s, l };
}

function hueChan(p: number, q: number, tIn: number): number {
	const t = tIn < 0 ? tIn + 1 : tIn > 1 ? tIn - 1 : tIn;
	if (t < 1 / 6) return p + (q - p) * 6 * t;
	if (t < 1 / 2) return q;
	return t < 2 / 3 ? p + (q - p) * (2 / 3 - t) * 6 : p;
}

export function hslToRgb(h: number, s: number, l: number): { r: number; g: number; b: number } {
	const sat = clamp01(s), light = clamp01(l), hue = ((h % 1) + 1) % 1;
	if (sat === 0) { const g = clampByte(light * 255); return { r: g, g, b: g }; }
	const q = light < 0.5 ? light * (1 + sat) : light + sat - light * sat;
	const p = 2 * light - q;
	return {
		r: clampByte(hueChan(p, q, hue + 1 / 3) * 255),
		g: clampByte(hueChan(p, q, hue) * 255),
		b: clampByte(hueChan(p, q, hue - 1 / 3) * 255),
	};
}

export function parseOoxmlPercentage(raw: string | null): number | null {
	const t = raw?.trim();
	if (!t) return null;
	if (t.endsWith("%")) {
		const n = Number.parseFloat(t.slice(0, -1));
		return Number.isFinite(n) ? n / 100 : null;
	}
	const n = Number.parseFloat(t);
	return Number.isFinite(n) ? n / 100000 : null;
}

export function applyColorTransformSteps(hexColor: string, steps: readonly ColorTransformStep[]): ResolvedColor {
	let { r, g, b } = hexToRgb(hexColor);
	let alpha = 1;
	for (const { kind, value } of steps) {
		if (kind === "alpha") {
			alpha = clamp01(value);
		} else if (kind === "tint" || kind === "shade") {
			const f = clamp01(value);
			const add = kind === "tint" ? 255 * (1 - f) : 0;
			r = clampByte(r * f + add);
			g = clampByte(g * f + add);
			b = clampByte(b * f + add);
		} else {
			const hsl = rgbToHsl(r, g, b);
			const s = kind === "satMod" ? clamp01(hsl.s * value) : kind === "satOff" ? clamp01(hsl.s + value) : hsl.s;
			const l = kind === "lumMod" ? clamp01(hsl.l * value) : kind === "lumOff" ? clamp01(hsl.l + value) : hsl.l;
			({ r, g, b } = hslToRgb(hsl.h, s, l));
		}
	}
	const hex = rgbToHex(r, g, b);
	const css = alpha < 0.999 ? `rgba(${r}, ${g}, ${b}, ${Math.round(alpha * 1000) / 1000})` : hex;
	return { hex, css, alpha, r, g, b };
}

export function applyColorTransforms(hexColor: string, transforms: DrawingColorTransforms): ResolvedColor {
	const steps: ColorTransformStep[] = [];
	for (const kind of TRANSFORM_KINDS) {
		const v = transforms[kind];
		if (v !== undefined) steps.push({ kind, value: Math.abs(v) > 2 ? v / 100000 : v });
	}
	return applyColorTransformSteps(hexColor, steps);
}

export function resolveSchemeColorHex(
	schemeKey: string,
	theme: OfficeThemeColors,
	phClrFallback?: string
): string | null {
	const norm = schemeKey.trim().toLowerCase();
	if (norm === "phclr") return normalizeHexColor(phClrFallback ?? theme.accent1) ?? theme.accent1;
	const mapped = SCHEME_ALIAS[norm];
	return mapped ? theme[mapped] : null;
}

function resolveColorNodeHex(node: Element, theme: OfficeThemeColors, phClr?: string): string | null {
	const kind = getLocalName(node);
	if (kind === "srgbClr") { const v = getAttr(node, "val"); return v ? normalizeHexColor(v) : null; }
	if (kind === "schemeClr") { const v = getAttr(node, "val"); return v ? resolveSchemeColorHex(v, theme, phClr) : null; }
	if (kind === "sysClr") {
		const last = getAttr(node, "lastClr");
		return (last ? normalizeHexColor(last) : null) ?? SYSTEM_COLORS[getAttr(node, "val")?.toLowerCase() ?? ""] ?? null;
	}
	if (kind === "prstClr") return PRESET_COLORS[getAttr(node, "val")?.toLowerCase() ?? ""] ?? null;
	return null;
}

export function parseThemeColors(themeXml: string | Document | null | undefined): OfficeThemeColors {
	const result: OfficeThemeColors = { ...DEFAULT_OFFICE_THEME_COLORS };
	if (!themeXml) return result;
	const doc = typeof themeXml === "string" ? parseXml(themeXml) : themeXml;
	if (!doc?.documentElement) return result;
	const clrScheme = getLocalName(doc.documentElement) === "clrScheme"
		? doc.documentElement
		: findFirstDescendant(doc.documentElement, "clrScheme");
	if (!clrScheme) return result;
	const name = getAttr(clrScheme, "name");
	if (name) result.name = name;
	for (const slot of THEME_SLOTS) {
		const slotEl = getDirectChildren(clrScheme, slot)[0];
		if (!slotEl) continue;
		for (const child of getDirectChildren(slotEl)) {
			const hex = resolveColorNodeHex(child, result);
			if (hex) { result[slot] = hex; break; }
		}
	}
	return result;
}

export function resolveDrawingColorElement(
	el: Element | null | undefined,
	theme: OfficeThemeColors = DEFAULT_OFFICE_THEME_COLORS,
	phClrFallback?: string
): ResolvedColor | null {
	if (!el) return null;
	const colorNode = COLOR_TAGS.has(getLocalName(el))
		? el
		: getDirectChildren(el).find((c) => COLOR_TAGS.has(getLocalName(c))) ?? null;
	if (!colorNode) return null;
	const baseHex = resolveColorNodeHex(colorNode, theme, phClrFallback);
	if (!baseHex) return null;
	const steps: ColorTransformStep[] = [];
	for (const child of getDirectChildren(colorNode)) {
		const name = getLocalName(child) as ColorTransformStep["kind"];
		if (!TRANSFORM_KINDS.includes(name)) continue;
		const parsed = parseOoxmlPercentage(getAttr(child, "val"));
		if (parsed !== null) steps.push({ kind: name, value: parsed });
	}
	return applyColorTransformSteps(baseHex, steps);
}

export function getChartColorPalette(theme: OfficeThemeColors = DEFAULT_OFFICE_THEME_COLORS): string[] {
	const base = [theme.accent1, theme.accent2, theme.accent3, theme.accent4, theme.accent5, theme.accent6];
	return [
		...base,
		...base.map((h) => applyColorTransforms(h, { lumMod: 75000 }).hex),
		...base.map((h) => applyColorTransforms(h, { lumMod: 60000, lumOff: 40000 }).hex),
	];
}

export function getContrastTextColor(bgHex: string): string {
	const { r, g, b } = hexToRgb(bgHex);
	return (0.299 * r + 0.587 * g + 0.114 * b) / 255 > 0.58 ? "#1f2937" : "#ffffff";
}
