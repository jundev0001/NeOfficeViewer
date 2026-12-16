import {
	findFirstDescendant,
	getAttr,
	getDirectChildren,
	getLocalName,
	parseXml,
} from "./xml-utils";

export type ThemeColorSlot =
	| "dk1"
	| "lt1"
	| "dk2"
	| "lt2"
	| "accent1"
	| "accent2"
	| "accent3"
	| "accent4"
	| "accent5"
	| "accent6"
	| "hlink"
	| "folHlink";

export interface OfficeThemeColors {
	name: string;
	dk1: string;
	lt1: string;
	dk2: string;
	lt2: string;
	accent1: string;
	accent2: string;
	accent3: string;
	accent4: string;
	accent5: string;
	accent6: string;
	hlink: string;
	folHlink: string;
}

export interface DrawingColorTransforms {
	/** Luminance modulation: ratio (0..2) or OOXML 1/100000th units (e.g. 75000 = 75%). */
	lumMod?: number;
	/** Luminance offset: ratio (-1..1) or OOXML 1/100000th units (e.g. 25000 = +25%). */
	lumOff?: number;
	/** Tint toward white: ratio (0..1) or OOXML 1/100000th units (e.g. 40000 = 40% color + 60% white). */
	tint?: number;
	/** Shade toward black: ratio (0..1) or OOXML 1/100000th units (e.g. 75000 = 75% color + 25% black). */
	shade?: number;
	/** Saturation modulation: ratio (0..2) or OOXML 1/100000th units. */
	satMod?: number;
	/** Saturation offset: ratio (-1..1) or OOXML 1/100000th units. */
	satOff?: number;
	/** Alpha opacity: ratio (0..1) or OOXML 1/100000th units (e.g. 50000 = 0.5). */
	alpha?: number;
}

export interface ColorTransformStep {
	kind: "lumMod" | "lumOff" | "tint" | "shade" | "satMod" | "satOff" | "alpha";
	/** Normalized ratio (e.g. 0.75 for 75000). */
	value: number;
}

export interface ResolvedColor {
	hex: string;
	css: string;
	alpha: number;
	r: number;
	g: number;
	b: number;
}

/**
 * Default Office 2016–365 ("Office") theme palette.
 */
export const DEFAULT_OFFICE_THEME_COLORS: Readonly<OfficeThemeColors> = {
	name: "Office",
	dk1: "#000000",
	lt1: "#ffffff",
	dk2: "#44546a",
	lt2: "#e7e6e6",
	accent1: "#4472c4",
	accent2: "#ed7d31",
	accent3: "#a5a5a5",
	accent4: "#ffc000",
	accent5: "#5b9bd5",
	accent6: "#70ad47",
	hlink: "#0563c1",
	folHlink: "#954f72",
};

const SYSTEM_COLOR_FALLBACKS: Readonly<Record<string, string>> = {
	windowtext: "#000000",
	window: "#ffffff",
	windowframe: "#646464",
	btntext: "#000000",
	btnface: "#f0f0f0",
	graytext: "#6d6d6d",
	highlight: "#0078d7",
	highlighttext: "#ffffff",
	captiontext: "#000000",
};

const PRESET_COLORS: Readonly<Record<string, string>> = {
	black: "#000000",
	white: "#ffffff",
	red: "#ff0000",
	green: "#008000",
	blue: "#0000ff",
	yellow: "#ffff00",
	cyan: "#00ffff",
	magenta: "#ff00ff",
	gray: "#808080",
	grey: "#808080",
	ltgray: "#d3d3d3",
	dkgray: "#a9a9a9",
	silver: "#c0c0c0",
	navy: "#000080",
	teal: "#008080",
	maroon: "#800000",
	purple: "#800080",
	olive: "#808000",
	orange: "#ffa500",
	dkblue: "#00008b",
	ltblue: "#add8e6",
	dkgreen: "#006400",
	ltgreen: "#90ee90",
	dkred: "#8b0000",
	medblue: "#0000cd",
	steelblue: "#4682b4",
	cornflowerblue: "#6495ed",
	slategray: "#708090",
	transparent: "#ffffff",
};

const SCHEME_ALIAS_MAP: Readonly<Record<string, ThemeColorSlot>> = {
	dk1: "dk1",
	lt1: "lt1",
	dk2: "dk2",
	lt2: "lt2",
	tx1: "dk1",
	bg1: "lt1",
	tx2: "dk2",
	bg2: "lt2",
	accent1: "accent1",
	accent2: "accent2",
	accent3: "accent3",
	accent4: "accent4",
	accent5: "accent5",
	accent6: "accent6",
	hlink: "hlink",
	folhlink: "folHlink",
};

function clampByte(v: number): number {
	return Math.max(0, Math.min(255, Math.round(v)));
}

function clamp01(v: number): number {
	return Math.max(0, Math.min(1, v));
}

export function normalizeHexColor(raw: string): string | null {
	const cleaned = raw.trim().replace(/^#/, "");
	if (/^[0-9a-fA-F]{6}$/.test(cleaned)) {
		return `#${cleaned.toLowerCase()}`;
	}
	if (/^[0-9a-fA-F]{3}$/.test(cleaned)) {
		const expanded = cleaned
			.split("")
			.map((ch) => ch + ch)
			.join("");
		return `#${expanded.toLowerCase()}`;
	}
	return null;
}

export function hexToRgb(hex: string): { r: number; g: number; b: number } {
	const normalized = normalizeHexColor(hex) ?? "#000000";
	const num = Number.parseInt(normalized.slice(1), 16);
	return {
		r: (num >>> 16) & 0xff,
		g: (num >>> 8) & 0xff,
		b: num & 0xff,
	};
}

export function rgbToHex(r: number, g: number, b: number): string {
	const hr = clampByte(r).toString(16).padStart(2, "0");
	const hg = clampByte(g).toString(16).padStart(2, "0");
	const hb = clampByte(b).toString(16).padStart(2, "0");
	return `#${hr}${hg}${hb}`;
}

export function rgbToHsl(
	rByte: number,
	gByte: number,
	bByte: number
): { h: number; s: number; l: number } {
	const r = clampByte(rByte) / 255;
	const g = clampByte(gByte) / 255;
	const b = clampByte(bByte) / 255;

	const max = Math.max(r, g, b);
	const min = Math.min(r, g, b);
	const l = (max + min) / 2;
	const d = max - min;

	if (d === 0) {
		return { h: 0, s: 0, l };
	}

	const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
	let h: number;
	if (max === r) {
		h = (g - b) / d + (g < b ? 6 : 0);
	} else if (max === g) {
		h = (b - r) / d + 2;
	} else {
		h = (r - g) / d + 4;
	}
	h /= 6;
	return { h, s, l };
}

function hueToRgbChannel(p: number, q: number, tInput: number): number {
	let t = tInput;
	if (t < 0) {
		t += 1;
	}
	if (t > 1) {
		t -= 1;
	}
	if (t < 1 / 6) {
		return p + (q - p) * 6 * t;
	}
	if (t < 1 / 2) {
		return q;
	}
	if (t < 2 / 3) {
		return p + (q - p) * (2 / 3 - t) * 6;
	}
	return p;
}

export function hslToRgb(
	h: number,
	s: number,
	l: number
): { r: number; g: number; b: number } {
	const sat = clamp01(s);
	const light = clamp01(l);
	const hue = ((h % 1) + 1) % 1;

	if (sat === 0) {
		const gray = clampByte(light * 255);
		return { r: gray, g: gray, b: gray };
	}

	const q = light < 0.5 ? light * (1 + sat) : light + sat - light * sat;
	const p = 2 * light - q;
	return {
		r: clampByte(hueToRgbChannel(p, q, hue + 1 / 3) * 255),
		g: clampByte(hueToRgbChannel(p, q, hue) * 255),
		b: clampByte(hueToRgbChannel(p, q, hue - 1 / 3) * 255),
	};
}

/**
 * Parses an OOXML DrawingML percentage attribute (`"75000"` -> `0.75`, `"75%"` -> `0.75`).
 */
export function parseOoxmlPercentage(raw: string | null): number | null {
	if (!raw) {
		return null;
	}
	const trimmed = raw.trim();
	if (!trimmed) {
		return null;
	}
	if (trimmed.endsWith("%")) {
		const parsed = Number.parseFloat(trimmed.slice(0, -1));
		return Number.isFinite(parsed) ? parsed / 100 : null;
	}
	const parsed = Number.parseFloat(trimmed);
	return Number.isFinite(parsed) ? parsed / 100000 : null;
}

function normalizeTransformRatio(value: number): number {
	return Math.abs(value) > 2 ? value / 100000 : value;
}

/**
 * Applies an ordered sequence of ECMA-376 DrawingML color transforms (`lumMod`, `lumOff`,
 * `tint`, `shade`, `satMod`, `satOff`, `alpha`) in HSL / sRGB space.
 */
export function applyColorTransformSteps(
	hexColor: string,
	steps: readonly ColorTransformStep[]
): ResolvedColor {
	let { r, g, b } = hexToRgb(hexColor);
	let alpha = 1;

	for (const step of steps) {
		switch (step.kind) {
			case "lumMod": {
				const hsl = rgbToHsl(r, g, b);
				const next = hslToRgb(hsl.h, hsl.s, clamp01(hsl.l * step.value));
				r = next.r;
				g = next.g;
				b = next.b;
				break;
			}
			case "lumOff": {
				const hsl = rgbToHsl(r, g, b);
				const next = hslToRgb(hsl.h, hsl.s, clamp01(hsl.l + step.value));
				r = next.r;
				g = next.g;
				b = next.b;
				break;
			}
			case "satMod": {
				const hsl = rgbToHsl(r, g, b);
				const next = hslToRgb(hsl.h, clamp01(hsl.s * step.value), hsl.l);
				r = next.r;
				g = next.g;
				b = next.b;
				break;
			}
			case "satOff": {
				const hsl = rgbToHsl(r, g, b);
				const next = hslToRgb(hsl.h, clamp01(hsl.s + step.value), hsl.l);
				r = next.r;
				g = next.g;
				b = next.b;
				break;
			}
			case "tint": {
				// ECMA-376: tint mixes the color with white (1.0 = original, 0.0 = white).
				const factor = clamp01(step.value);
				r = clampByte(r * factor + 255 * (1 - factor));
				g = clampByte(g * factor + 255 * (1 - factor));
				b = clampByte(b * factor + 255 * (1 - factor));
				break;
			}
			case "shade": {
				// ECMA-376: shade mixes the color with black (1.0 = original, 0.0 = black).
				const factor = clamp01(step.value);
				r = clampByte(r * factor);
				g = clampByte(g * factor);
				b = clampByte(b * factor);
				break;
			}
			case "alpha":
				alpha = clamp01(step.value);
				break;
		}
	}

	const hex = rgbToHex(r, g, b);
	const css =
		alpha < 0.999
			? `rgba(${r}, ${g}, ${b}, ${Math.round(alpha * 1000) / 1000})`
			: hex;

	return { hex, css, alpha, r, g, b };
}

/**
 * Convenience wrapper applying DrawingML color modifiers from a structured options object.
 * Accepts either normalized ratios (`0.75`) or OOXML 1/100000th integers (`75000`).
 */
export function applyColorTransforms(
	hexColor: string,
	transforms: DrawingColorTransforms
): ResolvedColor {
	const steps: ColorTransformStep[] = [];
	if (transforms.satMod !== undefined) {
		steps.push({ kind: "satMod", value: normalizeTransformRatio(transforms.satMod) });
	}
	if (transforms.satOff !== undefined) {
		steps.push({ kind: "satOff", value: normalizeTransformRatio(transforms.satOff) });
	}
	if (transforms.lumMod !== undefined) {
		steps.push({ kind: "lumMod", value: normalizeTransformRatio(transforms.lumMod) });
	}
	if (transforms.lumOff !== undefined) {
		steps.push({ kind: "lumOff", value: normalizeTransformRatio(transforms.lumOff) });
	}
	if (transforms.tint !== undefined) {
		steps.push({ kind: "tint", value: normalizeTransformRatio(transforms.tint) });
	}
	if (transforms.shade !== undefined) {
		steps.push({ kind: "shade", value: normalizeTransformRatio(transforms.shade) });
	}
	if (transforms.alpha !== undefined) {
		steps.push({ kind: "alpha", value: normalizeTransformRatio(transforms.alpha) });
	}
	return applyColorTransformSteps(hexColor, steps);
}

function extractColorFromSchemeSlot(slotEl: Element): string | null {
	for (const child of getDirectChildren(slotEl)) {
		const name = getLocalName(child);
		if (name === "srgbClr") {
			const val = getAttr(child, "val");
			const hex = val ? normalizeHexColor(val) : null;
			if (hex) {
				return hex;
			}
		} else if (name === "sysClr") {
			const lastClr = getAttr(child, "lastClr");
			const hex = lastClr ? normalizeHexColor(lastClr) : null;
			if (hex) {
				return hex;
			}
			const sysVal = getAttr(child, "val")?.toLowerCase();
			if (sysVal && SYSTEM_COLOR_FALLBACKS[sysVal]) {
				return SYSTEM_COLOR_FALLBACKS[sysVal] ?? null;
			}
		} else if (name === "prstClr") {
			const prst = getAttr(child, "val")?.toLowerCase();
			if (prst && PRESET_COLORS[prst]) {
				return PRESET_COLORS[prst] ?? null;
			}
		}
	}
	return null;
}

/**
 * Parses an OOXML `theme/theme1.xml` document (`<a:clrScheme>`) into `OfficeThemeColors`.
 * Falls back cleanly to the modern Office 2016–365 palette for any missing slot.
 */
export function parseThemeColors(
	themeXml: string | Document | null | undefined
): OfficeThemeColors {
	const result: OfficeThemeColors = { ...DEFAULT_OFFICE_THEME_COLORS };
	if (!themeXml) {
		return result;
	}

	const doc = typeof themeXml === "string" ? parseXml(themeXml) : themeXml;
	if (!doc?.documentElement) {
		return result;
	}

	const clrScheme =
		getLocalName(doc.documentElement) === "clrScheme"
			? doc.documentElement
			: findFirstDescendant(doc.documentElement, "clrScheme");

	if (!clrScheme) {
		return result;
	}

	const schemeName = getAttr(clrScheme, "name");
	if (schemeName) {
		result.name = schemeName;
	}

	const slots: readonly ThemeColorSlot[] = [
		"dk1",
		"lt1",
		"dk2",
		"lt2",
		"accent1",
		"accent2",
		"accent3",
		"accent4",
		"accent5",
		"accent6",
		"hlink",
		"folHlink",
	];

	for (const slot of slots) {
		const slotEl = getDirectChildren(clrScheme, slot)[0];
		if (!slotEl) {
			continue;
		}
		const hex = extractColorFromSchemeSlot(slotEl);
		if (hex) {
			result[slot] = hex;
		}
	}

	return result;
}

/**
 * Resolves a DrawingML scheme color key (including `tx1`->`dk1`, `bg1`->`lt1`,
 * `tx2`->`dk2`, `bg2`->`lt2`, and `phClr`).
 */
export function resolveSchemeColorHex(
	schemeKey: string,
	theme: OfficeThemeColors,
	phClrFallback?: string
): string | null {
	const normalized = schemeKey.trim().toLowerCase();
	if (normalized === "phclr") {
		return normalizeHexColor(phClrFallback ?? theme.accent1) ?? theme.accent1;
	}
	const mapped = SCHEME_ALIAS_MAP[normalized];
	if (!mapped) {
		return null;
	}
	return theme[mapped];
}

function collectElementTransformSteps(colorEl: Element): ColorTransformStep[] {
	const steps: ColorTransformStep[] = [];
	for (const child of getDirectChildren(colorEl)) {
		const name = getLocalName(child);
		const rawVal = getAttr(child, "val");
		const parsed = parseOoxmlPercentage(rawVal);
		if (parsed === null) {
			continue;
		}
		if (
			name === "lumMod" ||
			name === "lumOff" ||
			name === "tint" ||
			name === "shade" ||
			name === "satMod" ||
			name === "satOff" ||
			name === "alpha"
		) {
			steps.push({ kind: name, value: parsed });
		}
	}
	return steps;
}

/**
 * Resolves a DrawingML color element (`<a:srgbClr>`, `<a:schemeClr>`, `<a:sysClr>`, `<a:prstClr>`)
 * OR a fill container (`<a:solidFill>`, `<a:fillRef>`, `<a:lnRef>`, `<a:fontRef>`, `<a:gs>`)
 * with all child color modifiers applied in document order.
 */
export function resolveDrawingColorElement(
	el: Element | null | undefined,
	theme: OfficeThemeColors = DEFAULT_OFFICE_THEME_COLORS,
	phClrFallback?: string
): ResolvedColor | null {
	if (!el) {
		return null;
	}

	const name = getLocalName(el);
	let colorNode: Element | null = null;

	if (
		name === "srgbClr" ||
		name === "schemeClr" ||
		name === "sysClr" ||
		name === "prstClr"
	) {
		colorNode = el;
	} else {
		for (const child of getDirectChildren(el)) {
			const childName = getLocalName(child);
			if (
				childName === "srgbClr" ||
				childName === "schemeClr" ||
				childName === "sysClr" ||
				childName === "prstClr"
			) {
				colorNode = child;
				break;
			}
		}
	}

	if (!colorNode) {
		return null;
	}

	const colorKind = getLocalName(colorNode);
	let baseHex: string | null = null;
	if (colorKind === "srgbClr") {
		const val = getAttr(colorNode, "val");
		baseHex = val ? normalizeHexColor(val) : null;
	} else if (colorKind === "schemeClr") {
		const val = getAttr(colorNode, "val");
		baseHex = val ? resolveSchemeColorHex(val, theme, phClrFallback) : null;
	} else if (colorKind === "sysClr") {
		const lastClr = getAttr(colorNode, "lastClr");
		baseHex = lastClr ? normalizeHexColor(lastClr) : null;
		if (!baseHex) {
			const sysVal = getAttr(colorNode, "val")?.toLowerCase();
			baseHex = sysVal ? (SYSTEM_COLOR_FALLBACKS[sysVal] ?? null) : null;
		}
	} else if (colorKind === "prstClr") {
		const val = getAttr(colorNode, "val")?.toLowerCase();
		baseHex = val ? (PRESET_COLORS[val] ?? null) : null;
	}

	if (!baseHex) {
		return null;
	}

	const steps = collectElementTransformSteps(colorNode);
	return applyColorTransformSteps(baseHex, steps);
}

/**
 * Returns the theme's 6 accent colors plus darkened/lightened variants for charts with >6 series.
 */
export function getChartColorPalette(
	theme: OfficeThemeColors = DEFAULT_OFFICE_THEME_COLORS
): string[] {
	const base = [
		theme.accent1,
		theme.accent2,
		theme.accent3,
		theme.accent4,
		theme.accent5,
		theme.accent6,
	];
	const darker = base.map((hex) => applyColorTransforms(hex, { lumMod: 75000 }).hex);
	const lighter = base.map(
		(hex) => applyColorTransforms(hex, { lumMod: 60000, lumOff: 40000 }).hex
	);
	return [...base, ...darker, ...lighter];
}

/**
 * Chooses a high-contrast text color (`#ffffff` or `#1f2937`) for a given background hex color.
 */
export function getContrastTextColor(bgHex: string): string {
	const { r, g, b } = hexToRgb(bgHex);
	const luminance = (0.299 * r + 0.587 * g + 0.114 * b) / 255;
	return luminance > 0.58 ? "#1f2937" : "#ffffff";
}
