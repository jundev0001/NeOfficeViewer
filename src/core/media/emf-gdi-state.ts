import { mapSymbolFontText } from "../ooxml/symbol-font-unicode";

export const SVG_NS = "http://www.w3.org/2000/svg";
export const MAX_SIDE = 8192;
export const MAX_PIXELS = 25_000_000;
export const MAX_EMFPLUS_OBJECT_BYTES = 32 * 1024 * 1024;

export const EMF_SIGNATURE = 0x464d4520;
export const EMFPLUS_SIGNATURE = 0x2b464d45;

export const ROP_WHITENESS = 0xff0062;
export const ROP_BLACKNESS = 0x42;
export const ROP_PATCOPY = 0xf00021;

export const EXTENDED_GDI_RECORDS = new Set([76, 77, 81, 83, 84, 114, 118]);
export const GDI_DRAW_RECORDS = new Set([
	2, 3, 4, 5, 6, 7, 8, 15, 41, 42, 43, 44, 45, 46, 47, 54, 55, 56, 62, 63, 64,
	71, 72, 73, 74, 76, 77, 78, 79, 80, 81, 83, 84, 85, 86, 87, 88, 89, 90, 91,
	92, 96, 97, 114, 116, 118,
]);
export const EMFPLUS_VECTOR_DRAW_RECORDS = new Set([
	0x400a, 0x400b, 0x400c, 0x400d, 0x400e, 0x400f, 0x4010, 0x4011,
	0x4012, 0x4013, 0x4014, 0x4015, 0x4016, 0x4017, 0x4018, 0x4019,
	0x401c, 0x4036,
]);

export const MAP_FACTORS: Readonly<Record<number, number>> = {
	2: 10,
	3: 100,
	4: 100 / 25.4,
	5: 1000 / 25.4,
	6: 1440 / 25.4,
};
export const DASH_PATTERNS: Readonly<Record<number, readonly number[]>> = {
	1: [3, 1.5],
	2: [1, 1],
	3: [3, 1, 1, 1],
	4: [3, 1, 1, 1, 1, 1],
};
const HEX_BYTE = Array.from({ length: 256 }, (_, i) => i.toString(16).padStart(2, "0"));

export interface EmfAffine {
	m11: number;
	m12: number;
	m21: number;
	m22: number;
	dx: number;
	dy: number;
}

export interface GdiPen {
	kind: "pen";
	isNull: boolean;
	color: string;
	width: number;
	style: number;
	isGeometric: boolean;
	lineCap: "round" | "square" | "butt";
	lineJoin: "round" | "bevel" | "miter";
	dashEntries?: number[];
}

export interface GdiBrush {
	kind: "brush";
	isNull: boolean;
	color: string;
}

export interface GdiFont {
	kind: "font";
	faceName: string;
	height: number;
	escapement: number;
	weight: number;
	italic: boolean;
	underline: boolean;
	strikeOut: boolean;
	charSet: number;
}

export type GdiObj = GdiPen | GdiBrush | GdiFont;

export interface GdiDc {
	world: EmfAffine;
	mapMode: number;
	winOrgX: number;
	winOrgY: number;
	winExtX: number;
	winExtY: number;
	vpOrgX: number;
	vpOrgY: number;
	vpExtX: number;
	vpExtY: number;
	pen: GdiPen;
	brush: GdiBrush;
	font: GdiFont;
	textColor: string;
	bkColor: string;
	bkMode: number;
	polyFillMode: number;
	textAlign: number;
	curX: number;
	curY: number;
	clipIds: string[];
}

// --- Pure Encoding, Color, and XML Formatting Utilities ---

export function uint8ToBase64(bytes: Uint8Array): string {
	if (bytes.byteLength === 0) return "";
	if (typeof Buffer !== "undefined") return Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength).toString("base64");
	const parts: string[] = [];
	for (let i = 0; i < bytes.byteLength; i += 0x4000) {
		parts.push(String.fromCharCode(...bytes.subarray(i, Math.min(i + 0x4000, bytes.byteLength))));
	}
	return btoa(parts.join(""));
}

export const escXml = (s: string, attr: boolean): string =>
	attr ? s.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
		: s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

export const fmtNum = (n: number): string => {
	if (!Number.isFinite(n)) return "0";
	const r = Math.round(n * 100) / 100;
	return r === 0 ? "0" : String(r);
};

export const rgbHex = (r: number, g: number, b: number): string =>
	`#${HEX_BYTE[r & 0xff] ?? "00"}${HEX_BYTE[g & 0xff] ?? "00"}${HEX_BYTE[b & 0xff] ?? "00"}`;

export const colorRefHex = (c: number): string => rgbHex(c & 0xff, (c >>> 8) & 0xff, (c >>> 16) & 0xff);

// --- Affine Matrix & Coordinate Transform Helpers ---

export const ID_MAT: EmfAffine = { m11: 1, m12: 0, m21: 0, m22: 1, dx: 0, dy: 0 };

export const mulMat = (a: EmfAffine, b: EmfAffine): EmfAffine => ({
	m11: a.m11 * b.m11 + a.m12 * b.m21,
	m12: a.m11 * b.m12 + a.m12 * b.m22,
	m21: a.m21 * b.m11 + a.m22 * b.m21,
	m22: a.m21 * b.m12 + a.m22 * b.m22,
	dx: a.dx * b.m11 + a.dy * b.m21 + b.dx,
	dy: a.dx * b.m12 + a.dy * b.m22 + b.dy,
});

export const applyMat = (m: EmfAffine, x: number, y: number): [number, number] => [
	x * m.m11 + y * m.m21 + m.dx,
	x * m.m12 + y * m.m22 + m.dy,
];

export function invertMat(m: EmfAffine): EmfAffine | null {
	const det = m.m11 * m.m22 - m.m12 * m.m21;
	if (Math.abs(det) < 1e-9) return null;
	return {
		m11: m.m22 / det,
		m12: -m.m12 / det,
		m21: -m.m21 / det,
		m22: m.m11 / det,
		dx: (m.m21 * m.dy - m.m22 * m.dx) / det,
		dy: (m.m12 * m.dx - m.m11 * m.dy) / det,
	};
}

export function isIdentityMat(m: EmfAffine): boolean {
	return Math.abs(m.m11 - 1) <= 1e-4 && Math.abs(m.m12) <= 1e-4 &&
		Math.abs(m.m21) <= 1e-4 && Math.abs(m.m22 - 1) <= 1e-4 &&
		Math.abs(m.dx) <= 1e-4 && Math.abs(m.dy) <= 1e-4;
}

export function isNonUniformOrSheared(m: EmfAffine): boolean {
	const sx = Math.hypot(m.m11, m.m12);
	const sy = Math.hypot(m.m21, m.m22);
	const dot = m.m11 * m.m21 + m.m12 * m.m22;
	return Math.abs(sx - sy) > 1e-3 * Math.max(1, sx, sy) || Math.abs(dot) > 1e-3 * Math.max(1, sx * sy);
}

export function formatMatAttr(attrName: string, m: EmfAffine): string {
	return isIdentityMat(m)
		? ""
		: ` ${attrName}="matrix(${fmtNum(m.m11)} ${fmtNum(m.m12)} ${fmtNum(m.m21)} ${fmtNum(m.m22)} ${fmtNum(m.dx)} ${fmtNum(m.dy)})"`;
}

/** Resolves the EMF device coordinate origin & extent from `ENHMETAHEADER` bounds/frame and optional EMF+ DPI. */
export function resolveEmfDeviceRect(
	bytes: Uint8Array,
	fallbackW: number,
	fallbackH: number,
	overrideDpiX?: number,
	overrideDpiY?: number
): { devOx: number; devOy: number; devW: number; devH: number; bounds?: { l: number; t: number; w: number; h: number } } {
	const v = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	const hdrSize = v.getUint32(4, true);
	const [bL, bT, bR, bB] = [v.getInt32(8, true), v.getInt32(12, true), v.getInt32(16, true), v.getInt32(20, true)];
	const [fL, fT, fR, fB] = [v.getInt32(24, true), v.getInt32(28, true), v.getInt32(32, true), v.getInt32(36, true)];
	const [devCx, devCy, mmCx, mmCy] = [v.getInt32(72, true), v.getInt32(76, true), v.getInt32(80, true), v.getInt32(84, true)];
	const [umCx, umCy] = hdrSize >= 108 && bytes.byteLength >= 108 ? [v.getInt32(100, true), v.getInt32(104, true)] : [0, 0];
	const pxPerMmX = overrideDpiX && overrideDpiX > 0 ? overrideDpiX / 25.4
		: umCx > 0 && devCx > 0 ? (devCx * 1000) / umCx : mmCx > 0 && devCx > 0 ? devCx / mmCx : 96 / 25.4;
	const pxPerMmY = overrideDpiY && overrideDpiY > 0 ? overrideDpiY / 25.4
		: umCy > 0 && devCy > 0 ? (devCy * 1000) / umCy : mmCy > 0 && devCy > 0 ? devCy / mmCy : 96 / 25.4;

	const fDevL = (fL / 100) * pxPerMmX, fDevT = (fT / 100) * pxPerMmY;
	const fDevW = (fR / 100) * pxPerMmX - fDevL, fDevH = (fB / 100) * pxPerMmY - fDevT;
	const bW = bR - bL, bH = bB - bT;
	const hasDeviceScale = Boolean(overrideDpiX && overrideDpiX > 0) || (devCx > 0 && mmCx > 0);
	const validFrame = fDevW > 0 && fDevH > 0 && hasDeviceScale;
	const useFrame = validFrame && (!(bW > 0 && bH > 0) || (
		bL >= fDevL - (fDevW * 0.05 + 4) && bR <= fDevL + fDevW + (fDevW * 0.05 + 4) &&
		bT >= fDevT - (fDevH * 0.05 + 4) && bB <= fDevT + fDevH + (fDevH * 0.05 + 4)
	));
	const [devOx, devOy, devW, devH] = useFrame
		? [fDevL, fDevT, fDevW, fDevH]
		: bW > 0 && bH > 0 ? [bL, bT, bW, bH] : [0, 0, fallbackW, fallbackH];
	return { devOx, devOy, devW, devH, bounds: bW > 0 && bH > 0 ? { l: bL, t: bT, w: bW, h: bH } : undefined };
}

export function computeGdiTransform(dc: GdiDc, devToSvg: EmfAffine): EmfAffine {
	let sx = 1, sy = 1;
	if (dc.mapMode !== 1) {
		sx = dc.winExtX ? dc.vpExtX / dc.winExtX : 1;
		sy = dc.winExtY ? dc.vpExtY / dc.winExtY : 1;
		if (dc.mapMode === 7) {
			const m = Math.min(Math.abs(sx), Math.abs(sy));
			sx = sx < 0 ? -m : m;
			sy = sy < 0 ? -m : m;
		}
	}
	return mulMat(
		mulMat(dc.world, { m11: sx, m12: 0, m21: 0, m22: sy, dx: dc.vpOrgX - dc.winOrgX * sx, dy: dc.vpOrgY - dc.winOrgY * sy }),
		devToSvg
	);
}

// --- GDI Stock Objects, DC Lifecycle & Record Object Parsers ---

export const mkBrush = (color: string, isNull = false): GdiBrush => ({ kind: "brush", isNull, color });
export const mkPen = (color: string, isNull = false, width = 1): GdiPen => ({
	kind: "pen", isNull, color, width, style: isNull ? 5 : 0, isGeometric: false, lineCap: "round", lineJoin: "round",
});
export const mkFont = (faceName: string): GdiFont => ({
	kind: "font", faceName, height: 12, escapement: 0, weight: 400, italic: false, underline: false, strikeOut: false, charSet: 0,
});

export const STOCK_WHITE_BRUSH = mkBrush("#ffffff");
export const STOCK_NULL_BRUSH = mkBrush("none", true);
export const STOCK_BLACK_PEN = mkPen("#000000");
export const STOCK_SANS = mkFont("sans-serif");
export const STOCK_MONO = mkFont("monospace");

export const STOCK_OBJECTS: Readonly<Record<number, GdiObj>> = {
	0x80000000: STOCK_WHITE_BRUSH, 0x80000001: mkBrush("#c0c0c0"), 0x80000002: mkBrush("#808080"),
	0x80000003: mkBrush("#404040"), 0x80000004: mkBrush("#000000"), 0x80000005: STOCK_NULL_BRUSH,
	0x80000006: mkPen("#ffffff"), 0x80000007: STOCK_BLACK_PEN, 0x80000008: mkPen("none", true, 0),
	0x8000000a: STOCK_MONO, 0x8000000b: STOCK_MONO, 0x80000010: STOCK_MONO,
	0x8000000c: STOCK_SANS, 0x8000000d: STOCK_SANS, 0x8000000e: STOCK_SANS, 0x80000011: STOCK_SANS,
};

export function createInitialGdiDc(initExtX: number, initExtY: number): GdiDc {
	return {
		world: { ...ID_MAT },
		mapMode: 1,
		winOrgX: 0,
		winOrgY: 0,
		winExtX: initExtX,
		winExtY: initExtY,
		vpOrgX: 0,
		vpOrgY: 0,
		vpExtX: initExtX,
		vpExtY: initExtY,
		pen: STOCK_BLACK_PEN,
		brush: STOCK_WHITE_BRUSH,
		font: STOCK_SANS,
		textColor: "#000000",
		bkColor: "#ffffff",
		bkMode: 2,
		polyFillMode: 1,
		textAlign: 0,
		curX: 0,
		curY: 0,
		clipIds: [],
	};
}

export function cloneGdiDc(dc: GdiDc): GdiDc {
	return { ...dc, world: { ...dc.world }, clipIds: [...dc.clipIds] };
}

export function applyGdiMapMode(
	dc: GdiDc,
	mapMode: number,
	initExtX: number,
	initExtY: number,
	devCx: number,
	devCy: number,
	mmCx: number,
	mmCy: number
): void {
	dc.mapMode = mapMode;
	if (dc.mapMode === 1) {
		dc.winExtX = initExtX;
		dc.winExtY = initExtY;
		dc.vpExtX = initExtX;
		dc.vpExtY = initExtY;
	} else {
		const f = MAP_FACTORS[dc.mapMode];
		if (f) {
			const rDX = devCx > 0 ? devCx : initExtX;
			const rDY = devCy > 0 ? devCy : initExtY;
			dc.winExtX = Math.round((mmCx > 0 ? mmCx : rDX / (96 / 25.4)) * f);
			dc.winExtY = Math.round((mmCy > 0 ? mmCy : rDY / (96 / 25.4)) * f);
			dc.vpExtX = rDX;
			dc.vpExtY = -rDY;
		}
	}
}

export function resolveGdiHandle(handle: number, objects: ReadonlyMap<number, GdiObj>): GdiObj | null {
	return (handle & 0x80000000) !== 0 ? (STOCK_OBJECTS[handle >>> 0] ?? null) : (objects.get(handle) ?? null);
}

export function parseGdiCreatePen(v: DataView, off: number): GdiPen {
	const style = v.getUint32(off + 12, true) & 0x0f;
	const width = Math.abs(v.getInt32(off + 16, true));
	return {
		kind: "pen",
		isNull: style === 5,
		color: colorRefHex(v.getUint32(off + 24, true)),
		width,
		style,
		isGeometric: width > 1,
		lineCap: "round",
		lineJoin: "round",
	};
}

export function parseGdiExtCreatePen(v: DataView, off: number, recSize: number): GdiPen {
	const ps = v.getUint32(off + 28, true);
	const style = ps & 0x0f;
	const cap = ps & 0x0f00;
	const join = ps & 0xf000;
	const nDash = v.getUint32(off + 48, true);
	const pen: GdiPen = {
		kind: "pen",
		isNull: style === 5 || v.getUint32(off + 36, true) === 1,
		color: colorRefHex(v.getUint32(off + 40, true)),
		width: v.getUint32(off + 32, true),
		style,
		isGeometric: (ps & 0x0f0000) === 0x010000,
		lineCap: cap === 0x0100 ? "square" : cap === 0x0200 ? "butt" : "round",
		lineJoin: join === 0x1000 ? "bevel" : join === 0x2000 ? "miter" : "round",
	};
	if (style === 7 && nDash > 0 && 52 + nDash * 4 <= recSize) {
		pen.dashEntries = Array.from({ length: nDash }, (_, i) => v.getUint32(off + 52 + i * 4, true));
	}
	return pen;
}

export function parseGdiExtCreateFontW(bytes: Uint8Array, v: DataView, off: number): GdiFont {
	const lfH = v.getInt32(off + 12, true);
	return {
		kind: "font",
		faceName: decodeUtf16LeZ(bytes, off + 40, 32).trim() || "sans-serif",
		height: lfH ? Math.abs(lfH) : 12,
		escapement: v.getInt32(off + 20, true),
		weight: v.getInt32(off + 28, true),
		italic: (bytes[off + 32] ?? 0) !== 0,
		underline: (bytes[off + 33] ?? 0) !== 0,
		strikeOut: (bytes[off + 34] ?? 0) !== 0,
		charSet: bytes[off + 35] ?? 0,
	};
}

export function resolveGdiRopFill(rop: number | undefined, brush: GdiBrush): string | null {
	if (rop === ROP_WHITENESS) return "#ffffff";
	if (rop === ROP_BLACKNESS) return "#000000";
	if (rop === ROP_PATCOPY && !brush.isNull) return brush.color;
	return null;
}

// --- String & Charset Decoders ---

export function decodeUtf16LeZ(bytes: Uint8Array, off: number, maxChars: number): string {
	let out = "";
	for (let i = 0; i < maxChars && off + i * 2 + 2 <= bytes.byteLength; i++) {
		const code = (bytes[off + i * 2] ?? 0) | ((bytes[off + i * 2 + 1] ?? 0) << 8);
		if (!code) break;
		out += String.fromCharCode(code);
	}
	return out;
}

export function stripCtrlChars(s: string): string {
	let out = "";
	for (let i = 0; i < s.length; i++) {
		const c = s.charCodeAt(i);
		if (c === 9 || c === 10 || c === 13 || (c >= 0x20 && c !== 0xfffe && c !== 0xffff)) out += s[i] ?? "";
	}
	return out;
}

let ansiDec: TextDecoder | null = null;
const decodeAnsi = (slice: Uint8Array): string => {
	if (!ansiDec) { try { ansiDec = new TextDecoder("windows-1252"); } catch { ansiDec = new TextDecoder("utf-8"); } }
	return ansiDec.decode(slice);
};

const CHARSET_ENCODINGS: Readonly<Record<number, string>> = {
	128: "shift_jis",
	129: "euc-kr",
	134: "gbk",
	136: "big5",
	161: "windows-1253",
	162: "windows-1254",
	163: "windows-1258",
	177: "windows-1255",
	178: "windows-1256",
	186: "windows-1257",
	204: "windows-1251",
	222: "windows-874",
	238: "windows-1250",
};
const charsetDecoders = new Map<string, TextDecoder | null>();

export function decodeAnsiWithCharset(slice: Uint8Array, charSet: number): string {
	const nul = slice.indexOf(0);
	const trimmed = nul >= 0 ? slice.subarray(0, nul) : slice;
	const label = CHARSET_ENCODINGS[charSet];
	if (!label) return decodeAnsi(trimmed);
	let dec = charsetDecoders.get(label);
	if (dec === undefined) {
		try { dec = new TextDecoder(label); } catch { dec = null; }
		charsetDecoders.set(label, dec);
	}
	return dec ? dec.decode(trimmed) : decodeAnsi(trimmed);
}

export function decodeRawBytesZ(bytes: Uint8Array, off: number, maxChars: number): string {
	let out = "";
	for (let i = 0; i < maxChars && off + i < bytes.byteLength; i++) {
		const code = bytes[off + i] ?? 0;
		if (!code) break;
		out += String.fromCharCode(code);
	}
	return out;
}

// --- Cross-Platform SVG Font & Legacy Symbol Resolution ---

const GENERIC_FONT_FAMILIES = new Set(["sans-serif", "serif", "monospace", "cursive", "fantasy", "system-ui"]);
const UNICODE_MATH_SYMBOL_STACK = "'Cambria Math', 'STIX Two Math', 'Segoe UI Symbol', 'Apple Symbols', 'Noto Sans Symbols 2', serif";
const UNICODE_SYMBOL_STACK = "'Segoe UI Symbol', 'Apple Symbols', 'Noto Sans Symbols 2', 'Cambria Math', sans-serif";
const KO_SANS_FALLBACK = ["Apple SD Gothic Neo", "Pretendard", "Malgun Gothic", "Noto Sans KR", "sans-serif"] as const;
const KO_SERIF_FALLBACK = ["Batang", "AppleMyungjo", "Noto Serif KR", "Georgia", "serif"] as const;

const PS_STYLE_MT_RE = /(?:Bold|Italic|Oblique|Regular|Light|Medium|SemiBold|ExtraBold|UltraBold|ExtraLight|UltraLight|SemiLight|Black|Heavy|Thin)MT$/i;
const SEP_ITALIC_RE = /^(.*?)[\s_-]+(?:italic|oblique)$/i;
const CAMEL_ITALIC_RE = /^(.*[a-z])(?:Italic|Oblique)$/;
const KO_WEIGHT_RE = /^(.*?)[\s_-]*(엑스트라볼드체|울트라볼드체|세미볼드체|엑스트라라이트체|울트라라이트체|볼드체|미디엄체|라이트체|헤비체|블랙체|씬체|일반체)$/;
const SEP_WEIGHT_RE = /^(.*?)[\s_-]+(ExtraBold|UltraBold|SemiBold|DemiBold|ExtraLight|UltraLight|SemiLight|Bold|Medium|Light|Black|Heavy|Thin|Regular)$/i;
const CAMEL_WEIGHT_RE = /^(.*[a-z])(ExtraBold|UltraBold|SemiBold|DemiBold|ExtraLight|UltraLight|SemiLight|Bold|Medium|Light|Black|Heavy|Thin|Regular)$/;

const WEIGHT_BY_TOKEN: Readonly<Record<string, number>> = {
	thin: 100, "씬체": 100,
	extralight: 200, ultralight: 200, "엑스트라라이트체": 200, "울트라라이트체": 200,
	light: 300, semilight: 300, "라이트체": 300,
	regular: 400, "일반체": 400,
	medium: 500, "미디엄체": 500,
	semibold: 600, demibold: 600, "세미볼드체": 600,
	bold: 700, "볼드체": 700,
	extrabold: 800, ultrabold: 800, "엑스트라볼드체": 800, "울트라볼드체": 800,
	black: 900, heavy: 900, "헤비체": 900, "블랙체": 900,
};

const TEX_CMMI_RE = /^CMMI\d*$/i;
const TEX_CMMIB_RE = /^CMMIB\d*$/i;
const TEX_CMR_RE = /^CMR\d*$/i;
const TEX_CMBX_RE = /^CMBX\d*$/i;
const TEX_CMTI_RE = /^CMTI\d*$/i;
const TEX_CMBXTI_RE = /^CMBXTI\d*$/i;
const TEX_CMSY_EX_RE = /^CM(?:SY|EX)\d*$/i;

function formatFontToken(raw: string): string {
	const cleaned = raw.replace(/['",;]+/g, "").trim();
	if (!cleaned) return "";
	const lower = cleaned.toLowerCase();
	if (GENERIC_FONT_FAMILIES.has(lower)) return lower;
	return /^[A-Za-z][A-Za-z0-9-]*$/.test(cleaned) ? cleaned : `'${cleaned}'`;
}

function buildFontStack(families: readonly string[]): string {
	const seen = new Set<string>();
	const out: string[] = [];
	for (const raw of families) {
		const cleaned = raw.replace(/['",;]+/g, "").trim();
		if (!cleaned) continue;
		const key = cleaned.toLowerCase();
		if (seen.has(key)) continue;
		seen.add(key);
		out.push(formatFontToken(cleaned));
	}
	return out.join(", ");
}

/** Resolves a GDI `LOGFONT` face name and style into a self-contained cross-platform SVG font stack. */
export function resolveEmfSvgFont(
	faceName: string,
	weight: number,
	italic: boolean
): { fontFamily: string; weight: number; italic: boolean } {
	const trimmed = faceName.replace(/['",;]+/g, "").trim();
	if (!trimmed) return { fontFamily: "sans-serif", weight, italic };
	if (GENERIC_FONT_FAMILIES.has(trimmed.toLowerCase())) {
		return { fontFamily: trimmed.toLowerCase(), weight, italic };
	}

	// TeX Computer Modern families (common in LaTeX/matplotlib/Keynote EMF equations)
	if (TEX_CMMI_RE.test(trimmed) || TEX_CMMIB_RE.test(trimmed)) {
		const isBold = TEX_CMMIB_RE.test(trimmed);
		return {
			fontFamily: `'${trimmed}', 'Latin Modern Math', 'Cambria Math', 'STIX Two Math', 'Times New Roman', serif`,
			weight: isBold ? Math.max(weight, 700) : weight,
			italic: true,
		};
	}
	if (TEX_CMR_RE.test(trimmed) || TEX_CMBX_RE.test(trimmed) || TEX_CMTI_RE.test(trimmed) || TEX_CMBXTI_RE.test(trimmed)) {
		const isBold = TEX_CMBX_RE.test(trimmed) || TEX_CMBXTI_RE.test(trimmed);
		const isIt = TEX_CMTI_RE.test(trimmed) || TEX_CMBXTI_RE.test(trimmed);
		return {
			fontFamily: `'${trimmed}', 'Latin Modern Roman', 'Cambria Math', 'Times New Roman', serif`,
			weight: isBold ? Math.max(weight, 700) : weight,
			italic: italic || isIt,
		};
	}
	if (TEX_CMSY_EX_RE.test(trimmed)) {
		return {
			fontFamily: `'${trimmed}', 'Latin Modern Math', 'Cambria Math', 'STIX Two Math', serif`,
			weight,
			italic,
		};
	}

	let base = trimmed;
	let inferredWeight: number | undefined;
	let inferredItalic = false;

	if (PS_STYLE_MT_RE.test(base)) base = base.slice(0, -2);
	for (let step = 0; step < 4; step++) {
		const itMatch = SEP_ITALIC_RE.exec(base) ?? CAMEL_ITALIC_RE.exec(base);
		if (itMatch?.[1]?.trim()) {
			inferredItalic = true;
			base = itMatch[1].trim();
			continue;
		}
		const koMatch = KO_WEIGHT_RE.exec(base);
		if (koMatch?.[1]?.trim() && koMatch[2]) {
			if (inferredWeight === undefined) inferredWeight = WEIGHT_BY_TOKEN[koMatch[2]];
			base = koMatch[1].trim();
			continue;
		}
		const wtMatch = SEP_WEIGHT_RE.exec(base) ?? CAMEL_WEIGHT_RE.exec(base);
		if (wtMatch?.[1]?.trim() && wtMatch[2]) {
			if (inferredWeight === undefined) inferredWeight = WEIGHT_BY_TOKEN[wtMatch[2].toLowerCase()];
			base = wtMatch[1].trim();
			continue;
		}
		break;
	}

	const finalWeight = (weight === 0 || weight === 400) && inferredWeight !== undefined ? inferredWeight : weight;
	const finalItalic = italic || inferredItalic;
	const norm = base.toLowerCase().replace(/\s+/g, " ");

	let fontFamily: string;
	if (norm === "helvetica" || norm === "helvetica neue" || norm === "helveticaneue") {
		fontFamily = buildFontStack(["Helvetica Neue", "Helvetica", "Arial", "Liberation Sans", "sans-serif"]);
	} else if (norm === "arial" || norm === "arialmt") {
		fontFamily = buildFontStack(["Arial", "Helvetica Neue", "Helvetica", "Liberation Sans", "sans-serif"]);
	} else if (norm === "times" || norm === "times-roman" || norm === "times new roman" || norm === "timesnewromanpsmt" || norm === "timesnewromanps") {
		fontFamily = buildFontStack(["Times New Roman", "Times", "Liberation Serif", "Georgia", "serif"]);
	} else if (norm === "calibri") {
		fontFamily = buildFontStack(["Calibri", "Carlito", "Helvetica Neue", "Arial", "sans-serif"]);
	} else if (norm === "cambria") {
		fontFamily = buildFontStack(["Cambria", "Caladea", "Georgia", "serif"]);
	} else if (norm === "cambria math") {
		fontFamily = buildFontStack(["Cambria Math", "STIX Two Math", "Cambria", "Georgia", "serif"]);
	} else if (norm === "consolas") {
		fontFamily = buildFontStack(["Consolas", "Courier New", "Menlo", "Monaco", "monospace"]);
	} else if (norm === "courier") {
		fontFamily = buildFontStack(["Courier", "Courier New", "Consolas", "Menlo", "Monaco", "monospace"]);
	} else if (norm === "courier new" || norm === "couriernewpsmt" || norm === "couriernewps") {
		fontFamily = buildFontStack(["Courier New", "Consolas", "Menlo", "Monaco", "monospace"]);
	} else if (norm === "gill sans" || norm === "gill sans mt") {
		fontFamily = buildFontStack([base, "Gill Sans", "Gill Sans MT", "Calibri", "sans-serif"]);
	} else if (norm === "d2coding") {
		fontFamily = buildFontStack(["D2Coding", "Consolas", "Menlo", "monospace"]);
	} else if (
		norm.startsWith("apple sd 산돌고딕 neo") || norm === "apple sd gothic neo" || norm === "applesdgothicneo" ||
		norm === "맑은 고딕" || norm === "malgun gothic" ||
		norm === "굴림" || norm === "굴림체" || norm === "gulim" || norm === "gulimche" ||
		norm === "돋움" || norm === "돋움체" || norm === "dotum" || norm === "dotumche" ||
		norm === "나눔고딕" || norm === "nanumgothic" || norm === "nanum gothic" ||
		norm === "pretendard" || norm === "noto sans kr" || norm === "noto sans cjk kr"
	) {
		const extras: string[] = [base];
		if (norm === "맑은 고딕") extras.push("Malgun Gothic");
		else if (norm === "굴림" || norm === "굴림체") extras.push("Gulim");
		else if (norm === "돋움" || norm === "돋움체") extras.push("Dotum");
		else if (norm === "나눔고딕") extras.push("NanumGothic");
		fontFamily = buildFontStack([...extras, ...KO_SANS_FALLBACK]);
	} else if (
		norm === "바탕" || norm === "바탕체" || norm === "batang" || norm === "batangche" ||
		norm === "궁서" || norm === "궁서체" || norm === "gungsuh" || norm === "gungso" ||
		norm === "applemyungjo" || norm === "애플명조" ||
		norm === "나눔명조" || norm === "nanummyeongjo" || norm === "nanum myeongjo" ||
		norm === "noto serif kr"
	) {
		const extras: string[] = [base];
		if (norm === "궁서" || norm === "궁서체") extras.push("Gungsuh");
		else if (norm === "나눔명조") extras.push("NanumMyeongjo");
		fontFamily = buildFontStack([...extras, ...KO_SERIF_FALLBACK]);
	} else {
		fontFamily = base !== trimmed
			? buildFontStack([trimmed, base])
			: formatFontToken(base) || "sans-serif";
	}

	return { fontFamily, weight: finalWeight, italic: finalItalic };
}

export function resolveLegacySymbolText(clean: string, faceName: string): { fontFamily: string; innerMarkup: string } {
	const normFace = faceName.trim().toLowerCase().replace(/\s+/g, " ");
	const unicodeStack = normFace === "symbol" || normFace === "mt extra" || normFace === "mtextra"
		? UNICODE_MATH_SYMBOL_STACK
		: UNICODE_SYMBOL_STACK;
	const segments: Array<{ text: string; legacy: boolean }> = [];
	let hasMapped = false;
	let hasLegacy = false;

	for (const ch of clean) {
		const cp = ch.codePointAt(0);
		if (cp === undefined) continue;
		const mapped = mapSymbolFontText(ch, faceName);
		let keepLegacy = false;
		if (mapped !== ch) {
			hasMapped = true;
		} else if (cp >= 0x20 && cp <= 0xff) {
			const pua = String.fromCharCode(0xf000 + cp);
			if (mapSymbolFontText(pua, faceName) !== pua) {
				hasMapped = true;
			} else {
				keepLegacy = true;
			}
		} else if (cp >= 0xf000 && cp <= 0xf0ff) {
			keepLegacy = true;
		}
		if (keepLegacy) hasLegacy = true;
		const outChar = keepLegacy ? ch : mapped;
		const last = segments[segments.length - 1];
		if (last && last.legacy === keepLegacy) last.text += outChar;
		else segments.push({ text: outChar, legacy: keepLegacy });
	}

	const origFont = formatFontToken(faceName) || faceName;
	if (!hasMapped) return { fontFamily: origFont, innerMarkup: escXml(clean, false) };
	if (!hasLegacy) return { fontFamily: unicodeStack, innerMarkup: escXml(segments.map((s) => s.text).join(""), false) };
	const origAttr = escXml(origFont, true);
	const innerMarkup = segments
		.map((s) => (s.legacy ? `<tspan font-family="${origAttr}">${escXml(s.text, false)}</tspan>` : escXml(s.text, false)))
		.join("");
	return { fontFamily: unicodeStack, innerMarkup };
}

// --- SVG Paint, Clip, Geometry & Text Formatting Helpers ---

export function syncSvgClipGroups(activeClips: string[], targetClips: readonly string[], body: string[]): string[] {
	if (activeClips.length === 0 && targetClips.length === 0) return activeClips;
	let common = 0;
	while (common < activeClips.length && common < targetClips.length && activeClips[common] === targetClips[common]) {
		common++;
	}
	for (let i = activeClips.length - 1; i >= common; i--) body.push("</g>");
	for (let i = common; i < targetClips.length; i++) {
		const cid = targetClips[i];
		if (cid) body.push(`<g clip-path="url(#${cid})">`);
	}
	return [...targetClips];
}

export function formatGdiPaintAttrs(
	dc: GdiDc,
	t: EmfAffine,
	devToSvg: EmfAffine,
	fill: boolean,
	stroke: boolean,
	fillRule: boolean
): string | null {
	const hasF = fill && !dc.brush.isNull;
	const hasS = stroke && !dc.pen.isNull;
	if (!hasF && !hasS) return null;
	let a = hasF
		? ` fill="${dc.brush.color}"${fillRule ? ` fill-rule="${dc.polyFillMode === 2 ? "nonzero" : "evenodd"}"` : ""}`
		: ` fill="none"`;
	if (hasS) {
		const avgSc = (Math.hypot(t.m11, t.m12) + Math.hypot(t.m21, t.m22)) / 2;
		const devSc = (Math.abs(devToSvg.m11) + Math.abs(devToSvg.m22)) / 2;
		const sw = Math.max(0.25, dc.pen.width <= 0 || (!dc.pen.isGeometric && dc.pen.width <= 1) ? Math.max(0.5, devSc) : dc.pen.width * avgSc);
		a += ` stroke="${dc.pen.color}" stroke-width="${fmtNum(sw)}"`;
		if (dc.pen.lineCap !== "butt") a += ` stroke-linecap="${dc.pen.lineCap}"`;
		if (dc.pen.lineJoin !== "miter") a += ` stroke-linejoin="${dc.pen.lineJoin}"`;
		const pat = DASH_PATTERNS[dc.pen.style];
		if (pat) a += ` stroke-dasharray="${pat.map((m) => fmtNum(Math.max(1, sw) * m)).join(" ")}"`;
		else if (dc.pen.style === 7 && dc.pen.dashEntries?.length) {
			a += ` stroke-dasharray="${dc.pen.dashEntries.map((d) => fmtNum(Math.max(0.5, d * avgSc))).join(" ")}"`;
		}
	}
	return a;
}

export function buildGdiRoundedRectPathD(rx: number, ry: number, rw: number, rh: number, crx: number, cry: number): string {
	const kx = crx * 0.55228475;
	const ky = cry * 0.55228475;
	return (
		`M${fmtNum(rx + crx)} ${fmtNum(ry)}L${fmtNum(rx + rw - crx)} ${fmtNum(ry)}` +
		`C${fmtNum(rx + rw - crx + kx)} ${fmtNum(ry)} ${fmtNum(rx + rw)} ${fmtNum(ry + cry - ky)} ${fmtNum(rx + rw)} ${fmtNum(ry + cry)}` +
		`L${fmtNum(rx + rw)} ${fmtNum(ry + rh - cry)}C${fmtNum(rx + rw)} ${fmtNum(ry + rh - cry + ky)} ${fmtNum(rx + rw - crx + kx)} ${fmtNum(ry + rh)} ${fmtNum(rx + rw - crx)} ${fmtNum(ry + rh)}` +
		`L${fmtNum(rx + crx)} ${fmtNum(ry + rh)}C${fmtNum(rx + crx - kx)} ${fmtNum(ry + rh)} ${fmtNum(rx)} ${fmtNum(ry + rh - cry + ky)} ${fmtNum(rx)} ${fmtNum(ry + rh - cry)}` +
		`L${fmtNum(rx)} ${fmtNum(ry + cry)}C${fmtNum(rx)} ${fmtNum(ry + cry - ky)} ${fmtNum(rx + crx - kx)} ${fmtNum(ry)} ${fmtNum(rx + crx)} ${fmtNum(ry)}Z`
	);
}

export function buildGdiEllipsePathD(t: EmfAffine, cxL: number, cyL: number, rxL: number, ryL: number): string {
	const k = 0.55228475;
	const pt = (ux: number, uy: number): string => {
		const [sx, sy] = applyMat(t, cxL + ux * rxL, cyL + uy * ryL);
		return `${fmtNum(sx)} ${fmtNum(sy)}`;
	};
	return `M${pt(1, 0)}C${pt(1, k)} ${pt(k, 1)} ${pt(0, 1)}C${pt(-k, 1)} ${pt(-1, k)} ${pt(-1, 0)}C${pt(-1, -k)} ${pt(-k, -1)} ${pt(0, -1)}C${pt(k, -1)} ${pt(1, -k)} ${pt(1, 0)}Z`;
}

export function formatGdiExtTextSvg(
	dc: GdiDc,
	t: EmfAffine,
	refX: number,
	refY: number,
	clean: string,
	isLegacySym: boolean
): string {
	const [sx, sy] = applyMat(t, refX, refY);
	const scX = Math.hypot(t.m11, t.m12);
	const scY = Math.hypot(t.m21, t.m22);
	const fs = Math.max(1, dc.font.height * (scY > 0 ? scY : scX || 1));
	const hA = dc.textAlign & 6;
	const vA = dc.textAlign & 24;
	const anchor = hA === 2 ? ' text-anchor="end"' : hA === 6 ? ' text-anchor="middle"' : "";
	const base = vA === 24 ? ' dominant-baseline="alphabetic"' : vA === 8 ? ' dominant-baseline="text-after-edge"' : ' dominant-baseline="text-before-edge"';
	const resolvedFont = isLegacySym
		? { fontFamily: "", weight: dc.font.weight, italic: dc.font.italic }
		: resolveEmfSvgFont(dc.font.faceName, dc.font.weight, dc.font.italic);
	const symRes = isLegacySym ? resolveLegacySymbolText(clean, dc.font.faceName) : null;
	const fontFamily = symRes ? symRes.fontFamily : resolvedFont.fontFamily;
	const textContentMarkup = symRes ? symRes.innerMarkup : escXml(clean, false);
	const normWt = resolvedFont.weight >= 600 || (resolvedFont.weight > 0 && resolvedFont.weight <= 300)
		? Math.min(900, Math.max(100, Math.round(resolvedFont.weight / 100) * 100))
		: 0;
	const wt = normWt ? ` font-weight="${normWt}"` : "";
	const it = resolvedFont.italic ? ' font-style="italic"' : "";
	const deco = dc.font.underline && dc.font.strikeOut
		? ' text-decoration="underline line-through"'
		: dc.font.underline ? ' text-decoration="underline"'
			: dc.font.strikeOut ? ' text-decoration="line-through"' : "";
	const rot = (Math.abs(t.m12) > 1e-6 || Math.abs(t.m21) > 1e-6 ? (Math.atan2(t.m12, t.m11) * 180) / Math.PI : 0) - dc.font.escapement / 10;
	const xfs: string[] = [];
	if (Math.abs(rot) > 0.05) xfs.push(`rotate(${fmtNum(rot)} ${fmtNum(sx)} ${fmtNum(sy)})`);
	if (scY > 0 && Math.abs(scX / scY - 1) > 0.05) {
		xfs.push(`translate(${fmtNum(sx)} ${fmtNum(sy)}) scale(${fmtNum(scX / scY)} 1) translate(${fmtNum(-sx)} ${fmtNum(-sy)})`);
	}
	return `<text x="${fmtNum(sx)}" y="${fmtNum(sy)}" fill="${dc.textColor}" font-family="${escXml(fontFamily, true)}" font-size="${fmtNum(fs)}"${wt}${it}${deco}${anchor}${base}${xfs.length ? ` transform="${xfs.join(" ")}"` : ""}>${textContentMarkup}</text>`;
}
