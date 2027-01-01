import { isLegacySymbolFont } from "../ooxml/symbol-font-unicode";
import { decodeEmfPlusImageObject, type DetectedRasterImage } from "./emf-extended";
import {
	applyMat,
	buildGdiEllipsePathD,
	escXml,
	fmtNum,
	ID_MAT,
	mulMat,
	resolveEmfSvgFont,
	resolveLegacySymbolText,
	rgbHex,
	stripCtrlChars,
	type EmfAffine,
} from "./emf-gdi-state";

export const MAX_DRAWABLES = 50_000;
export const MAX_POINTS = 100_000;
export const MAX_RECTS = 20_000;
export const MAX_STRING_CHARS = 32_768;
export const MAX_STATE_DEPTH = 256;
export const MAX_CLIP_COMBINED_LEN = 262_144;

export const PEN_DASH_PATTERNS: Readonly<Record<number, readonly number[]>> = {
	1: [3, 1],
	2: [1, 1],
	3: [3, 1, 1, 1],
	4: [3, 1, 1, 1, 1, 1],
};

export const EMFPLUS_REC = {
	HEADER: 0x4001,
	EOF: 0x4002,
	OBJECT: 0x4008,
	CLEAR: 0x4009,
	FILL_RECTS: 0x400a,
	DRAW_RECTS: 0x400b,
	FILL_POLYGON: 0x400c,
	DRAW_LINES: 0x400d,
	FILL_ELLIPSE: 0x400e,
	DRAW_ELLIPSE: 0x400f,
	FILL_PIE: 0x4010,
	DRAW_PIE: 0x4011,
	DRAW_ARC: 0x4012,
	FILL_PATH: 0x4014,
	DRAW_PATH: 0x4015,
	FILL_CLOSED_CURVE: 0x4016,
	DRAW_CLOSED_CURVE: 0x4017,
	DRAW_CURVE: 0x4018,
	DRAW_BEZIERS: 0x4019,
	DRAW_IMAGE: 0x401a,
	DRAW_IMAGE_POINTS: 0x401b,
	DRAW_STRING: 0x401c,
	SAVE: 0x4025,
	RESTORE: 0x4026,
	BEGIN_CONTAINER: 0x4027,
	BEGIN_CONTAINER_NO_PARAMS: 0x4028,
	END_CONTAINER: 0x4029,
	SET_WORLD_TRANSFORM: 0x402a,
	RESET_WORLD_TRANSFORM: 0x402b,
	MULTIPLY_WORLD_TRANSFORM: 0x402c,
	TRANSLATE_WORLD_TRANSFORM: 0x402d,
	SCALE_WORLD_TRANSFORM: 0x402e,
	ROTATE_WORLD_TRANSFORM: 0x402f,
	SET_PAGE_TRANSFORM: 0x4030,
	RESET_CLIP: 0x4031,
	SET_CLIP_RECT: 0x4032,
	SET_CLIP_PATH: 0x4033,
	DRAW_DRIVER_STRING: 0x4036,
} as const;

export const EMFPLUS_OBJ = {
	BRUSH: 1,
	PEN: 2,
	PATH: 3,
	IMAGE: 5,
	FONT: 6,
	STRING_FORMAT: 7,
} as const;

export interface ParsedArgb {
	hex: string;
	alpha: number;
}

export interface GradientStop {
	offset: number;
	color: ParsedArgb;
}

export type EmfPlusBrush =
	| { kind: "brush"; brushType: "solid"; color: ParsedArgb }
	| {
		kind: "brush";
		brushType: "linearGradient";
		rx: number;
		ry: number;
		rw: number;
		rh: number;
		wrapMode: number;
		transform?: EmfAffine;
		stops: GradientStop[];
	};

export interface EmfPlusPen {
	kind: "pen";
	width: number;
	unit: number;
	lineCap: "butt" | "square" | "round";
	lineJoin: "miter" | "bevel" | "round";
	miterLimit?: number;
	lineStyle: number;
	dashOffset: number;
	dashArray?: number[];
	brush: EmfPlusBrush;
}

export interface EmfPlusPath {
	kind: "path";
	points: Array<[number, number]>;
	types: Uint8Array;
}

export interface EmfPlusImageObj {
	kind: "image";
	raster: DetectedRasterImage;
	dataUri?: string;
}

export interface EmfPlusFont {
	kind: "font";
	emSize: number;
	sizeUnit: number;
	bold: boolean;
	italic: boolean;
	underline: boolean;
	strikeout: boolean;
	familyName: string;
}

export interface EmfPlusStringFormat {
	kind: "stringFormat";
	flags: number;
	alignment: number;
	lineAlignment: number;
}

export type EmfPlusObject =
	| EmfPlusBrush
	| EmfPlusPen
	| EmfPlusPath
	| EmfPlusImageObj
	| EmfPlusFont
	| EmfPlusStringFormat;

export interface EmfPlusState {
	world: EmfAffine;
	baseMat: EmfAffine;
	pageUnit: number;
	pageScale: number;
	clipIds: string[];
	clipEmpty: boolean;
}

export interface ParsedDrawImagePayload {
	img: EmfPlusImageObj;
	srcUnit: number;
	sx: number;
	sy: number;
	sw: number;
	sh: number;
	p0: [number, number];
	p1: [number, number];
	p2: [number, number];
}

export interface ParsedDrawStringPayload {
	font: EmfPlusFont;
	brush: EmfPlusBrush;
	sf: EmfPlusStringFormat | null;
	layout: [number, number, number, number];
	clean: string;
}

export interface ParsedDrawDriverStringPayload {
	font: EmfPlusFont;
	brush: EmfPlusBrush;
	driverMat: EmfAffine;
	realizedAdvance: boolean;
	glyphCount: number;
	rawChars: string[];
	clean: string;
	posOff: number;
	gx0: number;
	gy0: number;
}

export const DEFAULT_EMFPLUS_FONT: EmfPlusFont = {
	kind: "font",
	emSize: 12,
	sizeUnit: 2,
	bold: false,
	italic: false,
	underline: false,
	strikeout: false,
	familyName: "sans-serif",
};

// --- Color, Opacity & State Helpers ---

export function parseArgb(argb: number): ParsedArgb {
	const a = (argb >>> 24) & 0xff;
	const r = (argb >>> 16) & 0xff;
	const g = (argb >>> 8) & 0xff;
	const b = argb & 0xff;
	return { hex: rgbHex(r, g, b), alpha: a / 255 };
}

export function fmtOpacity(alpha: number): string {
	const r = Math.round(Math.max(0, Math.min(1, alpha)) * 1000) / 1000;
	return String(r);
}

export function lerpArgb(c0: number, c1: number, t: number): ParsedArgb {
	const f = Math.max(0, Math.min(1, t));
	const a = Math.round(((c0 >>> 24) & 0xff) * (1 - f) + ((c1 >>> 24) & 0xff) * f);
	const r = Math.round(((c0 >>> 16) & 0xff) * (1 - f) + ((c1 >>> 16) & 0xff) * f);
	const g = Math.round(((c0 >>> 8) & 0xff) * (1 - f) + ((c1 >>> 8) & 0xff) * f);
	const b = Math.round((c0 & 0xff) * (1 - f) + (c1 & 0xff) * f);
	return { hex: rgbHex(r, g, b), alpha: a / 255 };
}

export function createInitialEmfPlusState(): EmfPlusState {
	return {
		world: { ...ID_MAT },
		baseMat: { ...ID_MAT },
		pageUnit: 2,
		pageScale: 1,
		clipIds: [],
		clipEmpty: false,
	};
}

export function cloneEmfPlusState(st: EmfPlusState): EmfPlusState {
	return {
		world: { ...st.world },
		baseMat: { ...st.baseMat },
		pageUnit: st.pageUnit,
		pageScale: st.pageScale,
		clipIds: [...st.clipIds],
		clipEmpty: st.clipEmpty,
	};
}

export function resolveEmfPlusBrush(
	flags: number,
	brushIdOrColor: number,
	objects: ReadonlyMap<number, EmfPlusObject>
): EmfPlusBrush | null {
	if ((flags & 0x8000) !== 0) {
		return { kind: "brush", brushType: "solid", color: parseArgb(brushIdOrColor) };
	}
	const obj = objects.get(brushIdOrColor & 0xff);
	return obj?.kind === "brush" ? obj : null;
}

export function resolveEmfPlusFont(flags: number, objects: ReadonlyMap<number, EmfPlusObject>): EmfPlusFont {
	const fontObj = objects.get(flags & 0xff);
	return fontObj?.kind === "font" ? fontObj : DEFAULT_EMFPLUS_FONT;
}

// --- Binary Stream Readers ---

export function readAffine(dv: DataView, off: number): EmfAffine | null {
	if (off + 24 > dv.byteLength) return null;
	const m11 = dv.getFloat32(off, true);
	const m12 = dv.getFloat32(off + 4, true);
	const m21 = dv.getFloat32(off + 8, true);
	const m22 = dv.getFloat32(off + 12, true);
	const dx = dv.getFloat32(off + 16, true);
	const dy = dv.getFloat32(off + 20, true);
	if (!Number.isFinite(m11) || !Number.isFinite(m12) || !Number.isFinite(m21) ||
		!Number.isFinite(m22) || !Number.isFinite(dx) || !Number.isFinite(dy)) return null;
	return { m11, m12, m21, m22, dx, dy };
}

export function readRelInt(data: Uint8Array, pos: number): [number, number] | null {
	if (pos >= data.byteLength) return null;
	const b0 = data[pos] ?? 0;
	if ((b0 & 0x80) === 0) return [(b0 & 0x40) !== 0 ? (b0 | ~0x7f) : (b0 & 0x7f), pos + 1];
	if (pos + 1 >= data.byteLength) return null;
	const v15 = ((b0 & 0x7f) << 8) | (data[pos + 1] ?? 0);
	return [(v15 & 0x4000) !== 0 ? (v15 | ~0x7fff) : v15, pos + 2];
}

export function readPoints(
	data: Uint8Array,
	dv: DataView,
	off: number,
	count: number,
	flags: number
): { points: Array<[number, number]>; nextOff: number } | null {
	if (count <= 0 || count > MAX_POINTS) return null;
	const points: Array<[number, number]> = [];
	if ((flags & 0x0800) !== 0) {
		let curX = 0, curY = 0, pos = off;
		for (let i = 0; i < count; i++) {
			const rx = readRelInt(data, pos);
			if (!rx) break;
			const ry = readRelInt(data, rx[1]);
			if (!ry) break;
			curX += rx[0];
			curY += ry[0];
			pos = ry[1];
			points.push([curX, curY]);
		}
		return points.length > 0 ? { points, nextOff: pos } : null;
	}
	if ((flags & 0x4000) !== 0) {
		const n = Math.min(count, Math.max(0, Math.floor((data.byteLength - off) / 4)));
		for (let i = 0; i < n; i++) {
			const p = off + i * 4;
			points.push([dv.getInt16(p, true), dv.getInt16(p + 2, true)]);
		}
		return points.length > 0 ? { points, nextOff: off + n * 4 } : null;
	}
	const n = Math.min(count, Math.max(0, Math.floor((data.byteLength - off) / 8)));
	for (let i = 0; i < n; i++) {
		const p = off + i * 8;
		const x = dv.getFloat32(p, true);
		const y = dv.getFloat32(p + 4, true);
		if (!Number.isFinite(x) || !Number.isFinite(y)) return null;
		points.push([x, y]);
	}
	return points.length > 0 ? { points, nextOff: off + n * 8 } : null;
}

export function readRect(dv: DataView, off: number, compressed: boolean): [number, number, number, number] | null {
	if (compressed) {
		if (off + 8 > dv.byteLength) return null;
		return [dv.getInt16(off, true), dv.getInt16(off + 2, true), dv.getInt16(off + 4, true), dv.getInt16(off + 6, true)];
	}
	if (off + 16 > dv.byteLength) return null;
	const [x, y, w, h] = [dv.getFloat32(off, true), dv.getFloat32(off + 4, true), dv.getFloat32(off + 8, true), dv.getFloat32(off + 12, true)];
	if (!Number.isFinite(x) || !Number.isFinite(y) || !Number.isFinite(w) || !Number.isFinite(h)) return null;
	return [x, y, w, h];
}

export function decodeUtf16LeLen(data: Uint8Array, off: number, charCount: number): string {
	const maxChars = Math.min(charCount, MAX_STRING_CHARS, Math.max(0, Math.floor((data.byteLength - off) / 2)));
	let out = "";
	for (let i = 0; i < maxChars; i++) {
		const code = (data[off + i * 2] ?? 0) | ((data[off + i * 2 + 1] ?? 0) << 8);
		if (code !== 0) out += String.fromCharCode(code);
	}
	return out;
}

// --- EMF+ Object Deserializers ---

export function parseEmfPlusBrush(data: Uint8Array, off = 0): EmfPlusBrush | null {
	if (off + 8 > data.byteLength) return null;
	const dv = new DataView(data.buffer, data.byteOffset + off, data.byteLength - off);
	const brushType = dv.getUint32(4, true);
	if (brushType === 0) {
		if (dv.byteLength < 12) return null;
		return { kind: "brush", brushType: "solid", color: parseArgb(dv.getUint32(8, true)) };
	}
	if (brushType === 1) {
		if (dv.byteLength < 20) return null;
		const fore = parseArgb(dv.getUint32(12, true));
		const back = parseArgb(dv.getUint32(16, true));
		return { kind: "brush", brushType: "solid", color: fore.alpha > 0 ? fore : back };
	}
	if (brushType === 3) {
		if (dv.byteLength < 20) return null;
		return { kind: "brush", brushType: "solid", color: parseArgb(dv.getUint32(16, true)) };
	}
	if (brushType === 4) {
		if (dv.byteLength < 48) return null;
		const gFlags = dv.getUint32(8, true);
		const wrapMode = dv.getInt32(12, true);
		const rx = dv.getFloat32(16, true);
		const ry = dv.getFloat32(20, true);
		const rw = dv.getFloat32(24, true);
		const rh = dv.getFloat32(28, true);
		if (!Number.isFinite(rx) || !Number.isFinite(ry) || !Number.isFinite(rw) || !Number.isFinite(rh)) return null;
		const startArgb = dv.getUint32(32, true);
		const endArgb = dv.getUint32(36, true);
		let pos = 48;
		let transform: EmfAffine | undefined;
		if ((gFlags & 0x02) !== 0 && pos + 24 <= dv.byteLength) {
			transform = readAffine(dv, pos) ?? undefined;
			pos += 24;
		}
		let stops: GradientStop[] = [
			{ offset: 0, color: parseArgb(startArgb) },
			{ offset: 1, color: parseArgb(endArgb) },
		];
		if ((gFlags & 0x04) !== 0 && pos + 4 <= dv.byteLength) {
			const count = dv.getUint32(pos, true);
			pos += 4;
			if (count >= 2 && count <= 256 && pos + count * 8 <= dv.byteLength) {
				const parsed: GradientStop[] = [];
				const colorsOff = pos + count * 4;
				for (let i = 0; i < count; i++) {
					const stopPos = dv.getFloat32(pos + i * 4, true);
					const stopCol = dv.getUint32(colorsOff + i * 4, true);
					if (Number.isFinite(stopPos)) {
						parsed.push({ offset: Math.max(0, Math.min(1, stopPos)), color: parseArgb(stopCol) });
					}
				}
				if (parsed.length >= 2) stops = parsed;
			}
		} else if ((gFlags & 0x08) !== 0 && pos + 4 <= dv.byteLength) {
			const count = dv.getUint32(pos, true);
			pos += 4;
			if (count >= 2 && count <= 256 && pos + count * 8 <= dv.byteLength) {
				const parsed: GradientStop[] = [];
				const factorsOff = pos + count * 4;
				for (let i = 0; i < count; i++) {
					const stopPos = dv.getFloat32(pos + i * 4, true);
					const factor = dv.getFloat32(factorsOff + i * 4, true);
					if (Number.isFinite(stopPos) && Number.isFinite(factor)) {
						parsed.push({ offset: Math.max(0, Math.min(1, stopPos)), color: lerpArgb(startArgb, endArgb, factor) });
					}
				}
				if (parsed.length >= 2) stops = parsed;
			}
		}
		return { kind: "brush", brushType: "linearGradient", rx, ry, rw, rh, wrapMode, transform, stops };
	}
	return null;
}

function mapLineCap(cap: number): "butt" | "square" | "round" {
	return cap === 1 ? "square" : cap === 2 ? "round" : "butt";
}

export function parseEmfPlusPen(data: Uint8Array): EmfPlusPen | null {
	if (data.byteLength < 28) return null;
	const dv = new DataView(data.buffer, data.byteOffset, data.byteLength);
	const penFlags = dv.getUint32(8, true);
	const penUnit = dv.getUint32(12, true);
	const rawWidth = dv.getFloat32(16, true);
	const width = Number.isFinite(rawWidth) && rawWidth >= 0 ? rawWidth : 1;

	let pos = 20;
	let lineCap: "butt" | "square" | "round" = "butt";
	let hasStartCap = false;
	let lineJoin: "miter" | "bevel" | "round" = "miter";
	let miterLimit: number | undefined;
	let lineStyle = 0;
	let dashOffset = 0;
	let dashArray: number[] | undefined;

	if ((penFlags & 0x0001) !== 0) pos += 24; // PenDataTransform
	if ((penFlags & 0x0002) !== 0 && pos + 4 <= data.byteLength) {
		lineCap = mapLineCap(dv.getInt32(pos, true));
		hasStartCap = true;
		pos += 4;
	}
	if ((penFlags & 0x0004) !== 0 && pos + 4 <= data.byteLength) {
		if (!hasStartCap) lineCap = mapLineCap(dv.getInt32(pos, true));
		pos += 4;
	}
	if ((penFlags & 0x0008) !== 0 && pos + 4 <= data.byteLength) {
		const j = dv.getInt32(pos, true);
		lineJoin = j === 1 ? "bevel" : j === 2 ? "round" : "miter";
		pos += 4;
	}
	if ((penFlags & 0x0010) !== 0 && pos + 4 <= data.byteLength) {
		const ml = dv.getFloat32(pos, true);
		if (Number.isFinite(ml) && ml >= 1) miterLimit = ml;
		pos += 4;
	}
	if ((penFlags & 0x0020) !== 0 && pos + 4 <= data.byteLength) {
		lineStyle = dv.getInt32(pos, true);
		pos += 4;
	}
	if ((penFlags & 0x0040) !== 0) pos += 4; // PenDataDashedLineCap
	if ((penFlags & 0x0080) !== 0 && pos + 4 <= data.byteLength) {
		const offVal = dv.getFloat32(pos, true);
		if (Number.isFinite(offVal)) dashOffset = offVal;
		pos += 4;
	}
	if ((penFlags & 0x0100) !== 0 && pos + 4 <= data.byteLength) {
		const count = dv.getUint32(pos, true);
		pos += 4;
		if (count > 0 && count <= 64 && pos + count * 4 <= data.byteLength) {
			const arr: number[] = [];
			for (let i = 0; i < count; i++) {
				const v = dv.getFloat32(pos + i * 4, true);
				if (Number.isFinite(v) && v >= 0) arr.push(v);
			}
			if (arr.length > 0) dashArray = arr;
		}
		pos += Math.min(count, Math.floor((data.byteLength - pos) / 4)) * 4;
	}
	if ((penFlags & 0x0200) !== 0) pos += 4; // PenDataNonCenter
	if ((penFlags & 0x0400) !== 0 && pos + 4 <= data.byteLength) {
		const count = dv.getUint32(pos, true);
		pos += 4 + count * 4;
	}
	if ((penFlags & 0x0800) !== 0 && pos + 4 <= data.byteLength) {
		const size = dv.getUint32(pos, true);
		pos += 4 + size;
	}
	if ((penFlags & 0x1000) !== 0 && pos + 4 <= data.byteLength) {
		const size = dv.getUint32(pos, true);
		pos += 4 + size;
	}

	const brush = parseEmfPlusBrush(data, pos);
	if (!brush) return null;
	return { kind: "pen", width, unit: penUnit, lineCap, lineJoin, miterLimit, lineStyle, dashOffset, dashArray, brush };
}

export function parseEmfPlusPath(data: Uint8Array): EmfPlusPath | null {
	if (data.byteLength < 12) return null;
	const dv = new DataView(data.buffer, data.byteOffset, data.byteLength);
	const count = dv.getUint32(4, true);
	const pathFlags = dv.getUint32(8, true);
	if (count === 0 || count > MAX_POINTS) return null;
	const res = readPoints(data, dv, 12, count, pathFlags);
	if (!res || res.points.length === 0) return null;

	const ptCount = res.points.length;
	const types = new Uint8Array(ptCount);
	let tPos = res.nextOff;
	if ((pathFlags & 0x0800) !== 0) {
		let idx = 0;
		while (idx < ptCount && tPos + 2 <= data.byteLength) {
			const runByte = data[tPos] ?? 0;
			const typeByte = data[tPos + 1] ?? 0;
			tPos += 2;
			const runLen = runByte & 0x3f;
			if (runLen === 0) break;
			const end = Math.min(ptCount, idx + runLen);
			types.fill(typeByte, idx, end);
			idx = end;
		}
	} else {
		const avail = Math.min(ptCount, Math.max(0, data.byteLength - tPos));
		types.set(data.subarray(tPos, tPos + avail), 0);
	}
	return { kind: "path", points: res.points, types };
}

export function parseEmfPlusImage(data: Uint8Array): EmfPlusImageObj | null {
	const raster = decodeEmfPlusImageObject(data);
	return raster ? { kind: "image", raster } : null;
}

export function parseEmfPlusFont(data: Uint8Array): EmfPlusFont | null {
	if (data.byteLength < 24) return null;
	const dv = new DataView(data.buffer, data.byteOffset, data.byteLength);
	const rawSize = dv.getFloat32(4, true);
	const emSize = Number.isFinite(rawSize) && rawSize > 0 ? rawSize : 12;
	const sizeUnit = dv.getUint32(8, true);
	const styleFlags = dv.getInt32(12, true);
	const nameLen = dv.getUint32(20, true);
	const familyName = decodeUtf16LeLen(data, 24, Math.min(nameLen, 256)).trim() || "sans-serif";
	return {
		kind: "font",
		emSize,
		sizeUnit,
		bold: (styleFlags & 1) !== 0,
		italic: (styleFlags & 2) !== 0,
		underline: (styleFlags & 4) !== 0,
		strikeout: (styleFlags & 8) !== 0,
		familyName,
	};
}

export function parseEmfPlusStringFormat(data: Uint8Array): EmfPlusStringFormat | null {
	if (data.byteLength < 16) return null;
	const dv = new DataView(data.buffer, data.byteOffset, data.byteLength);
	return {
		kind: "stringFormat",
		flags: dv.getUint32(4, true),
		alignment: dv.getUint32(12, true),
		lineAlignment: data.byteLength >= 20 ? dv.getUint32(16, true) : 0,
	};
}

export function parseEmfPlusObject(type: number, data: Uint8Array): EmfPlusObject | null {
	switch (type) {
		case EMFPLUS_OBJ.BRUSH: return parseEmfPlusBrush(data, 0);
		case EMFPLUS_OBJ.PEN: return parseEmfPlusPen(data);
		case EMFPLUS_OBJ.PATH: return parseEmfPlusPath(data);
		case EMFPLUS_OBJ.IMAGE: return parseEmfPlusImage(data);
		case EMFPLUS_OBJ.FONT: return parseEmfPlusFont(data);
		case EMFPLUS_OBJ.STRING_FORMAT: return parseEmfPlusStringFormat(data);
		default: return null;
	}
}

// --- Record Payload Parsers & Transform Operations ---

export function parseDrawImageRecord(
	slice: Uint8Array,
	dv: DataView,
	flags: number,
	objects: ReadonlyMap<number, EmfPlusObject>
): ParsedDrawImagePayload | null {
	if (slice.byteLength < 32) return null;
	const imgObj = objects.get(flags & 0xff);
	if (imgObj?.kind !== "image") return null;
	const srcUnit = dv.getUint32(4, true);
	const [sx, sy, sw, sh] = [dv.getFloat32(8, true), dv.getFloat32(12, true), dv.getFloat32(16, true), dv.getFloat32(20, true)];
	const dest = readRect(dv, 24, (flags & 0x4000) !== 0);
	if (!dest) return null;
	const [dx, dy, dw, dh] = dest;
	return { img: imgObj, srcUnit, sx, sy, sw, sh, p0: [dx, dy], p1: [dx + dw, dy], p2: [dx, dy + dh] };
}

export function parseDrawImagePointsRecord(
	slice: Uint8Array,
	dv: DataView,
	flags: number,
	objects: ReadonlyMap<number, EmfPlusObject>
): ParsedDrawImagePayload | null {
	if (slice.byteLength < 28) return null;
	const imgObj = objects.get(flags & 0xff);
	if (imgObj?.kind !== "image" || dv.getUint32(24, true) !== 3) return null;
	const srcUnit = dv.getUint32(4, true);
	const [sx, sy, sw, sh] = [dv.getFloat32(8, true), dv.getFloat32(12, true), dv.getFloat32(16, true), dv.getFloat32(20, true)];
	const pts = readPoints(slice, dv, 28, 3, flags)?.points;
	if (!pts || pts.length !== 3) return null;
	return { img: imgObj, srcUnit, sx, sy, sw, sh, p0: pts[0]!, p1: pts[1]!, p2: pts[2]! };
}

export function parseDrawStringRecord(
	slice: Uint8Array,
	dv: DataView,
	flags: number,
	objects: ReadonlyMap<number, EmfPlusObject>
): ParsedDrawStringPayload | null {
	if (slice.byteLength < 28) return null;
	const font = resolveEmfPlusFont(flags, objects);
	const brush = resolveEmfPlusBrush(flags, dv.getUint32(0, true), objects);
	const fmtId = dv.getUint32(4, true);
	const sfObj = fmtId < 256 ? objects.get(fmtId) : undefined;
	const sf = sfObj?.kind === "stringFormat" ? sfObj : null;
	const charLen = dv.getUint32(8, true);
	const layout = readRect(dv, 12, false);
	if (!brush || !layout || charLen <= 0) return null;
	const clean = stripCtrlChars(decodeUtf16LeLen(slice, 28, charLen));
	if (!clean) return null;
	return { font, brush, sf, layout, clean };
}

export function parseDrawDriverStringRecord(
	slice: Uint8Array,
	dv: DataView,
	flags: number,
	objects: ReadonlyMap<number, EmfPlusObject>
): ParsedDrawDriverStringPayload | null {
	if (slice.byteLength < 16) return null;
	const opts = dv.getUint32(4, true);
	// Bit 0 (CmapLookup) must be set; otherwise Glyphs are raw font glyph indices
	if ((opts & 0x01) === 0) return null;
	const matrixPresent = dv.getUint32(8, true) !== 0;
	const glyphCount = dv.getUint32(12, true);
	if (glyphCount === 0 || glyphCount > MAX_STRING_CHARS) return null;
	const realizedAdvance = (opts & 0x04) !== 0;
	const posOff = 16 + glyphCount * 2;
	const matOff = posOff + glyphCount * 8;
	if (matOff + (matrixPresent ? 24 : 0) > slice.byteLength) return null;

	const driverMat = matrixPresent ? (readAffine(dv, matOff) ?? ID_MAT) : ID_MAT;
	const brush = resolveEmfPlusBrush(flags, dv.getUint32(0, true), objects);
	if (!brush) return null;
	const font = resolveEmfPlusFont(flags, objects);

	const rawChars: string[] = [];
	for (let i = 0; i < glyphCount; i++) {
		rawChars.push(String.fromCharCode(dv.getUint16(16 + i * 2, true)));
	}
	const clean = stripCtrlChars(rawChars.join(""));
	if (!clean) return null;

	const gx0 = dv.getFloat32(posOff, true);
	const gy0 = dv.getFloat32(posOff + 4, true);
	if (!Number.isFinite(gx0) || !Number.isFinite(gy0)) return null;
	return { font, brush, driverMat, realizedAdvance, glyphCount, rawChars, clean, posOff, gx0, gy0 };
}

export function applyWorldTransformRecord(
	recType: number,
	flags: number,
	slice: Uint8Array,
	dv: DataView,
	current: EmfAffine
): EmfAffine | null {
	const post = (flags & 0x2000) !== 0;
	switch (recType) {
		case EMFPLUS_REC.SET_WORLD_TRANSFORM:
			return readAffine(dv, 0);
		case EMFPLUS_REC.RESET_WORLD_TRANSFORM:
			return { ...ID_MAT };
		case EMFPLUS_REC.MULTIPLY_WORLD_TRANSFORM: {
			const m = readAffine(dv, 0);
			return m ? (post ? mulMat(current, m) : mulMat(m, current)) : null;
		}
		case EMFPLUS_REC.TRANSLATE_WORLD_TRANSFORM: {
			if (slice.byteLength < 8) return null;
			const dx = dv.getFloat32(0, true), dy = dv.getFloat32(4, true);
			if (!Number.isFinite(dx) || !Number.isFinite(dy)) return null;
			const m: EmfAffine = { m11: 1, m12: 0, m21: 0, m22: 1, dx, dy };
			return post ? mulMat(current, m) : mulMat(m, current);
		}
		case EMFPLUS_REC.SCALE_WORLD_TRANSFORM: {
			if (slice.byteLength < 8) return null;
			const sx = dv.getFloat32(0, true), sy = dv.getFloat32(4, true);
			if (!Number.isFinite(sx) || !Number.isFinite(sy)) return null;
			const m: EmfAffine = { m11: sx, m12: 0, m21: 0, m22: sy, dx: 0, dy: 0 };
			return post ? mulMat(current, m) : mulMat(m, current);
		}
		case EMFPLUS_REC.ROTATE_WORLD_TRANSFORM: {
			if (slice.byteLength < 4) return null;
			const deg = dv.getFloat32(0, true);
			if (!Number.isFinite(deg)) return null;
			const rad = (deg * Math.PI) / 180;
			const [c, s] = [Math.cos(rad), Math.sin(rad)];
			const m: EmfAffine = { m11: c, m12: s, m21: -s, m22: c, dx: 0, dy: 0 };
			return post ? mulMat(current, m) : mulMat(m, current);
		}
		default:
			return null;
	}
}

// --- Pure Path Geometry & Text Layout Builders ---

export const buildEllipsePathD = buildGdiEllipsePathD;

export function buildPathD(path: EmfPlusPath, t: EmfAffine): string {
	const { points, types } = path;
	const segs: string[] = [];
	let i = 0;
	while (i < points.length) {
		const pt = points[i];
		if (!pt) { i++; continue; }
		const tb = types[i] ?? 0;
		const kind = tb & 0x0f;
		const close = (tb & 0x80) !== 0;

		if (kind === 0 || segs.length === 0) {
			const [sx, sy] = applyMat(t, pt[0], pt[1]);
			segs.push(`M${fmtNum(sx)} ${fmtNum(sy)}`);
			if (close) segs.push("Z");
			i++;
		} else if (kind === 3 && i + 2 < points.length) {
			const p1 = pt;
			const p2 = points[i + 1]!;
			const p3 = points[i + 2]!;
			const [x1, y1] = applyMat(t, p1[0], p1[1]);
			const [x2, y2] = applyMat(t, p2[0], p2[1]);
			const [x3, y3] = applyMat(t, p3[0], p3[1]);
			segs.push(`C${fmtNum(x1)} ${fmtNum(y1)} ${fmtNum(x2)} ${fmtNum(y2)} ${fmtNum(x3)} ${fmtNum(y3)}`);
			if (((types[i + 2] ?? 0) & 0x80) !== 0) segs.push("Z");
			i += 3;
		} else {
			const [sx, sy] = applyMat(t, pt[0], pt[1]);
			segs.push(`L${fmtNum(sx)} ${fmtNum(sy)}`);
			if (close) segs.push("Z");
			i++;
		}
	}
	return segs.join("");
}

export function buildArcPathD(
	t: EmfAffine,
	cxL: number,
	cyL: number,
	rxL: number,
	ryL: number,
	startDeg: number,
	sweepDeg: number,
	isPie: boolean
): string {
	if (!Number.isFinite(startDeg) || !Number.isFinite(sweepDeg) || Math.abs(sweepDeg) < 1e-4) return "";
	if (Math.abs(sweepDeg) >= 360) return buildEllipsePathD(t, cxL, cyL, rxL, ryL);
	const segCount = Math.max(1, Math.min(8, Math.ceil(Math.abs(sweepDeg) / 90)));
	const startRad = (startDeg * Math.PI) / 180;
	const stepRad = ((sweepDeg * Math.PI) / 180) / segCount;
	const mapPt = (ux: number, uy: number): string => {
		const [sx, sy] = applyMat(t, cxL + ux * rxL, cyL + uy * ryL);
		return `${fmtNum(sx)} ${fmtNum(sy)}`;
	};

	const segs: string[] = [];
	if (isPie) {
		const [cx, cy] = applyMat(t, cxL, cyL);
		segs.push(`M${fmtNum(cx)} ${fmtNum(cy)}L${mapPt(Math.cos(startRad), Math.sin(startRad))}`);
	} else {
		segs.push(`M${mapPt(Math.cos(startRad), Math.sin(startRad))}`);
	}

	for (let i = 0; i < segCount; i++) {
		const a1 = startRad + i * stepRad;
		const a2 = a1 + stepRad;
		const alpha = (4 / 3) * Math.tan(stepRad / 4);
		const [c1, s1, c2, s2] = [Math.cos(a1), Math.sin(a1), Math.cos(a2), Math.sin(a2)];
		const cp1 = mapPt(c1 - alpha * s1, s1 + alpha * c1);
		const cp2 = mapPt(c2 + alpha * s2, s2 - alpha * c2);
		const end = mapPt(c2, s2);
		segs.push(`C${cp1} ${cp2} ${end}`);
	}
	if (isPie) segs.push("Z");
	return segs.join("");
}

export function buildCardinalSplineD(
	t: EmfAffine,
	pts: ReadonlyArray<[number, number]>,
	tension: number,
	closed: boolean,
	startIdx = 0,
	numSegs?: number
): string {
	const n = pts.length;
	if (n < 2) return "";
	const tau = Number.isFinite(tension) ? tension / 3 : 0.5 / 3;
	const first = Math.max(0, Math.min(n - 1, startIdx));
	const maxSegs = closed ? n : n - 1 - first;
	const count = numSegs !== undefined ? Math.max(0, Math.min(maxSegs, numSegs)) : maxSegs;
	if (count <= 0) return "";

	const getP = (i: number): [number, number] => {
		const idx = closed ? ((i % n) + n) % n : Math.max(0, Math.min(n - 1, i));
		return pts[idx]!;
	};
	const p0 = getP(first);
	const [sx0, sy0] = applyMat(t, p0[0], p0[1]);
	const segs: string[] = [`M${fmtNum(sx0)} ${fmtNum(sy0)}`];

	for (let s = 0; s < count; s++) {
		const i = first + s;
		const pm = getP(i - 1);
		const pa = getP(i);
		const pb = getP(i + 1);
		const pn = getP(i + 2);
		const [c1x, c1y] = applyMat(t, pa[0] + (pb[0] - pm[0]) * tau, pa[1] + (pb[1] - pm[1]) * tau);
		const [c2x, c2y] = applyMat(t, pb[0] - (pn[0] - pa[0]) * tau, pb[1] - (pn[1] - pa[1]) * tau);
		const [ex, ey] = applyMat(t, pb[0], pb[1]);
		segs.push(`C${fmtNum(c1x)} ${fmtNum(c1y)} ${fmtNum(c2x)} ${fmtNum(c2y)} ${fmtNum(ex)} ${fmtNum(ey)}`);
	}
	if (closed) segs.push("Z");
	return segs.join("");
}

export function buildPolyPathD(pts: ReadonlyArray<[number, number]>, t: EmfAffine, closed: boolean): string {
	const d = pts.map((p, idx) => {
		const [sx, sy] = applyMat(t, p[0], p[1]);
		return `${idx === 0 ? "M" : "L"}${fmtNum(sx)} ${fmtNum(sy)}`;
	}).join("");
	return closed ? `${d}Z` : d;
}

export function buildBezierPathD(pts: ReadonlyArray<[number, number]>, t: EmfAffine): string {
	if (pts.length < 4) return "";
	const p0 = pts[0]!;
	const [sx0, sy0] = applyMat(t, p0[0], p0[1]);
	const segs: string[] = [`M${fmtNum(sx0)} ${fmtNum(sy0)}`];
	for (let i = 1; i + 2 < pts.length; i += 3) {
		const [x1, y1] = applyMat(t, pts[i]![0], pts[i]![1]);
		const [x2, y2] = applyMat(t, pts[i + 1]![0], pts[i + 1]![1]);
		const [x3, y3] = applyMat(t, pts[i + 2]![0], pts[i + 2]![1]);
		segs.push(`C${fmtNum(x1)} ${fmtNum(y1)} ${fmtNum(x2)} ${fmtNum(y2)} ${fmtNum(x3)} ${fmtNum(y3)}`);
	}
	return segs.length > 1 ? segs.join("") : "";
}

export function buildRectOrQuadMarkup(
	rect: [number, number, number, number],
	t: EmfAffine,
	paintAttrs: string
): string | null {
	const [x, y, w, h] = rect;
	if (Math.abs(w) < 1e-6 || Math.abs(h) < 1e-6) return null;
	if (Math.abs(t.m12) < 1e-6 && Math.abs(t.m21) < 1e-6) {
		const [x0, y0] = applyMat(t, x, y);
		const [x2, y2] = applyMat(t, x + w, y + h);
		const rw = Math.abs(x2 - x0), rh = Math.abs(y2 - y0);
		return rw > 0 && rh > 0
			? `<rect x="${fmtNum(Math.min(x0, x2))}" y="${fmtNum(Math.min(y0, y2))}" width="${fmtNum(rw)}" height="${fmtNum(rh)}"${paintAttrs}/>`
			: null;
	}
	const [x0, y0] = applyMat(t, x, y);
	const [x1, y1] = applyMat(t, x + w, y);
	const [x2, y2] = applyMat(t, x + w, y + h);
	const [x3, y3] = applyMat(t, x, y + h);
	return `<path d="M${fmtNum(x0)} ${fmtNum(y0)}L${fmtNum(x1)} ${fmtNum(y1)}L${fmtNum(x2)} ${fmtNum(y2)}L${fmtNum(x3)} ${fmtNum(y3)}Z"${paintAttrs}/>`;
}

export function buildRectOrQuadClipInner(rect: [number, number, number, number], t: EmfAffine): string {
	const [x, y, w, h] = rect;
	if (Math.abs(t.m12) < 1e-6 && Math.abs(t.m21) < 1e-6) {
		const [x0, y0] = applyMat(t, x, y);
		const [x2, y2] = applyMat(t, x + w, y + h);
		return `<rect x="${fmtNum(Math.min(x0, x2))}" y="${fmtNum(Math.min(y0, y2))}" width="${fmtNum(Math.abs(x2 - x0))}" height="${fmtNum(Math.abs(y2 - y0))}"/>`;
	}
	const [x0, y0] = applyMat(t, x, y);
	const [x1, y1] = applyMat(t, x + w, y);
	const [x2, y2] = applyMat(t, x + w, y + h);
	const [x3, y3] = applyMat(t, x, y + h);
	return `<path d="M${fmtNum(x0)} ${fmtNum(y0)}L${fmtNum(x1)} ${fmtNum(y1)}L${fmtNum(x2)} ${fmtNum(y2)}L${fmtNum(x3)} ${fmtNum(y3)}Z"/>`;
}

export function formatEmfPlusTextStyleAttrs(
	font: EmfPlusFont,
	cleanText: string
): { fontFamily: string; innerMarkup: string; extraAttrs: string } {
	const isLegacySym = isLegacySymbolFont(font.familyName);
	const resolved = isLegacySym
		? { fontFamily: "", weight: font.bold ? 700 : 400, italic: font.italic }
		: resolveEmfSvgFont(font.familyName, font.bold ? 700 : 400, font.italic);
	const symRes = isLegacySym ? resolveLegacySymbolText(cleanText, font.familyName) : null;
	const fontFamily = symRes ? symRes.fontFamily : resolved.fontFamily;
	const innerMarkup = symRes ? symRes.innerMarkup : escXml(cleanText, false);
	const normWt = resolved.weight >= 600 || (resolved.weight > 0 && resolved.weight <= 300)
		? Math.min(900, Math.max(100, Math.round(resolved.weight / 100) * 100))
		: 0;
	const wt = normWt ? ` font-weight="${normWt}"` : "";
	const it = resolved.italic ? ' font-style="italic"' : "";
	const deco = font.underline && font.strikeout
		? ' text-decoration="underline line-through"'
		: font.underline ? ' text-decoration="underline"'
			: font.strikeout ? ' text-decoration="line-through"' : "";
	return { fontFamily, innerMarkup, extraAttrs: `${wt}${it}${deco}` };
}

export function buildEmfPlusTextTransform(
	t: EmfAffine,
	sx: number,
	sy: number
): { attr: string; mat: EmfAffine | null } {
	const scY = Math.hypot(t.m21, t.m22);
	if (scY <= 1e-6) return { attr: "", mat: null };
	const a = t.m11 / scY;
	const b = t.m12 / scY;
	const c = t.m21 / scY;
	const d = t.m22 / scY;
	if (Math.abs(a - 1) <= 1e-3 && Math.abs(b) <= 1e-3 && Math.abs(c) <= 1e-3 && Math.abs(d - 1) <= 1e-3) {
		return { attr: "", mat: null };
	}
	const e = sx - a * sx - c * sy;
	const f = sy - b * sx - d * sy;
	const mat: EmfAffine = { m11: a, m12: b, m21: c, m22: d, dx: e, dy: f };
	return {
		attr: ` transform="matrix(${fmtNum(a)} ${fmtNum(b)} ${fmtNum(c)} ${fmtNum(d)} ${fmtNum(e)} ${fmtNum(f)})"`,
		mat,
	};
}

export function wrapEmfPlusTextLines(
	clean: string,
	fs: number,
	maxLineW: number,
	lineLimit: boolean,
	lh: number,
	scaleY: number
): string[] | null {
	const charW = (ch: string): number => {
		const cp = ch.codePointAt(0) ?? 32;
		if (cp >= 0x1100) return fs * 0.95;
		if ("iIl1.,;:'!| ".includes(ch)) return fs * 0.32;
		if ("MWm@#%".includes(ch)) return fs * 0.78;
		return fs * 0.56;
	};
	const measureW = (s: string): number => {
		let w = 0;
		for (const ch of s) w += charW(ch);
		return w;
	};

	const rawLines = clean.replace(/\r\n/g, "\n").replace(/\r/g, "\n").split("\n");
	const lines: string[] = [];
	if (maxLineW > 0) {
		for (const para of rawLines) {
			if (!para || measureW(para) <= maxLineW) {
				lines.push(para);
				continue;
			}
			const words = para.split(/(\s+)/).filter((tok) => tok.length > 0);
			let cur = "";
			let curW = 0;
			for (const tok of words) {
				const isSpace = /^\s+$/.test(tok);
				const tokW = measureW(tok);
				if (cur && curW + tokW > maxLineW) {
					lines.push(cur.trimEnd());
					cur = "";
					curW = 0;
					if (isSpace) continue;
				}
				if (!cur && !isSpace && tokW > maxLineW) {
					for (const ch of tok) {
						const cw = charW(ch);
						if (cur && curW + cw > maxLineW) {
							lines.push(cur);
							cur = ch;
							curW = cw;
						} else {
							cur += ch;
							curW += cw;
						}
					}
				} else {
					cur += tok;
					curW += tokW;
				}
			}
			if (cur) lines.push(cur.trimEnd());
		}
	} else {
		lines.push(...rawLines);
	}

	const lineStep = fs * 1.2;
	if (lineLimit && lh > 0) {
		const maxLayoutH = lh * scaleY;
		const maxLines = Math.max(0, Math.floor((maxLayoutH + 1e-4) / lineStep));
		if (maxLines === 0) return null;
		if (lines.length > maxLines) lines.length = maxLines;
	}
	return lines;
}
