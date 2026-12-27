import { isLegacySymbolFont } from "../ooxml/symbol-font-unicode";
import {
	applyMat,
	createEmfPlusObjectAssembler,
	decodeEmfPlusImageObject,
	emfPlusUnitToPx,
	escXml,
	extractEmfPlusStream,
	fmtNum,
	ID_MAT,
	mulMat,
	resolveEmfDeviceRect,
	resolveEmfSvgFont,
	resolveLegacySymbolText,
	rgbHex,
	stripCtrlChars,
	uint8ToBase64,
	type DetectedRasterImage,
	type EmfAffine,
} from "./emf-extended";
import type { MetafileDimensions } from "./metafile-decoder";

const SVG_NS = "http://www.w3.org/2000/svg";
const MAX_DRAWABLES = 50_000;
const MAX_POINTS = 100_000;
const MAX_RECTS = 20_000;
const MAX_STRING_CHARS = 32_768;
const MAX_STATE_DEPTH = 256;

const PEN_DASH_PATTERNS: Readonly<Record<number, readonly number[]>> = {
	1: [3, 1],
	2: [1, 1],
	3: [3, 1, 1, 1],
	4: [3, 1, 1, 1, 1, 1],
};

interface ParsedArgb { hex: string; alpha: number; }
interface GradientStop { offset: number; color: ParsedArgb; }

type EmfPlusBrush =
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

interface EmfPlusPen {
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

interface EmfPlusPath {
	kind: "path";
	points: Array<[number, number]>;
	types: Uint8Array;
}

interface EmfPlusImageObj {
	kind: "image";
	raster: DetectedRasterImage;
	dataUri?: string;
}

interface EmfPlusFont {
	kind: "font";
	emSize: number;
	sizeUnit: number;
	bold: boolean;
	italic: boolean;
	underline: boolean;
	strikeout: boolean;
	familyName: string;
}

interface EmfPlusStringFormat {
	kind: "stringFormat";
	flags: number;
	alignment: number;
	lineAlignment: number;
}

type EmfPlusObject = EmfPlusBrush | EmfPlusPen | EmfPlusPath | EmfPlusImageObj | EmfPlusFont | EmfPlusStringFormat;

interface EmfPlusState {
	world: EmfAffine;
	baseMat: EmfAffine;
	pageUnit: number;
	pageScale: number;
	clipIds: string[];
	clipEmpty: boolean;
}

function parseArgb(argb: number): ParsedArgb {
	const a = (argb >>> 24) & 0xff;
	const r = (argb >>> 16) & 0xff;
	const g = (argb >>> 8) & 0xff;
	const b = argb & 0xff;
	return { hex: rgbHex(r, g, b), alpha: a / 255 };
}

function fmtOpacity(alpha: number): string {
	const r = Math.round(Math.max(0, Math.min(1, alpha)) * 1000) / 1000;
	return String(r);
}

function lerpArgb(c0: number, c1: number, t: number): ParsedArgb {
	const f = Math.max(0, Math.min(1, t));
	const a = Math.round(((c0 >>> 24) & 0xff) * (1 - f) + ((c1 >>> 24) & 0xff) * f);
	const r = Math.round(((c0 >>> 16) & 0xff) * (1 - f) + ((c1 >>> 16) & 0xff) * f);
	const g = Math.round(((c0 >>> 8) & 0xff) * (1 - f) + ((c1 >>> 8) & 0xff) * f);
	const b = Math.round((c0 & 0xff) * (1 - f) + (c1 & 0xff) * f);
	return { hex: rgbHex(r, g, b), alpha: a / 255 };
}

function readAffine(dv: DataView, off: number): EmfAffine | null {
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

function readRelInt(data: Uint8Array, pos: number): [number, number] | null {
	if (pos >= data.byteLength) return null;
	const b0 = data[pos] ?? 0;
	if ((b0 & 0x80) === 0) return [(b0 & 0x40) !== 0 ? (b0 | ~0x7f) : (b0 & 0x7f), pos + 1];
	if (pos + 1 >= data.byteLength) return null;
	const v15 = ((b0 & 0x7f) << 8) | (data[pos + 1] ?? 0);
	return [(v15 & 0x4000) !== 0 ? (v15 | ~0x7fff) : v15, pos + 2];
}

function readPoints(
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

function readRect(dv: DataView, off: number, compressed: boolean): [number, number, number, number] | null {
	if (compressed) {
		if (off + 8 > dv.byteLength) return null;
		return [dv.getInt16(off, true), dv.getInt16(off + 2, true), dv.getInt16(off + 4, true), dv.getInt16(off + 6, true)];
	}
	if (off + 16 > dv.byteLength) return null;
	const [x, y, w, h] = [dv.getFloat32(off, true), dv.getFloat32(off + 4, true), dv.getFloat32(off + 8, true), dv.getFloat32(off + 12, true)];
	if (!Number.isFinite(x) || !Number.isFinite(y) || !Number.isFinite(w) || !Number.isFinite(h)) return null;
	return [x, y, w, h];
}

function decodeUtf16LeLen(data: Uint8Array, off: number, charCount: number): string {
	const maxChars = Math.min(charCount, MAX_STRING_CHARS, Math.max(0, Math.floor((data.byteLength - off) / 2)));
	let out = "";
	for (let i = 0; i < maxChars; i++) {
		const code = (data[off + i * 2] ?? 0) | ((data[off + i * 2 + 1] ?? 0) << 8);
		if (code !== 0) out += String.fromCharCode(code);
	}
	return out;
}

function parseBrush(data: Uint8Array, off = 0): EmfPlusBrush | null {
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

function parsePen(data: Uint8Array): EmfPlusPen | null {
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

	const brush = parseBrush(data, pos);
	if (!brush) return null;
	return { kind: "pen", width, unit: penUnit, lineCap, lineJoin, miterLimit, lineStyle, dashOffset, dashArray, brush };
}

function parsePath(data: Uint8Array): EmfPlusPath | null {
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

function parseFont(data: Uint8Array): EmfPlusFont | null {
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

function parseStringFormat(data: Uint8Array): EmfPlusStringFormat | null {
	if (data.byteLength < 16) return null;
	const dv = new DataView(data.buffer, data.byteOffset, data.byteLength);
	return {
		kind: "stringFormat",
		flags: dv.getUint32(4, true),
		alignment: dv.getUint32(12, true),
		lineAlignment: data.byteLength >= 20 ? dv.getUint32(16, true) : 0,
	};
}

function buildPathD(path: EmfPlusPath, t: EmfAffine): string {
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

function buildEllipsePathD(t: EmfAffine, cxL: number, cyL: number, rxL: number, ryL: number): string {
	const k = 0.55228475;
	const pt = (ux: number, uy: number): string => {
		const [sx, sy] = applyMat(t, cxL + ux * rxL, cyL + uy * ryL);
		return `${fmtNum(sx)} ${fmtNum(sy)}`;
	};
	return `M${pt(1, 0)}C${pt(1, k)} ${pt(k, 1)} ${pt(0, 1)}C${pt(-k, 1)} ${pt(-1, k)} ${pt(-1, 0)}C${pt(-1, -k)} ${pt(-k, -1)} ${pt(0, -1)}C${pt(k, -1)} ${pt(1, -k)} ${pt(1, 0)}Z`;
}

function buildArcPathD(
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

function buildCardinalSplineD(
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

/**
 * Pure TypeScript composite EMF+ -> SVG renderer supporting vector primitives, Bezier paths,
 * linear gradients, affine transform/state/clip stacks, multi/cropped/parallelogram images,
 * and cross-platform/legacy-symbol text runs.
 */
export function tryRenderCompositeEmfPlusSvg(bytes: Uint8Array, dims: MetafileDimensions): string | null {
	const stream = extractEmfPlusStream(bytes);
	if (!stream) return null;

	const svgW = Math.max(1, Math.round(dims.width));
	const svgH = Math.max(1, Math.round(dims.height));
	let dpiX = 96;
	let dpiY = 96;

	const buildDevToSvg = (overrideDpiX?: number, overrideDpiY?: number): EmfAffine => {
		const { devOx, devOy, devW, devH } = resolveEmfDeviceRect(bytes, svgW, svgH, overrideDpiX, overrideDpiY);
		return { m11: svgW / devW, m12: 0, m21: 0, m22: svgH / devH, dx: -devOx * (svgW / devW), dy: -devOy * (svgH / devH) };
	};
	let devToSvg = buildDevToSvg();

	let state: EmfPlusState = {
		world: { ...ID_MAT },
		baseMat: { ...ID_MAT },
		pageUnit: 2,
		pageScale: 1,
		clipIds: [],
		clipEmpty: false,
	};
	const stateStack: Array<{ stackIndex: number; state: EmfPlusState }> = [];
	const objects = new Map<number, EmfPlusObject>();
	const defs: string[] = [];
	const body: string[] = [];
	const clipInnerById = new Map<string, string>();
	let activeClips: string[] = [];
	let nextGrad = 1;
	let nextClip = 1;
	let drawables = 0;
	let clearedPrior = false;
	let cachedXf: EmfAffine | null = null;

	const getPageMat = (st: EmfPlusState): EmfAffine => {
		const sx = emfPlusUnitToPx(st.pageUnit, dpiX) * st.pageScale;
		const sy = emfPlusUnitToPx(st.pageUnit, dpiY) * st.pageScale;
		return { m11: sx, m12: 0, m21: 0, m22: sy, dx: 0, dy: 0 };
	};

	const getXf = (): EmfAffine => {
		if (cachedXf) return cachedXf;
		cachedXf = mulMat(mulMat(mulMat(state.world, getPageMat(state)), state.baseMat), devToSvg);
		return cachedXf;
	};

	const cloneState = (st: EmfPlusState): EmfPlusState => ({
		world: { ...st.world },
		baseMat: { ...st.baseMat },
		pageUnit: st.pageUnit,
		pageScale: st.pageScale,
		clipIds: [...st.clipIds],
		clipEmpty: st.clipEmpty,
	});

	const emit = (markup: string): void => {
		if (state.clipEmpty || drawables >= MAX_DRAWABLES) return;
		if (activeClips.length !== 0 || state.clipIds.length !== 0) {
			let common = 0;
			while (common < activeClips.length && common < state.clipIds.length && activeClips[common] === state.clipIds[common]) {
				common++;
			}
			for (let i = activeClips.length - 1; i >= common; i--) body.push("</g>");
			for (let i = common; i < state.clipIds.length; i++) {
				if (state.clipIds[i]) body.push(`<g clip-path="url(#${state.clipIds[i]})">`);
			}
			activeClips = [...state.clipIds];
		}
		body.push(markup);
		drawables++;
	};

	const applyClip = (inner: string, combineMode: number): void => {
		if (combineMode === 1 && state.clipEmpty) return;
		if (combineMode === 2 && !state.clipEmpty && state.clipIds.length === 0) return;
		if (combineMode !== 0 && combineMode !== 1 && combineMode !== 2) return;
		if (combineMode === 2 && !state.clipEmpty) {
			// Distributive law: (A1 ∩ ... ∩ Ak) ∪ C === (A1 ∪ C) ∩ ... ∩ (Ak ∪ C)
			const nextIds: string[] = [];
			for (const prevId of state.clipIds) {
				const prevInner = clipInnerById.get(prevId);
				if (!prevInner || prevInner.length + inner.length > 262_144) continue;
				const cid = `ec${nextClip++}`;
				const combined = prevInner + inner;
				clipInnerById.set(cid, combined);
				defs.push(`<clipPath id="${cid}">${combined}</clipPath>`);
				nextIds.push(cid);
			}
			state.clipIds = nextIds;
			return;
		}
		const cid = `ec${nextClip++}`;
		clipInnerById.set(cid, inner);
		defs.push(`<clipPath id="${cid}">${inner}</clipPath>`);
		if (combineMode === 1) {
			state.clipIds = [...state.clipIds, cid];
		} else {
			state.clipEmpty = false;
			state.clipIds = [cid];
		}
	};

	const resolveBrushObj = (flags: number, brushIdOrColor: number): EmfPlusBrush | null => {
		if ((flags & 0x8000) !== 0) {
			return { kind: "brush", brushType: "solid", color: parseArgb(brushIdOrColor) };
		}
		const obj = objects.get(brushIdOrColor & 0xff);
		return obj?.kind === "brush" ? obj : null;
	};

	const isIdentityMat = (m: EmfAffine): boolean =>
		Math.abs(m.m11 - 1) <= 1e-4 && Math.abs(m.m12) <= 1e-4 &&
		Math.abs(m.m21) <= 1e-4 && Math.abs(m.m22 - 1) <= 1e-4 &&
		Math.abs(m.dx) <= 1e-4 && Math.abs(m.dy) <= 1e-4;

	const isNonUniformOrSheared = (m: EmfAffine): boolean => {
		const sx = Math.hypot(m.m11, m.m12);
		const sy = Math.hypot(m.m21, m.m22);
		const dot = m.m11 * m.m21 + m.m12 * m.m22;
		return Math.abs(sx - sy) > 1e-3 * Math.max(1, sx, sy) || Math.abs(dot) > 1e-3 * Math.max(1, sx * sy);
	};

	const invertMat = (m: EmfAffine): EmfAffine | null => {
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
	};

	const formatMatAttr = (attrName: string, m: EmfAffine): string =>
		isIdentityMat(m) ? "" : ` ${attrName}="matrix(${fmtNum(m.m11)} ${fmtNum(m.m12)} ${fmtNum(m.m21)} ${fmtNum(m.m22)} ${fmtNum(m.dx)} ${fmtNum(m.dy)})"`;

	const emitLinearGradDef = (brush: Extract<EmfPlusBrush, { brushType: "linearGradient" }>, t: EmfAffine): string | null => {
		const x1 = brush.rx;
		const y1 = brush.ry;
		const x2 = brush.rx + brush.rw;
		const y2 = brush.ry + brush.rh;
		const gMat = brush.transform ? mulMat(brush.transform, t) : t;
		const [gx1, gy1] = applyMat(gMat, x1, y1);
		const [gx2, gy2] = applyMat(gMat, x2, y2);
		if (Math.hypot(x2 - x1, y2 - y1) < 1e-4 || Math.hypot(gx2 - gx1, gy2 - gy1) < 1e-4) return null;
		const id = `eg${nextGrad++}`;
		const spread = brush.wrapMode === 0 ? ' spreadMethod="repeat"'
			: brush.wrapMode >= 1 && brush.wrapMode <= 3 ? ' spreadMethod="reflect"' : "";
		const gradXf = formatMatAttr("gradientTransform", gMat);
		const stopsMarkup = brush.stops.map((st) => {
			const pct = fmtNum(st.offset * 100);
			const op = st.color.alpha < 0.998 ? ` stop-opacity="${fmtOpacity(st.color.alpha)}"` : "";
			return `<stop offset="${pct}%" stop-color="${st.color.hex}"${op}/>`;
		}).join("");
		defs.push(`<linearGradient id="${id}" gradientUnits="userSpaceOnUse" x1="${fmtNum(x1)}" y1="${fmtNum(y1)}" x2="${fmtNum(x2)}" y2="${fmtNum(y2)}"${gradXf}${spread}>${stopsMarkup}</linearGradient>`);
		return id;
	};

	const brushFillAttrs = (brush: EmfPlusBrush | null, t: EmfAffine, fillRule?: "evenodd" | "nonzero"): string | null => {
		if (!brush) return null;
		const ruleAttr = fillRule ? ` fill-rule="${fillRule}"` : "";
		if (brush.brushType === "solid") {
			if (brush.color.alpha <= 0) return null;
			const op = brush.color.alpha < 0.998 ? ` fill-opacity="${fmtOpacity(brush.color.alpha)}"` : "";
			return ` fill="${brush.color.hex}"${op}${ruleAttr}`;
		}
		const gid = emitLinearGradDef(brush, t);
		if (gid) return ` fill="url(#${gid})"${ruleAttr}`;
		const fallback = brush.stops[0]?.color;
		if (!fallback || fallback.alpha <= 0) return null;
		const op = fallback.alpha < 0.998 ? ` fill-opacity="${fmtOpacity(fallback.alpha)}"` : "";
		return ` fill="${fallback.hex}"${op}${ruleAttr}`;
	};

	const resolvePenStroke = (pen: EmfPlusPen | null, t: EmfAffine): { geomMat: EmfAffine; attrs: string } | null => {
		if (!pen) return null;
		const useElementXf = pen.unit === 0 && pen.width > 0 && isNonUniformOrSheared(t)
			&& Math.abs(t.m11 * t.m22 - t.m12 * t.m21) > 1e-9;
		const paintMat = useElementXf ? ID_MAT : t;
		let strokePaint: string;
		let strokeOpacity = "";
		if (pen.brush.brushType === "solid") {
			if (pen.brush.color.alpha <= 0) return null;
			strokePaint = pen.brush.color.hex;
			if (pen.brush.color.alpha < 0.998) strokeOpacity = ` stroke-opacity="${fmtOpacity(pen.brush.color.alpha)}"`;
		} else {
			const gid = emitLinearGradDef(pen.brush, paintMat);
			if (gid) strokePaint = `url(#${gid})`;
			else {
				const fb = pen.brush.stops[0]?.color;
				if (!fb || fb.alpha <= 0) return null;
				strokePaint = fb.hex;
				if (fb.alpha < 0.998) strokeOpacity = ` stroke-opacity="${fmtOpacity(fb.alpha)}"`;
			}
		}

		const devSc = (Math.abs(devToSvg.m11) + Math.abs(devToSvg.m22)) / 2;
		const avgSc = (Math.hypot(t.m11, t.m12) + Math.hypot(t.m21, t.m22)) / 2;
		const sw = useElementXf
			? pen.width
			: pen.width <= 0
				? Math.max(0.5, devSc)
				: pen.unit === 0
					? Math.max(0.25, pen.width * avgSc)
					: Math.max(0.25, pen.width * emfPlusUnitToPx(pen.unit, (dpiX + dpiY) / 2) * devSc);

		let a = ` fill="none" stroke="${strokePaint}"${strokeOpacity} stroke-width="${fmtNum(sw)}"`;
		if (pen.lineCap !== "butt") a += ` stroke-linecap="${pen.lineCap}"`;
		if (pen.lineJoin !== "miter") a += ` stroke-linejoin="${pen.lineJoin}"`;
		if (pen.miterLimit !== undefined && pen.lineJoin === "miter") a += ` stroke-miterlimit="${fmtNum(pen.miterLimit)}"`;
		const pat = pen.lineStyle === 5 && pen.dashArray?.length ? pen.dashArray : PEN_DASH_PATTERNS[pen.lineStyle];
		if (pat) {
			const dashUnit = useElementXf ? sw : Math.max(1, sw);
			const dashMin = useElementXf ? 1e-4 : 0.5;
			a += ` stroke-dasharray="${pat.map((d) => fmtNum(Math.max(dashMin, d * dashUnit))).join(" ")}"`;
			if (pen.dashOffset !== 0) a += ` stroke-dashoffset="${fmtNum(pen.dashOffset * dashUnit)}"`;
		}
		if (useElementXf) a += formatMatAttr("transform", t);
		return { geomMat: useElementXf ? ID_MAT : t, attrs: a };
	};

	const emitRectShape = (rect: [number, number, number, number], t: EmfAffine, paintAttrs: string): void => {
		const [x, y, w, h] = rect;
		if (Math.abs(w) < 1e-6 || Math.abs(h) < 1e-6) return;
		if (Math.abs(t.m12) < 1e-6 && Math.abs(t.m21) < 1e-6) {
			const [x0, y0] = applyMat(t, x, y);
			const [x2, y2] = applyMat(t, x + w, y + h);
			const rw = Math.abs(x2 - x0), rh = Math.abs(y2 - y0);
			if (rw > 0 && rh > 0) {
				emit(`<rect x="${fmtNum(Math.min(x0, x2))}" y="${fmtNum(Math.min(y0, y2))}" width="${fmtNum(rw)}" height="${fmtNum(rh)}"${paintAttrs}/>`);
			}
		} else {
			const [x0, y0] = applyMat(t, x, y);
			const [x1, y1] = applyMat(t, x + w, y);
			const [x2, y2] = applyMat(t, x + w, y + h);
			const [x3, y3] = applyMat(t, x, y + h);
			emit(`<path d="M${fmtNum(x0)} ${fmtNum(y0)}L${fmtNum(x1)} ${fmtNum(y1)}L${fmtNum(x2)} ${fmtNum(y2)}L${fmtNum(x3)} ${fmtNum(y3)}Z"${paintAttrs}/>`);
		}
	};

	const emitImagePlacement = (
		img: EmfPlusImageObj,
		srcUnit: number,
		rawSx: number,
		rawSy: number,
		rawSw: number,
		rawSh: number,
		p0: [number, number],
		p1: [number, number],
		p2: [number, number]
	): void => {
		const imgW = img.raster.width;
		const imgH = img.raster.height;
		if (imgW <= 0 || imgH <= 0) return;

		let sx = rawSx, sy = rawSy, sw = rawSw, sh = rawSh;
		if (!Number.isFinite(sx) || !Number.isFinite(sy) || !Number.isFinite(sw) || !Number.isFinite(sh) || Math.abs(sw) < 1e-6 || Math.abs(sh) < 1e-6) {
			sx = 0; sy = 0; sw = imgW; sh = imgH;
		} else if (srcUnit >= 3 && srcUnit <= 6) {
			const ux = emfPlusUnitToPx(srcUnit, dpiX);
			const uy = emfPlusUnitToPx(srcUnit, dpiY);
			sx *= ux; sy *= uy; sw *= ux; sh *= uy;
		}

		const t = getXf();
		const [q0x, q0y] = applyMat(t, p0[0], p0[1]);
		const [q1x, q1y] = applyMat(t, p1[0], p1[1]);
		const [q2x, q2y] = applyMat(t, p2[0], p2[1]);
		const ux = q1x - q0x, uy = q1y - q0y;
		const vx = q2x - q0x, vy = q2y - q0y;
		if (Math.abs(ux * vy - uy * vx) < 1e-6) return;

		const href = (img.dataUri ??= `data:${img.raster.mimeType};base64,${uint8ToBase64(img.raster.bytes)}`);
		const tolX = Math.min(0.51, imgW * 0.05), tolY = Math.min(0.51, imgH * 0.05);
		const tolW = Math.min(1, imgW * 0.02), tolH = Math.min(1, imgH * 0.02);
		const isCropped = sx < -0.51 || sx > tolX || sy < -0.51 || sy > tolY || Math.abs(sw - imgW) > tolW || Math.abs(sh - imgH) > tolH || sw < 0 || sh < 0;
		const isAxisAligned = Math.abs(uy) < 1e-6 && Math.abs(vx) < 1e-6 && ux > 0 && vy > 0;

		if (!isCropped && isAxisAligned) {
			emit(`<image href="${href}" x="${fmtNum(q0x)}" y="${fmtNum(q0y)}" width="${fmtNum(ux)}" height="${fmtNum(vy)}" preserveAspectRatio="none"/>`);
			return;
		}

		const a = ux / sw;
		const b = uy / sw;
		const c = vx / sh;
		const d = vy / sh;
		const e = q0x - a * sx - c * sy;
		const f = q0y - b * sx - d * sy;
		const imgTag = `<image href="${href}" x="0" y="0" width="${imgW}" height="${imgH}" preserveAspectRatio="none" transform="matrix(${fmtNum(a)} ${fmtNum(b)} ${fmtNum(c)} ${fmtNum(d)} ${fmtNum(e)} ${fmtNum(f)})"/>`;

		if (isCropped) {
			const cid = `ec${nextClip++}`;
			const [q3x, q3y] = [q1x + vx, q1y + vy];
			const clipInner = isAxisAligned
				? `<rect x="${fmtNum(q0x)}" y="${fmtNum(q0y)}" width="${fmtNum(ux)}" height="${fmtNum(vy)}"/>`
				: `<path d="M${fmtNum(q0x)} ${fmtNum(q0y)}L${fmtNum(q1x)} ${fmtNum(q1y)}L${fmtNum(q3x)} ${fmtNum(q3y)}L${fmtNum(q2x)} ${fmtNum(q2y)}Z"/>`;
			defs.push(`<clipPath id="${cid}">${clipInner}</clipPath>`);
			emit(`<g clip-path="url(#${cid})">${imgTag}</g>`);
		} else {
			emit(imgTag);
		}
	};

	const computeFontPx = (font: EmfPlusFont, t: EmfAffine, extraScaleY = 1): number => {
		if (font.sizeUnit === 0 || font.sizeUnit === 2) return Math.max(1, font.emSize * Math.hypot(t.m21, t.m22));
		const worldBase = mulMat(state.world, state.baseMat);
		const worldScY = Math.hypot(worldBase.m21, worldBase.m22) || 1;
		return Math.max(1, font.emSize * emfPlusUnitToPx(font.sizeUnit, dpiY) * worldScY * extraScaleY * Math.abs(devToSvg.m22));
	};

	const formatTextStyleAttrs = (
		font: EmfPlusFont,
		cleanText: string
	): { fontFamily: string; innerMarkup: string; extraAttrs: string } => {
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
	};

	const buildTextTransform = (t: EmfAffine, sx: number, sy: number): { attr: string; mat: EmfAffine | null } => {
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
		return { attr: ` transform="matrix(${fmtNum(a)} ${fmtNum(b)} ${fmtNum(c)} ${fmtNum(d)} ${fmtNum(e)} ${fmtNum(f)})"`, mat };
	};

	const registerObject = (id: number, type: number, data: Uint8Array): void => {
		const slot = id & 0xff;
		let parsed: EmfPlusObject | null = null;
		switch (type) {
			case 1: parsed = parseBrush(data, 0); break;
			case 2: parsed = parsePen(data); break;
			case 3: parsed = parsePath(data); break;
			case 5: {
				const raster = decodeEmfPlusImageObject(data);
				if (raster) parsed = { kind: "image", raster };
				break;
			}
			case 6: parsed = parseFont(data); break;
			case 7: parsed = parseStringFormat(data); break;
			default: break;
		}
		if (parsed) objects.set(slot, parsed);
		else objects.delete(slot);
	};

	const assembler = createEmfPlusObjectAssembler(registerObject);
	const sv = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);

	for (let pos = 0; pos + 12 <= stream.byteLength && drawables < MAX_DRAWABLES; ) {
		const recType = sv.getUint16(pos, true);
		const flags = sv.getUint16(pos + 2, true);
		const recSize = sv.getUint32(pos + 4, true);
		const recDataSize = sv.getUint32(pos + 8, true);
		if (recSize < 12 || pos + recSize > stream.byteLength) break;
		const dStart = pos + 12;
		const sliceLen = Math.min(recDataSize, recSize - 12);
		const slice = stream.subarray(dStart, dStart + sliceLen);
		const dv = new DataView(slice.buffer, slice.byteOffset, slice.byteLength);

		try {
			switch (recType) {
				case 0x4001: { // Header
					if (slice.byteLength >= 16) {
						const dx = dv.getUint32(8, true);
						const dy = dv.getUint32(12, true);
						if (dx > 0 && dx < 10000 && dy > 0 && dy < 10000) {
							dpiX = dx;
							dpiY = dy;
							devToSvg = buildDevToSvg(dpiX, dpiY);
							cachedXf = null;
						}
					}
					break;
				}
				case 0x4002: // EndOfFile
					pos = stream.byteLength;
					continue;
				case 0x4008: // Object
					assembler.feed(flags, slice);
					break;
				case 0x4009: { // Clear
					if (slice.byteLength >= 4 && !state.clipEmpty) {
						const c = parseArgb(dv.getUint32(0, true));
						if (state.clipIds.length === 0) {
							if (drawables > 0) clearedPrior = true;
							body.length = 0;
							activeClips = [];
							drawables = 0;
						}
						if (c.alpha > 0) {
							const op = c.alpha < 0.998 ? ` fill-opacity="${fmtOpacity(c.alpha)}"` : "";
							emit(`<rect x="0" y="0" width="${svgW}" height="${svgH}" fill="${c.hex}"${op}/>`);
						}
					}
					break;
				}
				case 0x400a: { // FillRects
					if (slice.byteLength >= 8) {
						const t = getXf();
						const fill = brushFillAttrs(resolveBrushObj(flags, dv.getUint32(0, true)), t);
						const count = Math.min(dv.getUint32(4, true), MAX_RECTS);
						const comp = (flags & 0x4000) !== 0;
						const step = comp ? 8 : 16;
						if (fill && count > 0) {
							for (let i = 0; i < count && 8 + (i + 1) * step <= slice.byteLength && drawables < MAX_DRAWABLES; i++) {
								const rect = readRect(dv, 8 + i * step, comp);
								if (rect) emitRectShape(rect, t, fill);
							}
						}
					}
					break;
				}
				case 0x400b: { // DrawRects
					if (slice.byteLength >= 4) {
						const penObj = objects.get(flags & 0xff);
						const t = getXf();
						const stroke = penObj?.kind === "pen" ? resolvePenStroke(penObj, t) : null;
						const count = Math.min(dv.getUint32(0, true), MAX_RECTS);
						const comp = (flags & 0x4000) !== 0;
						const step = comp ? 8 : 16;
						if (stroke && count > 0) {
							for (let i = 0; i < count && 4 + (i + 1) * step <= slice.byteLength && drawables < MAX_DRAWABLES; i++) {
								const rect = readRect(dv, 4 + i * step, comp);
								if (rect) emitRectShape(rect, stroke.geomMat, stroke.attrs);
							}
						}
					}
					break;
				}
				case 0x400c: { // FillPolygon
					if (slice.byteLength >= 8) {
						const t = getXf();
						const fillRule = (flags & 0x2000) !== 0 ? "nonzero" : "evenodd";
						const fill = brushFillAttrs(resolveBrushObj(flags, dv.getUint32(0, true)), t, fillRule);
						const count = dv.getUint32(4, true);
						const pts = fill ? readPoints(slice, dv, 8, count, flags)?.points : null;
						if (fill && pts && pts.length >= 2) {
							const d = pts.map((p, idx) => {
								const [sx, sy] = applyMat(t, p[0], p[1]);
								return `${idx === 0 ? "M" : "L"}${fmtNum(sx)} ${fmtNum(sy)}`;
							}).join("") + "Z";
							emit(`<path d="${d}"${fill}/>`);
						}
					}
					break;
				}
				case 0x400d: { // DrawLines
					if (slice.byteLength >= 4) {
						const penObj = objects.get(flags & 0xff);
						const t = getXf();
						const stroke = penObj?.kind === "pen" ? resolvePenStroke(penObj, t) : null;
						const count = dv.getUint32(0, true);
						const pts = stroke ? readPoints(slice, dv, 4, count, flags)?.points : null;
						if (stroke && pts && pts.length >= 2) {
							const closed = (flags & 0x2000) !== 0;
							const d = pts.map((p, idx) => {
								const [sx, sy] = applyMat(stroke.geomMat, p[0], p[1]);
								return `${idx === 0 ? "M" : "L"}${fmtNum(sx)} ${fmtNum(sy)}`;
							}).join("") + (closed ? "Z" : "");
							emit(`<path d="${d}"${stroke.attrs}/>`);
						}
					}
					break;
				}
				case 0x400e: case 0x400f: { // FillEllipse, DrawEllipse
					const isFill = recType === 0x400e;
					const rectOff = isFill ? 4 : 0;
					const rect = readRect(dv, rectOff, (flags & 0x4000) !== 0);
					if (rect) {
						const [x, y, w, h] = rect;
						const rxL = Math.abs(w) / 2, ryL = Math.abs(h) / 2;
						if (rxL > 0 && ryL > 0) {
							const t = getXf();
							let geomMat = t;
							let paint: string | null;
							if (isFill) {
								paint = slice.byteLength >= 4 ? brushFillAttrs(resolveBrushObj(flags, dv.getUint32(0, true)), t) : null;
							} else {
								const p = objects.get(flags & 0xff);
								const stroke = p?.kind === "pen" ? resolvePenStroke(p, t) : null;
								paint = stroke?.attrs ?? null;
								if (stroke) geomMat = stroke.geomMat;
							}
							if (paint) {
								const cxL = x + w / 2, cyL = y + h / 2;
								if (Math.abs(geomMat.m12) > 1e-6 || Math.abs(geomMat.m21) > 1e-6) {
									emit(`<path d="${buildEllipsePathD(geomMat, cxL, cyL, rxL, ryL)}"${paint}/>`);
								} else {
									const [cx, cy] = applyMat(geomMat, cxL, cyL);
									emit(`<ellipse cx="${fmtNum(cx)}" cy="${fmtNum(cy)}" rx="${fmtNum(rxL * Math.abs(geomMat.m11))}" ry="${fmtNum(ryL * Math.abs(geomMat.m22))}"${paint}/>`);
								}
							}
						}
					}
					break;
				}
				case 0x4010: case 0x4011: case 0x4012: { // FillPie, DrawPie, DrawArc
					const isFill = recType === 0x4010;
					const isPie = recType !== 0x4012;
					const angOff = isFill ? 4 : 0;
					const rectOff = angOff + 8;
					if (slice.byteLength >= rectOff + ((flags & 0x4000) !== 0 ? 8 : 16)) {
						const startAngle = dv.getFloat32(angOff, true);
						const sweepAngle = dv.getFloat32(angOff + 4, true);
						const rect = readRect(dv, rectOff, (flags & 0x4000) !== 0);
						if (rect) {
							const [x, y, w, h] = rect;
							const rxL = Math.abs(w) / 2, ryL = Math.abs(h) / 2;
							if (rxL > 0 && ryL > 0) {
								const t = getXf();
								let geomMat = t;
								let paint: string | null;
								if (isFill) {
									paint = brushFillAttrs(resolveBrushObj(flags, dv.getUint32(0, true)), t);
								} else {
									const p = objects.get(flags & 0xff);
									const stroke = p?.kind === "pen" ? resolvePenStroke(p, t) : null;
									paint = stroke?.attrs ?? null;
									if (stroke) geomMat = stroke.geomMat;
								}
								const d = paint ? buildArcPathD(geomMat, x + w / 2, y + h / 2, rxL, ryL, startAngle, sweepAngle, isPie) : "";
								if (paint && d) emit(`<path d="${d}"${paint}/>`);
							}
						}
					}
					break;
				}
				case 0x4014: { // FillPath
					if (slice.byteLength >= 4) {
						const pathObj = objects.get(flags & 0xff);
						if (pathObj?.kind === "path") {
							const t = getXf();
							const fill = brushFillAttrs(resolveBrushObj(flags, dv.getUint32(0, true)), t, "evenodd");
							const d = fill ? buildPathD(pathObj, t) : "";
							if (fill && d) emit(`<path d="${d}"${fill}/>`);
						}
					}
					break;
				}
				case 0x4015: { // DrawPath
					if (slice.byteLength >= 4) {
						const pathObj = objects.get(flags & 0xff);
						const penObj = objects.get(dv.getUint32(0, true) & 0xff);
						if (pathObj?.kind === "path" && penObj?.kind === "pen") {
							const t = getXf();
							const stroke = resolvePenStroke(penObj, t);
							const d = stroke ? buildPathD(pathObj, stroke.geomMat) : "";
							if (stroke && d) emit(`<path d="${d}"${stroke.attrs}/>`);
						}
					}
					break;
				}
				case 0x4016: { // FillClosedCurve
					if (slice.byteLength >= 12) {
						const t = getXf();
						const fillRule = (flags & 0x2000) !== 0 ? "nonzero" : "evenodd";
						const fill = brushFillAttrs(resolveBrushObj(flags, dv.getUint32(0, true)), t, fillRule);
						const tension = dv.getFloat32(4, true);
						const count = dv.getUint32(8, true);
						const pts = fill ? readPoints(slice, dv, 12, count, flags)?.points : null;
						if (fill && pts && pts.length >= 2) {
							const d = buildCardinalSplineD(t, pts, tension, true);
							if (d) emit(`<path d="${d}"${fill}/>`);
						}
					}
					break;
				}
				case 0x4017: { // DrawClosedCurve
					if (slice.byteLength >= 8) {
						const penObj = objects.get(flags & 0xff);
						const t = getXf();
						const stroke = penObj?.kind === "pen" ? resolvePenStroke(penObj, t) : null;
						const tension = dv.getFloat32(0, true);
						const count = dv.getUint32(4, true);
						const pts = stroke ? readPoints(slice, dv, 8, count, flags)?.points : null;
						if (stroke && pts && pts.length >= 2) {
							const d = buildCardinalSplineD(stroke.geomMat, pts, tension, true);
							if (d) emit(`<path d="${d}"${stroke.attrs}/>`);
						}
					}
					break;
				}
				case 0x4018: { // DrawCurve
					if (slice.byteLength >= 16) {
						const penObj = objects.get(flags & 0xff);
						const t = getXf();
						const stroke = penObj?.kind === "pen" ? resolvePenStroke(penObj, t) : null;
						const tension = dv.getFloat32(0, true);
						const startIdx = dv.getUint32(4, true);
						const numSegs = dv.getUint32(8, true);
						const count = dv.getUint32(12, true);
						const pts = stroke ? readPoints(slice, dv, 16, count, flags)?.points : null;
						if (stroke && pts && pts.length >= 2) {
							const d = buildCardinalSplineD(stroke.geomMat, pts, tension, false, startIdx, numSegs);
							if (d) emit(`<path d="${d}"${stroke.attrs}/>`);
						}
					}
					break;
				}
				case 0x4019: { // DrawBeziers
					if (slice.byteLength >= 4) {
						const penObj = objects.get(flags & 0xff);
						const t = getXf();
						const stroke = penObj?.kind === "pen" ? resolvePenStroke(penObj, t) : null;
						const count = dv.getUint32(0, true);
						const pts = stroke ? readPoints(slice, dv, 4, count, flags)?.points : null;
						if (stroke && pts && pts.length >= 4) {
							const p0 = pts[0]!;
							const [sx0, sy0] = applyMat(stroke.geomMat, p0[0], p0[1]);
							const segs: string[] = [`M${fmtNum(sx0)} ${fmtNum(sy0)}`];
							for (let i = 1; i + 2 < pts.length; i += 3) {
								const [x1, y1] = applyMat(stroke.geomMat, pts[i]![0], pts[i]![1]);
								const [x2, y2] = applyMat(stroke.geomMat, pts[i + 1]![0], pts[i + 1]![1]);
								const [x3, y3] = applyMat(stroke.geomMat, pts[i + 2]![0], pts[i + 2]![1]);
								segs.push(`C${fmtNum(x1)} ${fmtNum(y1)} ${fmtNum(x2)} ${fmtNum(y2)} ${fmtNum(x3)} ${fmtNum(y3)}`);
							}
							if (segs.length > 1) emit(`<path d="${segs.join("")}"${stroke.attrs}/>`);
						}
					}
					break;
				}
				case 0x401a: { // DrawImage
					if (slice.byteLength >= 32) {
						const imgObj = objects.get(flags & 0xff);
						if (imgObj?.kind === "image") {
							const srcUnit = dv.getUint32(4, true);
							const [sx, sy, sw, sh] = [dv.getFloat32(8, true), dv.getFloat32(12, true), dv.getFloat32(16, true), dv.getFloat32(20, true)];
							const dest = readRect(dv, 24, (flags & 0x4000) !== 0);
							if (dest) {
								const [dx, dy, dw, dh] = dest;
								emitImagePlacement(imgObj, srcUnit, sx, sy, sw, sh, [dx, dy], [dx + dw, dy], [dx, dy + dh]);
							}
						}
					}
					break;
				}
				case 0x401b: { // DrawImagePoints
					if (slice.byteLength >= 28) {
						const imgObj = objects.get(flags & 0xff);
						if (imgObj?.kind === "image" && dv.getUint32(24, true) === 3) {
							const srcUnit = dv.getUint32(4, true);
							const [sx, sy, sw, sh] = [dv.getFloat32(8, true), dv.getFloat32(12, true), dv.getFloat32(16, true), dv.getFloat32(20, true)];
							const pts = readPoints(slice, dv, 28, 3, flags)?.points;
							if (pts && pts.length === 3) {
								emitImagePlacement(imgObj, srcUnit, sx, sy, sw, sh, pts[0]!, pts[1]!, pts[2]!);
							}
						}
					}
					break;
				}
				case 0x401c: { // DrawString
					if (slice.byteLength >= 28) {
						const fontObj = objects.get(flags & 0xff);
						const font: EmfPlusFont = fontObj?.kind === "font"
							? fontObj
							: { kind: "font", emSize: 12, sizeUnit: 2, bold: false, italic: false, underline: false, strikeout: false, familyName: "sans-serif" };
						const t = getXf();
						const brushObj = resolveBrushObj(flags, dv.getUint32(0, true));
						const fmtId = dv.getUint32(4, true);
						const sfObj = fmtId < 256 ? objects.get(fmtId) : undefined;
						const sf = sfObj?.kind === "stringFormat" ? sfObj : null;
						const charLen = dv.getUint32(8, true);
						const layout = readRect(dv, 12, false);
						if (brushObj && layout && charLen > 0) {
							const clean = stripCtrlChars(decodeUtf16LeLen(slice, 28, charLen));
							if (clean) {
								const [lx, ly, lw, lh] = layout;
								const align = sf?.alignment ?? 0;
								const lineAlign = sf?.lineAlignment ?? 0;
								const anchorX = align === 1 && lw > 0 ? lx + lw / 2 : align === 2 && lw > 0 ? lx + lw : lx;
								const anchorY = lineAlign === 1 && lh > 0 ? ly + lh / 2 : lineAlign === 2 && lh > 0 ? ly + lh : ly;
								const [sx, sy] = applyMat(t, anchorX, anchorY);
								const fs = computeFontPx(font, t);
								const anchorAttr = align === 1 ? ' text-anchor="middle"' : align === 2 ? ' text-anchor="end"' : "";
								const baseAttr = lineAlign === 1 ? ' dominant-baseline="central"' : lineAlign === 2 ? ' dominant-baseline="text-after-edge"' : ' dominant-baseline="text-before-edge"';
								const textXf = buildTextTransform(t, sx, sy);
								const xfAttr = textXf.attr;
								const invTextMat = textXf.mat ? invertMat(textXf.mat) : null;
								const fill = brushFillAttrs(brushObj, invTextMat ? mulMat(t, invTextMat) : t);
								if (!fill) break;
								const noWrap = ((sf?.flags ?? 0) & 0x00001000) !== 0;
								const lineLimit = ((sf?.flags ?? 0) & 0x00002000) !== 0;
								const noClip = ((sf?.flags ?? 0) & 0x00004000) !== 0;
								const maxLineW = !noWrap && lw > 0 ? lw * (Math.hypot(t.m21, t.m22) || 1) : 0;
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
									const maxLayoutH = lh * (Math.hypot(t.m21, t.m22) || 1);
									const maxLines = Math.max(0, Math.floor((maxLayoutH + 1e-4) / lineStep));
									if (maxLines === 0) break;
									if (lines.length > maxLines) lines.length = maxLines;
								}
								let textMarkup: string;
								if (lines.length <= 1) {
									const styled = formatTextStyleAttrs(font, lines[0] ?? "");
									textMarkup = `<text x="${fmtNum(sx)}" y="${fmtNum(sy)}"${fill} font-family="${escXml(styled.fontFamily, true)}" font-size="${fmtNum(fs)}"${styled.extraAttrs}${anchorAttr}${baseAttr}${xfAttr}>${styled.innerMarkup}</text>`;
								} else {
									const startY = lineAlign === 1
										? sy - ((lines.length - 1) * lineStep) / 2
										: lineAlign === 2
											? sy - (lines.length - 1) * lineStep
											: sy;
									const firstStyled = formatTextStyleAttrs(font, lines[0] ?? "");
									const tspans = lines.map((ln, idx) => {
										const s = idx === 0 ? firstStyled : formatTextStyleAttrs(font, ln);
										return idx === 0
											? `<tspan x="${fmtNum(sx)}" dy="0">${s.innerMarkup}</tspan>`
											: `<tspan x="${fmtNum(sx)}" dy="${fmtNum(lineStep)}">${s.innerMarkup}</tspan>`;
									}).join("");
									textMarkup = `<text x="${fmtNum(sx)}" y="${fmtNum(startY)}"${fill} font-family="${escXml(firstStyled.fontFamily, true)}" font-size="${fmtNum(fs)}"${firstStyled.extraAttrs}${anchorAttr}${baseAttr}${xfAttr}>${tspans}</text>`;
								}
								if (!noClip && lw > 0 && lh > 0) {
									const cid = `ec${nextClip++}`;
									if (Math.abs(t.m12) < 1e-6 && Math.abs(t.m21) < 1e-6) {
										const [cx0, cy0] = applyMat(t, lx, ly);
										const [cx2, cy2] = applyMat(t, lx + lw, ly + lh);
										defs.push(`<clipPath id="${cid}"><rect x="${fmtNum(Math.min(cx0, cx2))}" y="${fmtNum(Math.min(cy0, cy2))}" width="${fmtNum(Math.abs(cx2 - cx0))}" height="${fmtNum(Math.abs(cy2 - cy0))}"/></clipPath>`);
									} else {
										const [cx0, cy0] = applyMat(t, lx, ly);
										const [cx1, cy1] = applyMat(t, lx + lw, ly);
										const [cx2, cy2] = applyMat(t, lx + lw, ly + lh);
										const [cx3, cy3] = applyMat(t, lx, ly + lh);
										defs.push(`<clipPath id="${cid}"><path d="M${fmtNum(cx0)} ${fmtNum(cy0)}L${fmtNum(cx1)} ${fmtNum(cy1)}L${fmtNum(cx2)} ${fmtNum(cy2)}L${fmtNum(cx3)} ${fmtNum(cy3)}Z"/></clipPath>`);
									}
									emit(`<g clip-path="url(#${cid})">${textMarkup}</g>`);
								} else {
									emit(textMarkup);
								}
							}
						}
					}
					break;
				}
				case 0x4036: { // DrawDriverString
					if (slice.byteLength >= 16) {
						const opts = dv.getUint32(4, true);
						// Bit 0 (CmapLookup) must be set; otherwise Glyphs are raw font glyph indices
						if ((opts & 0x01) === 0) break;
						const matrixPresent = dv.getUint32(8, true) !== 0;
						const glyphCount = dv.getUint32(12, true);
						if (glyphCount === 0 || glyphCount > MAX_STRING_CHARS) break;
						const realizedAdvance = (opts & 0x04) !== 0;
						const posOff = 16 + glyphCount * 2;
						const matOff = posOff + glyphCount * 8;
						if (matOff + (matrixPresent ? 24 : 0) > slice.byteLength) break;

						const driverMat = matrixPresent ? (readAffine(dv, matOff) ?? ID_MAT) : ID_MAT;
						const t = mulMat(driverMat, getXf());
						const brushObj = resolveBrushObj(flags, dv.getUint32(0, true));
						if (!brushObj) break;
						const fontObj = objects.get(flags & 0xff);
						const font: EmfPlusFont = fontObj?.kind === "font"
							? fontObj
							: { kind: "font", emSize: 12, sizeUnit: 2, bold: false, italic: false, underline: false, strikeout: false, familyName: "sans-serif" };

						const rawChars: string[] = [];
						for (let i = 0; i < glyphCount; i++) {
							rawChars.push(String.fromCharCode(dv.getUint16(16 + i * 2, true)));
						}
						const clean = stripCtrlChars(rawChars.join(""));
						if (!clean) break;

						const fs = computeFontPx(font, t, Math.hypot(driverMat.m21, driverMat.m22) || 1);
						const gx0 = dv.getFloat32(posOff, true);
						const gy0 = dv.getFloat32(posOff + 4, true);
						if (!Number.isFinite(gx0) || !Number.isFinite(gy0)) break;
						const [sx0, sy0] = applyMat(t, gx0, gy0);
						const textXf = buildTextTransform(t, sx0, sy0);
						const xfAttr = textXf.attr;

						if (realizedAdvance || glyphCount === 1) {
							const invTextMat = textXf.mat ? invertMat(textXf.mat) : null;
							const fill = brushFillAttrs(brushObj, invTextMat ? mulMat(t, invTextMat) : t);
							if (!fill) break;
							const styled = formatTextStyleAttrs(font, clean);
							emit(`<text x="${fmtNum(sx0)}" y="${fmtNum(sy0)}"${fill} font-family="${escXml(styled.fontFamily, true)}" font-size="${fmtNum(fs)}"${styled.extraAttrs} dominant-baseline="alphabetic"${xfAttr}>${styled.innerMarkup}</text>`);
						} else {
							const styledBase = formatTextStyleAttrs(font, clean);
							const scY = Math.hypot(t.m21, t.m22);
							const useMatrix = Boolean(xfAttr) && scY > 1e-6;
							const glyphMat: EmfAffine | null = useMatrix
								? { m11: t.m11 / scY, m12: t.m12 / scY, m21: t.m21 / scY, m22: t.m22 / scY, dx: t.dx, dy: t.dy }
								: null;
							const invGlyphMat = glyphMat ? invertMat(glyphMat) : null;
							const fill = brushFillAttrs(brushObj, invGlyphMat ? mulMat(t, invGlyphMat) : t);
							if (!fill) break;
							const tspans: string[] = [];
							for (let i = 0; i < glyphCount; i++) {
								const ch = stripCtrlChars(rawChars[i] ?? "");
								if (!ch) continue;
								const gx = dv.getFloat32(posOff + i * 8, true);
								const gy = dv.getFloat32(posOff + i * 8 + 4, true);
								if (!Number.isFinite(gx) || !Number.isFinite(gy)) continue;
								const [px, py] = useMatrix ? [gx * scY, gy * scY] : applyMat(t, gx, gy);
								const s = formatTextStyleAttrs(font, ch);
								tspans.push(`<tspan x="${fmtNum(px)}" y="${fmtNum(py)}">${s.innerMarkup}</tspan>`);
							}
							if (tspans.length > 0) {
								const matAttr = glyphMat
									? ` transform="matrix(${fmtNum(glyphMat.m11)} ${fmtNum(glyphMat.m12)} ${fmtNum(glyphMat.m21)} ${fmtNum(glyphMat.m22)} ${fmtNum(glyphMat.dx)} ${fmtNum(glyphMat.dy)})"`
									: "";
								emit(`<text${fill} font-family="${escXml(styledBase.fontFamily, true)}" font-size="${fmtNum(fs)}"${styledBase.extraAttrs} dominant-baseline="alphabetic"${matAttr}>${tspans.join("")}</text>`);
							}
						}
					}
					break;
				}
				case 0x4025: { // Save
					if (slice.byteLength >= 4 && stateStack.length < MAX_STATE_DEPTH) {
						stateStack.push({ stackIndex: dv.getUint32(0, true), state: cloneState(state) });
					}
					break;
				}
				case 0x4026: case 0x4029: { // Restore, EndContainer
					if (slice.byteLength >= 4) {
						const targetIdx = dv.getUint32(0, true);
						for (let i = stateStack.length - 1; i >= 0; i--) {
							if (stateStack[i]?.stackIndex === targetIdx) {
								state = stateStack[i]!.state;
								stateStack.length = i;
								cachedXf = null;
								break;
							}
						}
					}
					break;
				}
				case 0x4027: { // BeginContainer
					if (slice.byteLength >= 36 && stateStack.length < MAX_STATE_DEPTH) {
						const dest = readRect(dv, 0, false);
						const src = readRect(dv, 16, false);
						const stackIndex = dv.getUint32(32, true);
						stateStack.push({ stackIndex, state: cloneState(state) });
						if (dest && src && Math.abs(src[2]) > 1e-6 && Math.abs(src[3]) > 1e-6) {
							const sx = dest[2] / src[2];
							const sy = dest[3] / src[3];
							const localToParent: EmfAffine = {
								m11: sx, m12: 0, m21: 0, m22: sy,
								dx: dest[0] - src[0] * sx, dy: dest[1] - src[1] * sy,
							};
							const parentDevXf = mulMat(mulMat(state.world, getPageMat(state)), state.baseMat);
							state.baseMat = mulMat(localToParent, parentDevXf);
							state.world = { ...ID_MAT };
							state.pageUnit = 2;
							state.pageScale = 1;
							cachedXf = null;
						}
					}
					break;
				}
				case 0x4028: { // BeginContainerNoParams
					if (slice.byteLength >= 4 && stateStack.length < MAX_STATE_DEPTH) {
						stateStack.push({ stackIndex: dv.getUint32(0, true), state: cloneState(state) });
						state.baseMat = mulMat(mulMat(state.world, getPageMat(state)), state.baseMat);
						state.world = { ...ID_MAT };
						state.pageUnit = 2;
						state.pageScale = 1;
						cachedXf = null;
					}
					break;
				}
				case 0x402a: { // SetWorldTransform
					const m = readAffine(dv, 0);
					if (m) { state.world = m; cachedXf = null; }
					break;
				}
				case 0x402b: { // ResetWorldTransform
					state.world = { ...ID_MAT };
					cachedXf = null;
					break;
				}
				case 0x402c: { // MultiplyWorldTransform
					const m = readAffine(dv, 0);
					if (m) {
						state.world = (flags & 0x2000) !== 0 ? mulMat(state.world, m) : mulMat(m, state.world);
						cachedXf = null;
					}
					break;
				}
				case 0x402d: { // TranslateWorldTransform
					if (slice.byteLength >= 8) {
						const dx = dv.getFloat32(0, true), dy = dv.getFloat32(4, true);
						if (Number.isFinite(dx) && Number.isFinite(dy)) {
							const m: EmfAffine = { m11: 1, m12: 0, m21: 0, m22: 1, dx, dy };
							state.world = (flags & 0x2000) !== 0 ? mulMat(state.world, m) : mulMat(m, state.world);
							cachedXf = null;
						}
					}
					break;
				}
				case 0x402e: { // ScaleWorldTransform
					if (slice.byteLength >= 8) {
						const sx = dv.getFloat32(0, true), sy = dv.getFloat32(4, true);
						if (Number.isFinite(sx) && Number.isFinite(sy)) {
							const m: EmfAffine = { m11: sx, m12: 0, m21: 0, m22: sy, dx: 0, dy: 0 };
							state.world = (flags & 0x2000) !== 0 ? mulMat(state.world, m) : mulMat(m, state.world);
							cachedXf = null;
						}
					}
					break;
				}
				case 0x402f: { // RotateWorldTransform
					if (slice.byteLength >= 4) {
						const deg = dv.getFloat32(0, true);
						if (Number.isFinite(deg)) {
							const rad = (deg * Math.PI) / 180;
							const [c, s] = [Math.cos(rad), Math.sin(rad)];
							const m: EmfAffine = { m11: c, m12: s, m21: -s, m22: c, dx: 0, dy: 0 };
							state.world = (flags & 0x2000) !== 0 ? mulMat(state.world, m) : mulMat(m, state.world);
							cachedXf = null;
						}
					}
					break;
				}
				case 0x4030: { // SetPageTransform
					if (slice.byteLength >= 4) {
						const sc = dv.getFloat32(0, true);
						state.pageUnit = flags & 0xff;
						state.pageScale = Number.isFinite(sc) && sc > 1e-6 && sc < 1e6 ? sc : 1;
						cachedXf = null;
					}
					break;
				}
				case 0x4031: { // ResetClip
					state.clipIds = [];
					state.clipEmpty = false;
					break;
				}
				case 0x4032: { // SetClipRect
					const rect = readRect(dv, 0, false);
					if (rect) {
						const [x, y, w, h] = rect;
						const mode = (flags >>> 8) & 0x0f;
						if (Math.abs(w) <= 1e-6 || Math.abs(h) <= 1e-6) {
							if (mode === 0) {
								state.clipIds = [];
								state.clipEmpty = true;
							} else if (mode === 1) {
								state.clipEmpty = true;
							}
						} else {
							const t = getXf();
							if (Math.abs(t.m12) < 1e-6 && Math.abs(t.m21) < 1e-6) {
								const [x0, y0] = applyMat(t, x, y);
								const [x2, y2] = applyMat(t, x + w, y + h);
								applyClip(`<rect x="${fmtNum(Math.min(x0, x2))}" y="${fmtNum(Math.min(y0, y2))}" width="${fmtNum(Math.abs(x2 - x0))}" height="${fmtNum(Math.abs(y2 - y0))}"/>`, mode);
							} else {
								const [x0, y0] = applyMat(t, x, y);
								const [x1, y1] = applyMat(t, x + w, y);
								const [x2, y2] = applyMat(t, x + w, y + h);
								const [x3, y3] = applyMat(t, x, y + h);
								applyClip(`<path d="M${fmtNum(x0)} ${fmtNum(y0)}L${fmtNum(x1)} ${fmtNum(y1)}L${fmtNum(x2)} ${fmtNum(y2)}L${fmtNum(x3)} ${fmtNum(y3)}Z"/>`, mode);
							}
						}
					}
					break;
				}
				case 0x4033: { // SetClipPath
					const pathObj = objects.get(flags & 0xff);
					if (pathObj?.kind === "path") {
						const mode = (flags >>> 8) & 0x0f;
						const d = buildPathD(pathObj, getXf());
						if (d) {
							applyClip(`<path d="${d}" clip-rule="evenodd"/>`, mode);
						} else if (mode === 0) {
							state.clipIds = [];
							state.clipEmpty = true;
						} else if (mode === 1) {
							state.clipEmpty = true;
						}
					}
					break;
				}
				default:
					break;
			}
		} catch { /* skip malformed record */ }

		pos += recSize;
	}

	assembler.finalizeAll();
	if (drawables === 0 && !clearedPrior) return null;
	for (let i = activeClips.length - 1; i >= 0; i--) body.push("</g>");
	return `<svg xmlns="${SVG_NS}" viewBox="0 0 ${svgW} ${svgH}" width="${svgW}px" height="${svgH}px">${defs.length && body.length ? `<defs>${defs.join("")}</defs>` : ""}${body.join("")}</svg>`;
}
