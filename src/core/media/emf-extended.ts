import { isLegacySymbolFont, mapSymbolFontText } from "../ooxml/symbol-font-unicode";
import { isBmpBuffer, parseDibHeader } from "./dib-bmp";
import type { MetafileDimensions } from "./metafile-decoder";
import { isTiffBuffer, rgbaToPngBytes, tiffFirstPageToPng } from "./tiff-decoder";

const SVG_NS = "http://www.w3.org/2000/svg";
const MAX_SIDE = 8192;
const MAX_PIXELS = 25_000_000;

const EXTENDED_GDI_RECORDS = new Set([76, 77, 81, 83, 84, 114, 118]);
const GDI_DRAW_RECORDS = new Set([
	2, 3, 4, 5, 6, 7, 8, 15, 41, 42, 43, 44, 45, 46, 47, 54, 55, 56, 62, 63, 64,
	71, 72, 73, 74, 76, 77, 78, 79, 80, 81, 83, 84, 85, 86, 87, 88, 89, 90, 91,
	92, 96, 97, 114, 116, 118,
]);
const MAP_FACTORS: Readonly<Record<number, number>> = { 2: 10, 3: 100, 4: 100 / 25.4, 5: 1000 / 25.4, 6: 1440 / 25.4 };
const DASH_PATTERNS: Readonly<Record<number, readonly number[]>> = { 1: [3, 1.5], 2: [1, 1], 3: [3, 1, 1, 1], 4: [3, 1, 1, 1, 1, 1] };
const HEX_BYTE = Array.from({ length: 256 }, (_, i) => i.toString(16).padStart(2, "0"));

export type DecodedRasterExt = "png" | "jpeg" | "gif" | "webp";
export interface DetectedRasterImage { bytes: Uint8Array; ext: DecodedRasterExt; mimeType: string; width: number; height: number; }
export interface EmfRecordAnalysis { isEmf: boolean; hasEmfPlus: boolean; hasGdiDrawRecords: boolean; hasExtendedGdiRecords: boolean; }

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

const colorRefHex = (c: number): string => rgbHex(c & 0xff, (c >>> 8) & 0xff, (c >>> 16) & 0xff);

const matchSig = (b: Uint8Array, off: number, sig: readonly number[]): boolean => {
	if (b.byteLength < off + sig.length) return false;
	for (let i = 0; i < sig.length; i++) if (b[off + i] !== sig[i]) return false;
	return true;
};

const makeRaster = (bytes: Uint8Array, ext: DecodedRasterExt, dims: { width: number; height: number } | null): DetectedRasterImage => ({
	bytes, ext, mimeType: `image/${ext}`, width: dims?.width ?? 400, height: dims?.height ?? 300,
});

function parsePngDims(b: Uint8Array): { width: number; height: number } | null {
	if (b.byteLength < 24 || !matchSig(b, 12, [0x49, 0x48, 0x44, 0x52])) return null;
	const v = new DataView(b.buffer, b.byteOffset, b.byteLength);
	const [width, height] = [v.getUint32(16, false), v.getUint32(20, false)];
	return width > 0 && height > 0 ? { width, height } : null;
}

function parseJpegDims(b: Uint8Array): { width: number; height: number } | null {
	const len = b.byteLength;
	if (len < 4) return null;
	const v = new DataView(b.buffer, b.byteOffset, len);
	for (let off = 2; off < len - 1; ) {
		while (off < len && b[off] !== 0xff) off++;
		while (off < len && b[off] === 0xff) off++;
		if (off >= len) break;
		const m = b[off++] ?? 0;
		if (m === 0xd9 || m === 0xda) break;
		if (m === 0x01 || (m >= 0xd0 && m <= 0xd8)) continue;
		if (off + 2 > len) break;
		const segLen = v.getUint16(off, false);
		if (segLen < 2) break;
		if (m >= 0xc0 && m <= 0xcf && m !== 0xc4 && m !== 0xc8 && m !== 0xcc && off + 7 <= len) {
			const [height, width] = [v.getUint16(off + 3, false), v.getUint16(off + 5, false)];
			if (width > 0 && height > 0) return { width, height };
		}
		off += segLen;
	}
	return null;
}

function parseWebpDims(b: Uint8Array): { width: number; height: number } | null {
	if (b.byteLength < 25 || !matchSig(b, 12, [0x56, 0x50, 0x38])) return null;
	const v = new DataView(b.buffer, b.byteOffset, b.byteLength);
	const tag = b[15];
	if (tag === 0x20 && b.byteLength >= 30 && matchSig(b, 23, [0x9d, 0x01, 0x2a])) {
		const [width, height] = [v.getUint16(26, true) & 0x3fff, v.getUint16(28, true) & 0x3fff];
		return width > 0 && height > 0 ? { width, height } : null;
	}
	if (tag === 0x4c && b[20] === 0x2f) {
		const bits = v.getUint32(21, true);
		return { width: (bits & 0x3fff) + 1, height: ((bits >>> 14) & 0x3fff) + 1 };
	}
	if (tag === 0x58 && b.byteLength >= 30) {
		const width = ((b[24] ?? 0) | ((b[25] ?? 0) << 8) | ((b[26] ?? 0) << 16)) + 1;
		const height = ((b[27] ?? 0) | ((b[28] ?? 0) << 8) | ((b[29] ?? 0) << 16)) + 1;
		return width > 0 && height > 0 ? { width, height } : null;
	}
	return null;
}

/** Sniffs misnamed raster files (PNG/JPEG/GIF/WebP/TIFF/BMP) stored with metafile extensions. */
export function detectMisnamedRaster(b: Uint8Array): DetectedRasterImage | null {
	if (b.byteLength < 4) return null;
	if (matchSig(b, 0, [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])) return makeRaster(b, "png", parsePngDims(b));
	if (matchSig(b, 0, [0xff, 0xd8, 0xff])) return makeRaster(b, "jpeg", parseJpegDims(b));
	if (matchSig(b, 0, [0x47, 0x49, 0x46, 0x38]) && (b[4] === 0x37 || b[4] === 0x39) && b[5] === 0x61) {
		const v = b.byteLength >= 10 ? new DataView(b.buffer, b.byteOffset, b.byteLength) : null;
		const [w, h] = [v?.getUint16(6, true) ?? 0, v?.getUint16(8, true) ?? 0];
		return makeRaster(b, "gif", w > 0 && h > 0 ? { width: w, height: h } : null);
	}
	if (matchSig(b, 0, [0x52, 0x49, 0x46, 0x46]) && matchSig(b, 8, [0x57, 0x45, 0x42, 0x50])) return makeRaster(b, "webp", parseWebpDims(b));
	if (isTiffBuffer(b)) {
		try { const png = tiffFirstPageToPng(b); return makeRaster(png, "png", parsePngDims(png)); } catch { return null; }
	}
	if (isBmpBuffer(b)) {
		const dib = b.subarray(14);
		const hdr = parseDibHeader(dib);
		if (!hdr) return null;
		const pxOff = new DataView(b.buffer, b.byteOffset, b.byteLength).getUint32(10, true);
		const dec = decodeDibToRgba(dib, b.subarray(Math.min(pxOff >= 14 && pxOff < b.byteLength ? pxOff : 14 + hdr.pixelDataOffsetInDib, b.byteLength)));
		if (!dec) return null;
		return dec.encoded ?? makeRaster(rgbaToPngBytes(dec.rgba, dec.width, dec.height), "png", dec);
	}
	return null;
}

/** Wraps a decoded raster image into a standalone SVG with a base64 `<image>` element. */
export function buildRasterWrapperSvg(raster: DetectedRasterImage): string {
	const [w, h] = [Math.max(1, Math.round(raster.width)), Math.max(1, Math.round(raster.height))];
	return `<svg xmlns="${SVG_NS}" viewBox="0 0 ${w} ${h}" width="${w}px" height="${h}px"><image href="data:${raster.mimeType};base64,${uint8ToBase64(raster.bytes)}" x="0" y="0" width="${w}" height="${h}" preserveAspectRatio="none"/></svg>`;
}

const isValidEmf = (b: Uint8Array): boolean =>
	b.byteLength >= 88 && new DataView(b.buffer, b.byteOffset, b.byteLength).getUint32(0, true) === 1 &&
	new DataView(b.buffer, b.byteOffset, b.byteLength).getUint32(40, true) === 0x464d4520;

function walkEmf(bytes: Uint8Array, onRecord: (type: number, size: number, off: number, v: DataView) => void): boolean {
	if (!isValidEmf(bytes)) return false;
	const v = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	for (let off = 0; off + 8 <= bytes.byteLength; ) {
		const [type, size] = [v.getUint32(off, true), v.getUint32(off + 4, true)];
		if (size < 8 || off + size > bytes.byteLength) break;
		onRecord(type, size, off, v);
		if (type === 14) break;
		off += size;
	}
	return true;
}

/** Single-pass scan classifying EMF+ comments, classic GDI draw records, and extended GDI records. */
export function analyzeEmfRecords(bytes: Uint8Array): EmfRecordAnalysis {
	let hasEmfPlus = false, hasGdiDrawRecords = false, hasExtendedGdiRecords = false;
	const isEmf = walkEmf(bytes, (type, size, off, v) => {
		if (type === 70 && size >= 16) {
			const ds = v.getUint32(off + 8, true);
			if (ds >= 4 && 12 + ds <= size && v.getUint32(off + 12, true) === 0x2b464d45) hasEmfPlus = true;
		} else {
			if (GDI_DRAW_RECORDS.has(type)) hasGdiDrawRecords = true;
			if (EXTENDED_GDI_RECORDS.has(type)) hasExtendedGdiRecords = true;
		}
	});
	return { isEmf, hasEmfPlus, hasGdiDrawRecords, hasExtendedGdiRecords };
}

function concatChunks(chunks: readonly Uint8Array[], maxBytes?: number): Uint8Array {
	if (chunks.length === 1 && chunks[0]) {
		const c = chunks[0];
		return maxBytes && c.byteLength > maxBytes ? c.subarray(0, maxBytes) : c;
	}
	let total = 0;
	for (const c of chunks) total += c.byteLength;
	const outLen = maxBytes && maxBytes > 0 ? Math.min(total, maxBytes) : total;
	const out = new Uint8Array(outLen);
	for (let off = 0, i = 0; i < chunks.length && off < outLen; i++) {
		const c = chunks[i];
		if (!c) continue;
		const rem = outLen - off;
		out.set(c.byteLength <= rem ? c : c.subarray(0, rem), off);
		off += Math.min(c.byteLength, rem);
	}
	return out;
}

function decodeEmfPlusPixelBitmap(data: Uint8Array, pxOff: number, w: number, h: number, stride: number, fmt: number): DetectedRasterImage | null {
	if (w <= 0 || h <= 0 || w > MAX_SIDE || h > MAX_SIDE || w * h > MAX_PIXELS) return null;
	const bpp = fmt === 0x0e200b || fmt === 0x26200a || fmt === 0x022009 ? 32 : fmt === 0x021808 ? 24 : fmt === 0x021005 || fmt === 0x021006 || fmt === 0x061007 ? 16 : 0;
	if (!bpp) return null;
	const minRow = w * (bpp / 8);
	const absStride = stride !== 0 ? Math.abs(stride) : Math.ceil(minRow / 4) * 4;
	if (absStride < minRow || pxOff + (h - 1) * absStride + minRow > data.byteLength) return null;

	const rgba = new Uint8Array(w * h * 4);
	for (let y = 0; y < h; y++) {
		const sRow = pxOff + (stride < 0 ? h - 1 - y : y) * absStride;
		const dRow = y * w * 4;
		if (fmt === 0x0e200b) {
			for (let x = 0; x < w; x++) {
				const s = sRow + x * 4, d = dRow + x * 4, a = data[s + 3] ?? 0;
				if (!a) continue;
				const [b, g, r] = [data[s] ?? 0, data[s + 1] ?? 0, data[s + 2] ?? 0];
				if (a === 255) { rgba[d] = r; rgba[d + 1] = g; rgba[d + 2] = b; rgba[d + 3] = 255; }
				else {
					const half = a >>> 1;
					rgba[d] = Math.min(255, ((r * 255 + half) / a) | 0);
					rgba[d + 1] = Math.min(255, ((g * 255 + half) / a) | 0);
					rgba[d + 2] = Math.min(255, ((b * 255 + half) / a) | 0);
					rgba[d + 3] = a;
				}
			}
		} else if (bpp >= 24) {
			const step = bpp >>> 3, hasA = fmt === 0x26200a;
			for (let x = 0; x < w; x++) {
				const s = sRow + x * step, d = dRow + x * 4;
				rgba[d] = data[s + 2] ?? 0; rgba[d + 1] = data[s + 1] ?? 0; rgba[d + 2] = data[s] ?? 0;
				rgba[d + 3] = hasA ? (data[s + 3] ?? 255) : 255;
			}
		} else {
			const is565 = fmt === 0x021006, hasA = fmt === 0x061007;
			for (let x = 0; x < w; x++) {
				const s = sRow + x * 2, d = dRow + x * 4;
				const px = (data[s] ?? 0) | ((data[s + 1] ?? 0) << 8);
				const r5 = (px >>> (is565 ? 11 : 10)) & 0x1f;
				const g = is565 ? (px >>> 5) & 0x3f : (px >>> 5) & 0x1f;
				const b5 = px & 0x1f;
				rgba[d] = (r5 << 3) | (r5 >>> 2); rgba[d + 1] = is565 ? (g << 2) | (g >>> 4) : (g << 3) | (g >>> 2);
				rgba[d + 2] = (b5 << 3) | (b5 >>> 2); rgba[d + 3] = hasA && !(px & 0x8000) ? 0 : 255;
			}
		}
	}
	return makeRaster(rgbaToPngBytes(rgba, w, h), "png", { width: w, height: h });
}

const MAX_EMFPLUS_OBJECT_BYTES = 32 * 1024 * 1024;
const EMFPLUS_VECTOR_DRAW_RECORDS = new Set([
	0x400a, 0x400b, 0x400c, 0x400d, 0x400e, 0x400f, 0x4010, 0x4011,
	0x4012, 0x4013, 0x4014, 0x4015, 0x4016, 0x4017, 0x4018, 0x4019,
	0x401c, 0x4036,
]);

/** Extracts and concatenates all `EMR_COMMENT("EMF+")` payload chunks from an EMF buffer. */
export function extractEmfPlusStream(bytes: Uint8Array): Uint8Array | null {
	const chunks: Uint8Array[] = [];
	if (!walkEmf(bytes, (type, size, off, v) => {
		if (type === 70 && size >= 16) {
			const ds = v.getUint32(off + 8, true);
			if (ds > 4 && 12 + ds <= size && v.getUint32(off + 12, true) === 0x2b464d45) {
				chunks.push(bytes.subarray(off + 16, off + 12 + ds));
			}
		}
	}) || !chunks.length) return null;
	return concatChunks(chunks);
}

/** Assembles single-part and multi-chunk continued (`0x8000`) `EmfPlusObject` (`0x4008`) records. */
export function createEmfPlusObjectAssembler(
	onObject: (id: number, type: number, data: Uint8Array) => void
): { feed: (flags: number, slice: Uint8Array) => void; finalizeAll: () => void } {
	const pending = new Map<number, { id: number; type: number; totalSize: number; received: number; parts: Uint8Array[] }>();
	const finalize = (k: number): void => {
		const p = pending.get(k);
		if (!p) return;
		pending.delete(k);
		onObject(p.id, p.type, concatChunks(p.parts, p.totalSize));
	};
	return {
		feed(flags: number, slice: Uint8Array): void {
			const cont = (flags & 0x8000) !== 0;
			const objType = (flags >>> 8) & 0x7f;
			const objId = flags & 0xff;
			const key = (objType << 8) | objId;
			const cur = pending.get(key);
			const sv = slice.byteLength >= 4 ? new DataView(slice.buffer, slice.byteOffset, slice.byteLength) : null;
			if (!cur) {
				if (!cont) {
					onObject(objId, objType, slice);
				} else if (sv) {
					const totalSize = sv.getUint32(0, true);
					if (totalSize > MAX_EMFPLUS_OBJECT_BYTES) return;
					const first = slice.subarray(4);
					pending.set(key, { id: objId, type: objType, totalSize, received: first.byteLength, parts: [first] });
					if (totalSize > 0 && first.byteLength >= totalSize) finalize(key);
				}
			} else {
				const skipHdr = cont && sv !== null && sv.getUint32(0, true) === cur.totalSize;
				const part = skipHdr ? slice.subarray(4) : slice;
				if (cur.received + part.byteLength <= MAX_EMFPLUS_OBJECT_BYTES) {
					cur.parts.push(part);
					cur.received += part.byteLength;
				}
				if (!cont || (cur.totalSize > 0 && cur.received >= cur.totalSize)) finalize(key);
			}
		},
		finalizeAll(): void {
			for (const k of Array.from(pending.keys())) finalize(k);
		},
	};
}

/** Decodes an assembled `EmfPlusImage` (object type 5) bitmap payload into a raster image. */
export function decodeEmfPlusImageObject(data: Uint8Array): DetectedRasterImage | null {
	if (data.byteLength < 28) return null;
	const ov = new DataView(data.buffer, data.byteOffset, data.byteLength);
	if (ov.getUint32(4, true) !== 1) return null;
	const [w, h, stride, pFmt, bType] = [
		ov.getInt32(8, true), ov.getInt32(12, true), ov.getInt32(16, true),
		ov.getUint32(20, true), ov.getUint32(24, true),
	];
	if (bType === 0) return decodeEmfPlusPixelBitmap(data, 28, w, h, stride, pFmt);
	if (bType === 1) {
		const det = detectMisnamedRaster(data.subarray(28));
		if (!det) return null;
		return {
			...det,
			width: det.width !== 400 ? det.width : w > 0 ? w : det.width,
			height: det.height !== 300 ? det.height : h > 0 ? h : det.height,
		};
	}
	return null;
}

/** Converts an EMF+ `UnitType` enum value to device pixels at the given DPI. */
export function emfPlusUnitToPx(unit: number, dpi: number): number {
	switch (unit) {
		case 3: return dpi / 72; // UnitPoint
		case 4: return dpi; // UnitInch
		case 5: return dpi / 300; // UnitDocument
		case 6: return dpi / 25.4; // UnitMillimeter
		default: return 1; // UnitWorld / UnitDisplay / UnitPixel
	}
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
	const [umCx, umCy] = hdrSize >= 108 ? [v.getInt32(100, true), v.getInt32(104, true)] : [0, 0];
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

function readRelInt(data: Uint8Array, pos: number): [number, number] | null {
	if (pos >= data.byteLength) return null;
	const b0 = data[pos] ?? 0;
	if ((b0 & 0x80) === 0) return [(b0 & 0x40) !== 0 ? (b0 | ~0x7f) : (b0 & 0x7f), pos + 1];
	if (pos + 1 >= data.byteLength) return null;
	const v15 = ((b0 & 0x7f) << 8) | (data[pos + 1] ?? 0);
	return [(v15 & 0x4000) !== 0 ? (v15 | ~0x7fff) : v15, pos + 2];
}

function readThreeDrawPoints(slice: Uint8Array, dv: DataView, off: number, flags: number): Array<[number, number]> | null {
	const pts: Array<[number, number]> = [];
	if ((flags & 0x0800) !== 0) {
		let curX = 0, curY = 0, p = off;
		for (let i = 0; i < 3; i++) {
			const rx = readRelInt(slice, p); if (!rx) return null;
			const ry = readRelInt(slice, rx[1]); if (!ry) return null;
			curX += rx[0]; curY += ry[0]; p = ry[1];
			pts.push([curX, curY]);
		}
	} else if ((flags & 0x4000) !== 0) {
		if (off + 12 > slice.byteLength) return null;
		for (let i = 0; i < 3; i++) pts.push([dv.getInt16(off + i * 4, true), dv.getInt16(off + i * 4 + 2, true)]);
	} else {
		if (off + 24 > slice.byteLength) return null;
		for (let i = 0; i < 3; i++) {
			const x = dv.getFloat32(off + i * 8, true), y = dv.getFloat32(off + i * 8 + 4, true);
			if (!Number.isFinite(x) || !Number.isFinite(y)) return null;
			pts.push([x, y]);
		}
	}
	return pts;
}

function coversRect(x0: number, y0: number, w: number, h: number, rx: number, ry: number, rw: number, rh: number): boolean {
	if (rw <= 0 || rh <= 0) return true;
	const tolX = rw * 0.08 + 4, tolY = rh * 0.08 + 4;
	return x0 <= rx + tolX && y0 <= ry + tolY && x0 + w >= rx + rw - tolX && y0 + h >= ry + rh - tolY;
}

/** Extracts a single uncropped full-frame EmfPlusObject(Image) from `EMR_COMMENT("EMF+")`, returning `null` for composite EMF+. */
export function tryDecodeEmfPlusImage(bytes: Uint8Array): DetectedRasterImage | null {
	const stream = extractEmfPlusStream(bytes);
	if (!stream) return null;
	const sv = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
	const imageSlots = new Map<number, Uint8Array>();
	const allImages: Array<{ id: number; data: Uint8Array }> = [];
	const assembler = createEmfPlusObjectAssembler((id, type, data) => {
		if (type === 5) {
			imageSlots.set(id, data);
			allImages.push({ id, data });
		} else {
			imageSlots.delete(id);
		}
	});

	let dpiX = 96, dpiY = 96, hasHeaderDpi = false;
	let pageUnit = 2, pageScale = 1;
	let world: Affine = { ...ID_MAT };
	const draws: Array<{
		recType: number; flags: number; objId: number; rawImg: Uint8Array; slice: Uint8Array;
		world: Affine; pageUnit: number; pageScale: number;
	}> = [];

	for (let pos = 0; pos + 12 <= stream.byteLength; ) {
		const recType = sv.getUint16(pos, true), flags = sv.getUint16(pos + 2, true);
		const recSize = sv.getUint32(pos + 4, true), recDataSize = sv.getUint32(pos + 8, true);
		if (recSize < 12 || pos + recSize > stream.byteLength) break;
		const dStart = pos + 12;
		const slice = stream.subarray(dStart, dStart + Math.min(recDataSize, recSize - 12));

		if (EMFPLUS_VECTOR_DRAW_RECORDS.has(recType) || recType === 0x4032 || recType === 0x4033 || recType === 0x4034 || recType === 0x4027) {
			return null;
		}
		if (recType === 0x4001 && slice.byteLength >= 16) {
			const dx = sv.getUint32(dStart + 8, true), dy = sv.getUint32(dStart + 12, true);
			if (dx > 0 && dx < 10000 && dy > 0 && dy < 10000) { dpiX = dx; dpiY = dy; hasHeaderDpi = true; }
		} else if (recType === 0x4030 && slice.byteLength >= 4) {
			const sc = sv.getFloat32(dStart, true);
			pageUnit = flags & 0xff;
			pageScale = Number.isFinite(sc) && sc > 1e-6 && sc < 1e6 ? sc : 1;
		} else if (recType === 0x402a && slice.byteLength >= 24) {
			world = {
				m11: sv.getFloat32(dStart, true), m12: sv.getFloat32(dStart + 4, true),
				m21: sv.getFloat32(dStart + 8, true), m22: sv.getFloat32(dStart + 12, true),
				dx: sv.getFloat32(dStart + 16, true), dy: sv.getFloat32(dStart + 20, true),
			};
		} else if (recType === 0x402b) {
			world = { ...ID_MAT };
		} else if (recType === 0x402c && slice.byteLength >= 24) {
			const m: Affine = {
				m11: sv.getFloat32(dStart, true), m12: sv.getFloat32(dStart + 4, true),
				m21: sv.getFloat32(dStart + 8, true), m22: sv.getFloat32(dStart + 12, true),
				dx: sv.getFloat32(dStart + 16, true), dy: sv.getFloat32(dStart + 20, true),
			};
			world = (flags & 0x2000) !== 0 ? mulMat(world, m) : mulMat(m, world);
		} else if (recType === 0x402d && slice.byteLength >= 8) {
			const m: Affine = { m11: 1, m12: 0, m21: 0, m22: 1, dx: sv.getFloat32(dStart, true), dy: sv.getFloat32(dStart + 4, true) };
			world = (flags & 0x2000) !== 0 ? mulMat(world, m) : mulMat(m, world);
		} else if (recType === 0x402e && slice.byteLength >= 8) {
			const m: Affine = { m11: sv.getFloat32(dStart, true), m12: 0, m21: 0, m22: sv.getFloat32(dStart + 4, true), dx: 0, dy: 0 };
			world = (flags & 0x2000) !== 0 ? mulMat(world, m) : mulMat(m, world);
		} else if (recType === 0x402f && slice.byteLength >= 4) {
			const ang = sv.getFloat32(dStart, true);
			if (Number.isFinite(ang) && Math.abs(ang % 360) > 1e-3) return null;
		} else if (recType === 0x401a || recType === 0x401b) {
			if (draws.length >= 1) return null;
			const objId = flags & 0xff;
			const rawImg = imageSlots.get(objId);
			if (!rawImg) return null;
			draws.push({ recType, flags, objId, rawImg, slice, world: { ...world }, pageUnit, pageScale });
		} else if (recType === 0x4008) {
			assembler.feed(flags, slice);
		}
		pos += recSize;
	}
	assembler.finalizeAll();

	if (draws.length === 0) {
		if (allImages.length !== 1 || !allImages[0]) return null;
		return decodeEmfPlusImageObject(allImages[0].data);
	}

	const draw = draws[0]!;
	const dec = decodeEmfPlusImageObject(draw.rawImg);
	if (!dec) return null;
	if (Math.abs(draw.world.m12) > 1e-4 || Math.abs(draw.world.m21) > 1e-4 || draw.world.m11 <= 0 || draw.world.m22 <= 0) {
		return null;
	}

	if (draw.slice.byteLength >= 24) {
		const dv = new DataView(draw.slice.buffer, draw.slice.byteOffset, draw.slice.byteLength);
		const srcUnit = dv.getUint32(4, true);
		const [srcX, srcY, srcW, srcH] = [dv.getFloat32(8, true), dv.getFloat32(12, true), dv.getFloat32(16, true), dv.getFloat32(20, true)];
		if (srcUnit === 2 && Number.isFinite(srcW) && Number.isFinite(srcH) && (srcW !== 0 || srcH !== 0)) {
			const tolX = Math.min(0.51, dec.width * 0.05), tolY = Math.min(0.51, dec.height * 0.05);
			const tolW = Math.min(1, dec.width * 0.02), tolH = Math.min(1, dec.height * 0.02);
			if (srcW < 0 || srcH < 0 || srcX < -0.51 || srcX > tolX || srcY < -0.51 || srcY > tolY || Math.abs(srcW - dec.width) > tolW || Math.abs(srcH - dec.height) > tolH) {
				return null;
			}
		}

		let destRect: [number, number, number, number] | null = null;
		if (draw.recType === 0x401a) {
			const comp = (draw.flags & 0x4000) !== 0;
			if (draw.slice.byteLength >= (comp ? 32 : 40)) {
				const dx = comp ? dv.getInt16(24, true) : dv.getFloat32(24, true);
				const dy = comp ? dv.getInt16(26, true) : dv.getFloat32(28, true);
				const dw = comp ? dv.getInt16(28, true) : dv.getFloat32(32, true);
				const dh = comp ? dv.getInt16(30, true) : dv.getFloat32(36, true);
				if (!Number.isFinite(dx) || !Number.isFinite(dy) || !Number.isFinite(dw) || !Number.isFinite(dh) || dw <= 0 || dh <= 0) return null;
				destRect = [dx, dy, dw, dh];
			}
		} else if (draw.recType === 0x401b) {
			if (draw.slice.byteLength < 28 || dv.getUint32(24, true) !== 3) return null;
			const pts = readThreeDrawPoints(draw.slice, dv, 28, draw.flags);
			if (!pts || pts.length !== 3) return null;
			const [p0, p1, p2] = pts as [[number, number], [number, number], [number, number]];
			if (Math.abs(p1[1] - p0[1]) > 0.5 || Math.abs(p2[0] - p0[0]) > 0.5 || p1[0] <= p0[0] || p2[1] <= p0[1]) return null;
			destRect = [p0[0], p0[1], p1[0] - p0[0], p2[1] - p0[1]];
		}

		if (destRect) {
			const psX = emfPlusUnitToPx(draw.pageUnit, dpiX) * draw.pageScale;
			const psY = emfPlusUnitToPx(draw.pageUnit, dpiY) * draw.pageScale;
			const xf = mulMat(draw.world, { m11: psX, m12: 0, m21: 0, m22: psY, dx: 0, dy: 0 });
			const [x0, y0] = applyMat(xf, destRect[0], destRect[1]);
			const [x1, y1] = applyMat(xf, destRect[0] + destRect[2], destRect[1] + destRect[3]);
			const dwDev = Math.abs(x1 - x0), dhDev = Math.abs(y1 - y0);
			const dxDev = Math.min(x0, x1), dyDev = Math.min(y0, y1);
			const dev = resolveEmfDeviceRect(bytes, dec.width, dec.height, hasHeaderDpi ? dpiX : undefined, hasHeaderDpi ? dpiY : undefined);
			const matchesFrame = coversRect(dxDev, dyDev, dwDev, dhDev, dev.devOx, dev.devOy, dev.devW, dev.devH);
			const matchesBounds = dev.bounds ? coversRect(dxDev, dyDev, dwDev, dhDev, dev.bounds.l, dev.bounds.t, dev.bounds.w, dev.bounds.h) : false;
			if (!matchesFrame && !matchesBounds) return null;
		}
	}

	return dec;
}

// --- Shared DIB-to-RGBA decoder ---

interface MaskInfo { mask: number; shift: number; maxVal: number; }
interface DibDecodeOpts {
	hasSrcAlpha?: boolean; premultipliedAlpha?: boolean; constantAlpha?: number;
	crop?: { xSrc: number; ySrc: number; cxSrc: number; cySrc: number; bottomUpSrcCoords?: boolean };
}
interface DecodedDib { width: number; height: number; rgba: Uint8Array; encoded?: DetectedRasterImage; }

function buildMask(mask: number): MaskInfo {
	const u = mask >>> 0;
	if (!u) return { mask: 0, shift: 0, maxVal: 0 };
	let shift = 0, s = u;
	while ((s & 1) === 0 && shift < 32) { s >>>= 1; shift++; }
	return { mask: u, shift, maxVal: s >>> 0 };
}

const extractMask = (px: number, m: MaskInfo): number =>
	!m.maxVal ? 0 : m.maxVal === 255 ? ((px & m.mask) >>> m.shift) & 0xff : Math.min(255, Math.round(((((px & m.mask) >>> m.shift) >>> 0) * 255) / m.maxVal));

function decodeDibToRgba(bmi: Uint8Array, bits: Uint8Array, opts?: DibDecodeOpts): DecodedDib | null {
	if (bmi.byteLength < 12) return null;
	const v = new DataView(bmi.buffer, bmi.byteOffset, bmi.byteLength);
	const hdrSize = v.getUint32(0, true);
	if (hdrSize < 12 || hdrSize > bmi.byteLength || (hdrSize !== 12 && hdrSize < 40)) return null;

	const isCore = hdrSize === 12;
	const width = isCore ? v.getUint16(4, true) : v.getInt32(4, true);
	const rawH = isCore ? v.getUint16(6, true) : v.getInt32(8, true);
	const bitCount = isCore ? v.getUint16(10, true) : v.getUint16(14, true);
	const comp = isCore ? 0 : v.getUint32(16, true);
	const clrUsed = isCore ? 0 : v.getUint32(32, true);
	const height = Math.abs(rawH), bottomUp = rawH > 0;
	if (width <= 0 || height <= 0 || width > MAX_SIDE || height > MAX_SIDE || width * height > MAX_PIXELS) return null;
	if (comp === 4 || comp === 5) {
		const enc = detectMisnamedRaster(bits);
		return enc ? { width: enc.width, height: enc.height, rgba: new Uint8Array(0), encoded: enc } : null;
	}
	if (comp !== 0 && comp !== 3 && comp !== 6) return null;

	let [rM, gM, bM, aM] = [buildMask(0xff0000), buildMask(0xff00), buildMask(0xff), buildMask(0xff000000)];
	let extraMasks = 0;
	if (comp === 3 || comp === 6) {
		const need = comp === 6 ? 4 : 3;
		if (40 + need * 4 <= bmi.byteLength) {
			rM = buildMask(v.getUint32(40, true)); gM = buildMask(v.getUint32(44, true)); bM = buildMask(v.getUint32(48, true));
			if (comp === 6) aM = buildMask(v.getUint32(52, true));
			else if (hdrSize >= 56 && 56 <= bmi.byteLength && v.getUint32(52, true)) aM = buildMask(v.getUint32(52, true));
		}
		if (hdrSize === 40) extraMasks = need * 4;
	} else if (bitCount === 16) {
		[rM, gM, bM, aM] = [buildMask(0x7c00), buildMask(0x03e0), buildMask(0x001f), buildMask(0)];
	}

	const palOff = hdrSize + extraMasks, palStep = isCore ? 3 : 4;
	const palCount = bitCount <= 8 ? (clrUsed > 0 ? Math.min(clrUsed, 256) : 1 << bitCount) : 0;
	const palR = new Uint8Array(256), palG = new Uint8Array(256), palB = new Uint8Array(256);
	for (let i = 0; i < palCount && palOff + i * palStep + 3 <= bmi.byteLength; i++) {
		const o = palOff + i * palStep;
		palB[i] = bmi[o] ?? 0; palG[i] = bmi[o + 1] ?? 0; palR[i] = bmi[o + 2] ?? 0;
	}

	const rowStride = Math.floor((width * bitCount + 31) / 32) * 4;
	if (rowStride <= 0 || bits.byteLength < (height - 1) * rowStride + Math.ceil((width * bitCount) / 8)) return null;

	const constA = opts?.constantAlpha ?? 255;
	const useSrcA = opts?.hasSrcAlpha === true && bitCount === 32;
	const unpremul = opts?.premultipliedAlpha === true;
	const rgba = new Uint8Array(width * height * 4);
	const bv = new DataView(bits.buffer, bits.byteOffset, bits.byteLength);

	for (let y = 0; y < height; y++) {
		const sRow = (bottomUp ? height - 1 - y : y) * rowStride, dRow = y * width * 4;
		if (bitCount === 32) {
			const masked = comp === 3 || comp === 6;
			for (let x = 0; x < width; x++) {
				const s = sRow + x * 4, d = dRow + x * 4;
				let r: number, g: number, b: number, a: number;
				if (masked) {
					const px = bv.getUint32(s, true);
					r = extractMask(px, rM); g = extractMask(px, gM); b = extractMask(px, bM); a = useSrcA ? extractMask(px, aM) : 255;
				} else {
					b = bits[s] ?? 0; g = bits[s + 1] ?? 0; r = bits[s + 2] ?? 0; a = useSrcA ? (bits[s + 3] ?? 0) : 255;
				}
				if (useSrcA) {
					if (unpremul && a > 0 && a < 255) {
						const half = a >>> 1;
						r = Math.min(255, ((r * 255 + half) / a) | 0); g = Math.min(255, ((g * 255 + half) / a) | 0); b = Math.min(255, ((b * 255 + half) / a) | 0);
					} else if (unpremul && a === 0) { r = 0; g = 0; b = 0; }
					a = constA === 255 ? a : Math.round((a * constA) / 255);
				} else a = constA;
				rgba[d] = r; rgba[d + 1] = g; rgba[d + 2] = b; rgba[d + 3] = a;
			}
		} else if (bitCount === 24) {
			for (let x = 0; x < width; x++) {
				const s = sRow + x * 3, d = dRow + x * 4;
				rgba[d] = bits[s + 2] ?? 0; rgba[d + 1] = bits[s + 1] ?? 0; rgba[d + 2] = bits[s] ?? 0; rgba[d + 3] = constA;
			}
		} else if (bitCount === 16) {
			for (let x = 0; x < width; x++) {
				const s = sRow + x * 2, d = dRow + x * 4, px = (bits[s] ?? 0) | ((bits[s + 1] ?? 0) << 8);
				rgba[d] = extractMask(px, rM); rgba[d + 1] = extractMask(px, gM); rgba[d + 2] = extractMask(px, bM); rgba[d + 3] = constA;
			}
		} else if (bitCount === 8 || bitCount === 4 || bitCount === 1) {
			for (let x = 0; x < width; x++) {
				const idx = bitCount === 8 ? (bits[sRow + x] ?? 0)
					: bitCount === 4 ? ((x & 1) === 0 ? ((bits[sRow + (x >>> 1)] ?? 0) >>> 4) & 0xf : (bits[sRow + (x >>> 1)] ?? 0) & 0xf)
					: ((bits[sRow + (x >>> 3)] ?? 0) >>> (7 - (x & 7))) & 1;
				const d = dRow + x * 4;
				rgba[d] = palR[idx] ?? 0; rgba[d + 1] = palG[idx] ?? 0; rgba[d + 2] = palB[idx] ?? 0; rgba[d + 3] = constA;
			}
		} else return null;
	}

	const crop = opts?.crop;
	if (!crop || !crop.cxSrc || !crop.cySrc) return { width, height, rgba };
	const [srcW, srcH, flipX, flipY] = [Math.abs(crop.cxSrc), Math.abs(crop.cySrc), crop.cxSrc < 0, crop.cySrc < 0];
	const sx0 = flipX ? crop.xSrc + crop.cxSrc : crop.xSrc;
	let sy0 = flipY ? crop.ySrc + crop.cySrc : crop.ySrc;
	if (crop.bottomUpSrcCoords && bottomUp) sy0 = height - sy0 - srcH;
	if (!flipX && !flipY && ((sx0 === 0 && sy0 === 0 && srcW === width && srcH === height) || sx0 < 0 || sy0 < 0 || sx0 >= width || sy0 >= height || sx0 + srcW > width + 2 || sy0 + srcH > height + 2)) {
		return { width, height, rgba };
	}
	const cx = Math.max(0, Math.min(width - 1, sx0)), cy = Math.max(0, Math.min(height - 1, sy0));
	const outW = Math.max(1, Math.min(srcW, width - cx)), outH = Math.max(1, Math.min(srcH, height - cy));
	const cropped = new Uint8Array(outW * outH * 4);
	for (let y = 0; y < outH; y++) {
		const sy = cy + (flipY ? outH - 1 - y : y);
		for (let x = 0; x < outW; x++) {
			const s = (sy * width + cx + (flipX ? outW - 1 - x : x)) * 4, d = (y * outW + x) * 4;
			cropped[d] = rgba[s] ?? 0; cropped[d + 1] = rgba[s + 1] ?? 0; cropped[d + 2] = rgba[s + 2] ?? 0; cropped[d + 3] = rgba[s + 3] ?? 255;
		}
	}
	return { width: outW, height: outH, rgba: cropped };
}

// --- Extended GDI EMF-to-SVG Renderer ---

export interface EmfAffine { m11: number; m12: number; m21: number; m22: number; dx: number; dy: number; }
type Affine = EmfAffine;
interface GdiPen { kind: "pen"; isNull: boolean; color: string; width: number; style: number; isGeometric: boolean; lineCap: "round" | "square" | "butt"; lineJoin: "round" | "bevel" | "miter"; dashEntries?: number[]; }
interface GdiBrush { kind: "brush"; isNull: boolean; color: string; }
interface GdiFont { kind: "font"; faceName: string; height: number; escapement: number; weight: number; italic: boolean; underline: boolean; strikeOut: boolean; charSet: number; }
type GdiObj = GdiPen | GdiBrush | GdiFont;
interface GdiDc {
	world: Affine; mapMode: number; winOrgX: number; winOrgY: number; winExtX: number; winExtY: number;
	vpOrgX: number; vpOrgY: number; vpExtX: number; vpExtY: number;
	pen: GdiPen; brush: GdiBrush; font: GdiFont; textColor: string; bkColor: string;
	bkMode: number; polyFillMode: number; textAlign: number; curX: number; curY: number; clipIds: string[];
}

export const ID_MAT: EmfAffine = { m11: 1, m12: 0, m21: 0, m22: 1, dx: 0, dy: 0 };
export const mulMat = (a: EmfAffine, b: EmfAffine): EmfAffine => ({
	m11: a.m11 * b.m11 + a.m12 * b.m21, m12: a.m11 * b.m12 + a.m12 * b.m22,
	m21: a.m21 * b.m11 + a.m22 * b.m21, m22: a.m21 * b.m12 + a.m22 * b.m22,
	dx: a.dx * b.m11 + a.dy * b.m21 + b.dx, dy: a.dx * b.m12 + a.dy * b.m22 + b.dy,
});
export const applyMat = (m: EmfAffine, x: number, y: number): [number, number] => [x * m.m11 + y * m.m21 + m.dx, x * m.m12 + y * m.m22 + m.dy];

const mkBrush = (color: string, isNull = false): GdiBrush => ({ kind: "brush", isNull, color });
const mkPen = (color: string, isNull = false, width = 1): GdiPen => ({ kind: "pen", isNull, color, width, style: isNull ? 5 : 0, isGeometric: false, lineCap: "round", lineJoin: "round" });
const mkFont = (faceName: string): GdiFont => ({ kind: "font", faceName, height: 12, escapement: 0, weight: 400, italic: false, underline: false, strikeOut: false, charSet: 0 });

const STOCK_WHITE_BRUSH = mkBrush("#ffffff"), STOCK_NULL_BRUSH = mkBrush("none", true);
const STOCK_BLACK_PEN = mkPen("#000000"), STOCK_SANS = mkFont("sans-serif"), STOCK_MONO = mkFont("monospace");
const STOCK_OBJECTS: Readonly<Record<number, GdiObj>> = {
	0x80000000: STOCK_WHITE_BRUSH, 0x80000001: mkBrush("#c0c0c0"), 0x80000002: mkBrush("#808080"),
	0x80000003: mkBrush("#404040"), 0x80000004: mkBrush("#000000"), 0x80000005: STOCK_NULL_BRUSH,
	0x80000006: mkPen("#ffffff"), 0x80000007: STOCK_BLACK_PEN, 0x80000008: mkPen("none", true, 0),
	0x8000000a: STOCK_MONO, 0x8000000b: STOCK_MONO, 0x80000010: STOCK_MONO,
	0x8000000c: STOCK_SANS, 0x8000000d: STOCK_SANS, 0x8000000e: STOCK_SANS, 0x80000011: STOCK_SANS,
};

function decodeUtf16LeZ(bytes: Uint8Array, off: number, maxChars: number): string {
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

function decodeAnsiWithCharset(slice: Uint8Array, charSet: number): string {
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

function decodeRawBytesZ(bytes: Uint8Array, off: number, maxChars: number): string {
	let out = "";
	for (let i = 0; i < maxChars && off + i < bytes.byteLength; i++) {
		const code = bytes[off + i] ?? 0;
		if (!code) break;
		out += String.fromCharCode(code);
	}
	return out;
}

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

/** Pure TypeScript GDI EMF-to-SVG renderer covering text, gradients, bitmaps, transforms, paths, and clipping. */
export function tryRenderExtendedGdiEmf(bytes: Uint8Array, dims: MetafileDimensions): string | null {
	if (!isValidEmf(bytes)) return null;
	const v = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	const len = bytes.byteLength, hdrSize = v.getUint32(4, true);
	if (hdrSize < 88 || hdrSize > len) return null;

	const svgW = Math.max(1, Math.round(dims.width)), svgH = Math.max(1, Math.round(dims.height));
	const [bL, bT, bR, bB] = [v.getInt32(8, true), v.getInt32(12, true), v.getInt32(16, true), v.getInt32(20, true)];
	const [fL, fT, fR, fB] = [v.getInt32(24, true), v.getInt32(28, true), v.getInt32(32, true), v.getInt32(36, true)];
	const [devCx, devCy, mmCx, mmCy] = [v.getInt32(72, true), v.getInt32(76, true), v.getInt32(80, true), v.getInt32(84, true)];
	const [umCx, umCy] = hdrSize >= 108 ? [v.getInt32(100, true), v.getInt32(104, true)] : [0, 0];
	const pxPerMmX = umCx > 0 && devCx > 0 ? (devCx * 1000) / umCx : mmCx > 0 && devCx > 0 ? devCx / mmCx : 96 / 25.4;
	const pxPerMmY = umCy > 0 && devCy > 0 ? (devCy * 1000) / umCy : mmCy > 0 && devCy > 0 ? devCy / mmCy : 96 / 25.4;

	const fDevL = (fL / 100) * pxPerMmX, fDevT = (fT / 100) * pxPerMmY;
	const fDevW = (fR / 100) * pxPerMmX - fDevL, fDevH = (fB / 100) * pxPerMmY - fDevT;
	const bW = bR - bL, bH = bB - bT;
	const validFrame = fDevW > 0 && fDevH > 0 && devCx > 0 && mmCx > 0;
	const useFrame = validFrame && (!(bW > 0 && bH > 0) || (bL >= fDevL - (fDevW * 0.05 + 4) && bR <= fDevL + fDevW + (fDevW * 0.05 + 4) && bT >= fDevT - (fDevH * 0.05 + 4) && bB <= fDevT + fDevH + (fDevH * 0.05 + 4)));
	const [devOx, devOy, devW, devH] = useFrame ? [fDevL, fDevT, fDevW, fDevH] : bW > 0 && bH > 0 ? [bL, bT, bW, bH] : [0, 0, svgW, svgH];
	const devToSvg: Affine = { m11: svgW / devW, m12: 0, m21: 0, m22: svgH / devH, dx: -devOx * (svgW / devW), dy: -devOy * (svgH / devH) };
	const initExtX = Math.max(1, Math.round(devW)), initExtY = Math.max(1, Math.round(devH));

	let dc: GdiDc = {
		world: { ...ID_MAT }, mapMode: 1, winOrgX: 0, winOrgY: 0, winExtX: initExtX, winExtY: initExtY,
		vpOrgX: 0, vpOrgY: 0, vpExtX: initExtX, vpExtY: initExtY, pen: STOCK_BLACK_PEN, brush: STOCK_WHITE_BRUSH,
		font: STOCK_SANS, textColor: "#000000", bkColor: "#ffffff", bkMode: 2, polyFillMode: 1, textAlign: 0, curX: 0, curY: 0, clipIds: [],
	};

	const dcStack: GdiDc[] = [], objects = new Map<number, GdiObj>(), defs: string[] = [], body: string[] = [], gradCache = new Map<string, string>();
	let nextGrad = 1, nextClip = 1, activeClips: string[] = [], drawables = 0, cachedXf: Affine | null = null;
	let inPath = false, pathCmds: string[] = [], pathOpen = false;
	let pMinX = Infinity, pMinY = Infinity, pMaxX = -Infinity, pMaxY = -Infinity;
	let finishedPathD: string | null = null, finishedPathArea = false;

	const resetPath = (): void => { pathCmds = []; pathOpen = false; pMinX = Infinity; pMinY = Infinity; pMaxX = -Infinity; pMaxY = -Infinity; };
	const trackPt = (sx: number, sy: number): void => {
		if (sx < pMinX) pMinX = sx; if (sy < pMinY) pMinY = sy; if (sx > pMaxX) pMaxX = sx; if (sy > pMaxY) pMaxY = sy;
	};
	const getXf = (): Affine => {
		if (cachedXf) return cachedXf;
		let sx = 1, sy = 1;
		if (dc.mapMode !== 1) {
			sx = dc.winExtX ? dc.vpExtX / dc.winExtX : 1;
			sy = dc.winExtY ? dc.vpExtY / dc.winExtY : 1;
			if (dc.mapMode === 7) { const m = Math.min(Math.abs(sx), Math.abs(sy)); sx = sx < 0 ? -m : m; sy = sy < 0 ? -m : m; }
		}
		return (cachedXf = mulMat(mulMat(dc.world, { m11: sx, m12: 0, m21: 0, m22: sy, dx: dc.vpOrgX - dc.winOrgX * sx, dy: dc.vpOrgY - dc.winOrgY * sy }), devToSvg));
	};

	const emit = (markup: string): void => {
		if (activeClips.length !== 0 || dc.clipIds.length !== 0) {
			let common = 0;
			while (common < activeClips.length && common < dc.clipIds.length && activeClips[common] === dc.clipIds[common]) common++;
			for (let i = activeClips.length - 1; i >= common; i--) body.push("</g>");
			for (let i = common; i < dc.clipIds.length; i++) if (dc.clipIds[i]) body.push(`<g clip-path="url(#${dc.clipIds[i]})">`);
			activeClips = [...dc.clipIds];
		}
		body.push(markup);
		drawables++;
	};

	const pushClip = (inner: string, mode: number): void => {
		const cid = `c${nextClip++}`;
		defs.push(`<clipPath id="${cid}">${inner}</clipPath>`);
		dc.clipIds = mode === 5 ? [cid] : [...dc.clipIds, cid];
	};

	const paintAttrs = (t: Affine, fill: boolean, stroke: boolean, fillRule: boolean): string | null => {
		const hasF = fill && !dc.brush.isNull, hasS = stroke && !dc.pen.isNull;
		if (!hasF && !hasS) return null;
		let a = hasF ? ` fill="${dc.brush.color}"${fillRule ? ` fill-rule="${dc.polyFillMode === 2 ? "nonzero" : "evenodd"}"` : ""}` : ` fill="none"`;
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
	};

	const getGrad = (vert: boolean, c0: string, c1: string): string => {
		const key = `${vert ? "v" : "h"}:${c0}:${c1}`;
		const hit = gradCache.get(key);
		if (hit) return hit;
		const id = `g${nextGrad++}`;
		defs.push(`<linearGradient id="${id}" ${vert ? 'x1="0%" y1="0%" x2="0%" y2="100%"' : 'x1="0%" y1="0%" x2="100%" y2="0%"'}><stop offset="0%" stop-color="${c0}"/><stop offset="100%" stop-color="${c1}"/></linearGradient>`);
		gradCache.set(key, id);
		return id;
	};

	const emitGradRect = (x0: number, y0: number, x1: number, y1: number, c0: string, c1: string, vert: boolean): void => {
		const w = Math.abs(x1 - x0), h = Math.abs(y1 - y0);
		if (w <= 0 || h <= 0) return;
		const rev = vert ? y0 > y1 : x0 > x1;
		const fill = c0 === c1 ? c0 : `url(#${getGrad(vert, rev ? c1 : c0, rev ? c0 : c1)})`;
		emit(`<rect x="${fmtNum(Math.min(x0, x1))}" y="${fmtNum(Math.min(y0, y1))}" width="${fmtNum(w)}" height="${fmtNum(h)}" fill="${fill}"/>`);
	};

	const readPts = (recOff: number, recSize: number, ptOff: number, count: number, is16: boolean): Array<[number, number]> => {
		const step = is16 ? 4 : 8, n = Math.min(count, Math.max(0, Math.floor((recSize - ptOff) / step)));
		const pts: Array<[number, number]> = [];
		for (let i = 0; i < n; i++) {
			const p = recOff + ptOff + i * step;
			pts.push(is16 ? [v.getInt16(p, true), v.getInt16(p + 2, true)] : [v.getInt32(p, true), v.getInt32(p + 4, true)]);
		}
		return pts;
	};

	const emitPolyGroups = (groups: Array<Array<[number, number]>>, isPoly: boolean): void => {
		const t = getXf(), segs: string[] = [];
		for (const pts of groups) {
			for (let i = 0; i < pts.length; i++) {
				const pt = pts[i];
				if (!pt) continue;
				const [sx, sy] = applyMat(t, pt[0], pt[1]);
				if (inPath) trackPt(sx, sy);
				segs.push(`${i === 0 ? "M" : "L"}${fmtNum(sx)} ${fmtNum(sy)}`);
			}
			if (isPoly && pts.length > 0) segs.push("Z");
		}
		if (!segs.length) return;
		if (inPath) { pathCmds.push(segs.join("")); pathOpen = !isPoly; }
		else { const p = paintAttrs(t, isPoly, true, isPoly); if (p) emit(`<path d="${segs.join("")}"${p}/>`); }
	};

	const emitBlit = (
		xD: number, yD: number, cxD: number, cyD: number, xS: number, yS: number, cxS: number, cyS: number,
		offBmi: number, cbBmi: number, offBits: number, cbBits: number, recOff: number, recSize: number, dibOpts: DibDecodeOpts, rop?: number
	): void => {
		const t = getXf(), aligned = Math.abs(t.m12) < 1e-6 && Math.abs(t.m21) < 1e-6;
		if (!cbBmi || !cbBits) {
			const fill = rop === 0xff0062 ? "#ffffff" : rop === 0x42 ? "#000000" : rop === 0xf00021 && !dc.brush.isNull ? dc.brush.color : null;
			if (!fill) return;
			const [x0, y0] = applyMat(t, xD, yD), [x1, y1] = applyMat(t, xD + cxD, yD + cyD);
			if (aligned) {
				const rw = Math.abs(x1 - x0), rh = Math.abs(y1 - y0);
				if (rw > 0 && rh > 0) emit(`<rect x="${fmtNum(Math.min(x0, x1))}" y="${fmtNum(Math.min(y0, y1))}" width="${fmtNum(rw)}" height="${fmtNum(rh)}" fill="${fill}"/>`);
			} else {
				const [p1x, p1y] = applyMat(t, xD + cxD, yD), [p3x, p3y] = applyMat(t, xD, yD + cyD);
				emit(`<path d="M${fmtNum(x0)} ${fmtNum(y0)}L${fmtNum(p1x)} ${fmtNum(p1y)}L${fmtNum(x1)} ${fmtNum(y1)}L${fmtNum(p3x)} ${fmtNum(p3y)}Z" fill="${fill}"/>`);
			}
			return;
		}
		if (offBmi < 8 || offBits < 8 || offBmi + cbBmi > recSize || offBits + cbBits > recSize) return;
		const dec = decodeDibToRgba(
			bytes.subarray(recOff + offBmi, recOff + offBmi + cbBmi),
			bytes.subarray(recOff + offBits, recOff + offBits + cbBits),
			{ ...dibOpts, crop: { xSrc: xS, ySrc: yS, cxSrc: cxS, cySrc: cyS, bottomUpSrcCoords: dibOpts.crop?.bottomUpSrcCoords } }
		);
		if (!dec) return;
		const href = `data:${dec.encoded ? dec.encoded.mimeType : "image/png"};base64,${uint8ToBase64(dec.encoded ? dec.encoded.bytes : rgbaToPngBytes(dec.rgba, dec.width, dec.height))}`;
		if (aligned) {
			const [x0, y0] = applyMat(t, xD, yD), [x1, y1] = applyMat(t, xD + cxD, yD + cyD);
			const rw = Math.abs(x1 - x0), rh = Math.abs(y1 - y0);
			if (rw <= 0 || rh <= 0) return;
			const rx = Math.min(x0, x1), ry = Math.min(y0, y1), fx = x1 < x0, fy = y1 < y0;
			const xf = fx || fy ? ` transform="translate(${fmtNum(fx ? rx * 2 + rw : 0)} ${fmtNum(fy ? ry * 2 + rh : 0)}) scale(${fx ? -1 : 1} ${fy ? -1 : 1})"` : "";
			emit(`<image href="${href}" x="${fmtNum(rx)}" y="${fmtNum(ry)}" width="${fmtNum(rw)}" height="${fmtNum(rh)}" preserveAspectRatio="none"${xf}/>`);
		} else {
			const w = Math.abs(cxD), h = Math.abs(cyD);
			if (w <= 0 || h <= 0) return;
			emit(`<image href="${href}" x="${fmtNum(cxD < 0 ? xD + cxD : xD)}" y="${fmtNum(cyD < 0 ? yD + cyD : yD)}" width="${fmtNum(w)}" height="${fmtNum(h)}" preserveAspectRatio="none" transform="matrix(${fmtNum(t.m11)} ${fmtNum(t.m12)} ${fmtNum(t.m21)} ${fmtNum(t.m22)} ${fmtNum(t.dx)} ${fmtNum(t.dy)})"/>`);
		}
	};

	let off = hdrSize;
	const i32 = (d: number): number => v.getInt32(off + d, true);
	const u32 = (d: number): number => v.getUint32(off + d, true);
	const f32 = (d: number): number => v.getFloat32(off + d, true);

	while (off + 8 <= len) {
		const recType = u32(0), recSize = u32(4);
		if (recSize < 8 || off + recSize > len || recType === 14) break;
		try {
			switch (recType) {
				case 17: // SETMAPMODE
					if (recSize >= 12) {
						dc.mapMode = u32(8); cachedXf = null;
						if (dc.mapMode === 1) { dc.winExtX = initExtX; dc.winExtY = initExtY; dc.vpExtX = initExtX; dc.vpExtY = initExtY; }
						else if (MAP_FACTORS[dc.mapMode]) {
							const f = MAP_FACTORS[dc.mapMode]!, rDX = devCx > 0 ? devCx : initExtX, rDY = devCy > 0 ? devCy : initExtY;
							dc.winExtX = Math.round((mmCx > 0 ? mmCx : rDX / (96 / 25.4)) * f);
							dc.winExtY = Math.round((mmCy > 0 ? mmCy : rDY / (96 / 25.4)) * f);
							dc.vpExtX = rDX; dc.vpExtY = -rDY;
						}
					}
					break;
				case 10: case 12: // SETWINDOWORGEX, SETVIEWPORTORGEX
					if (recSize >= 16) {
						if (recType === 10) { dc.winOrgX = i32(8); dc.winOrgY = i32(12); } else { dc.vpOrgX = i32(8); dc.vpOrgY = i32(12); }
						cachedXf = null;
					}
					break;
				case 9: case 11: // SETWINDOWEXTEX, SETVIEWPORTEXTEX
					if (recSize >= 16 && (dc.mapMode === 7 || dc.mapMode === 8)) {
						const [cx, cy] = [i32(8), i32(12)];
						if (recType === 9) { if (cx) dc.winExtX = cx; if (cy) dc.winExtY = cy; } else { if (cx) dc.vpExtX = cx; if (cy) dc.vpExtY = cy; }
						cachedXf = null;
					}
					break;
				case 32: case 31: // SCALEWINDOWEXTEX, SCALEVIEWPORTEXTEX
					if (recSize >= 24 && (dc.mapMode === 7 || dc.mapMode === 8)) {
						const [xn, xd, yn, yd] = [i32(8), i32(12), i32(16), i32(20)];
						if (recType === 32) { if (xn && xd) dc.winExtX = (dc.winExtX * xn) / xd; if (yn && yd) dc.winExtY = (dc.winExtY * yn) / yd; }
						else { if (xn && xd) dc.vpExtX = (dc.vpExtX * xn) / xd; if (yn && yd) dc.vpExtY = (dc.vpExtY * yn) / yd; }
						cachedXf = null;
					}
					break;
				case 35: case 36: // SETWORLDTRANSFORM, MODIFYWORLDTRANSFORM
					if (recSize >= (recType === 35 ? 32 : 36)) {
						const xf: Affine = { m11: f32(8), m12: f32(12), m21: f32(16), m22: f32(20), dx: f32(24), dy: f32(28) };
						const m = recType === 35 ? 4 : u32(32);
						if (m === 1) dc.world = { ...ID_MAT }; else if (m === 2) dc.world = mulMat(xf, dc.world);
						else if (m === 3) dc.world = mulMat(dc.world, xf); else if (m === 4) dc.world = xf;
						cachedXf = null;
					}
					break;
				case 33: dcStack.push({ ...dc, world: { ...dc.world }, clipIds: [...dc.clipIds] }); break; // SAVEDC
				case 34: // RESTOREDC
					if (recSize >= 12) {
						const rel = i32(8), idx = rel < 0 ? dcStack.length + rel : rel - 1;
						if (idx >= 0 && idx < dcStack.length) { const r = dcStack[idx]; if (r) { dc = r; cachedXf = null; } dcStack.length = idx; }
					}
					break;
				case 18: if (recSize >= 12) dc.bkMode = u32(8); break;
				case 25: if (recSize >= 12) dc.bkColor = colorRefHex(u32(8)); break;
				case 24: if (recSize >= 12) dc.textColor = colorRefHex(u32(8)); break;
				case 22: if (recSize >= 12) dc.textAlign = u32(8); break;
				case 19: if (recSize >= 12) dc.polyFillMode = u32(8); break;
				case 40: if (recSize >= 12) objects.delete(u32(8)); break;
				case 38: // CREATEPEN
					if (recSize >= 28) {
						const style = u32(12) & 0x0f, w = Math.abs(i32(16));
						objects.set(u32(8), { kind: "pen", isNull: style === 5, color: colorRefHex(u32(24)), width: w, style, isGeometric: w > 1, lineCap: "round", lineJoin: "round" });
					}
					break;
				case 95: // EXTCREATEPEN
					if (recSize >= 52) {
						const ps = u32(28), style = ps & 0x0f, cap = ps & 0x0f00, join = ps & 0xf000, nDash = u32(48);
						const pen: GdiPen = {
							kind: "pen", isNull: style === 5 || u32(36) === 1, color: colorRefHex(u32(40)), width: u32(32), style,
							isGeometric: (ps & 0x0f0000) === 0x010000,
							lineCap: cap === 0x0100 ? "square" : cap === 0x0200 ? "butt" : "round",
							lineJoin: join === 0x1000 ? "bevel" : join === 0x2000 ? "miter" : "round",
						};
						if (style === 7 && nDash > 0 && 52 + nDash * 4 <= recSize) pen.dashEntries = Array.from({ length: nDash }, (_, i) => u32(52 + i * 4));
						objects.set(u32(8), pen);
					}
					break;
				case 39: if (recSize >= 24) objects.set(u32(8), mkBrush(colorRefHex(u32(16)), u32(12) === 1)); break; // CREATEBRUSHINDIRECT
				case 93: case 94: if (recSize >= 12) objects.set(u32(8), STOCK_NULL_BRUSH); break;
				case 82: // EXTCREATEFONTINDIRECTW
					if (recSize >= 104) {
						const lfH = i32(12);
						objects.set(u32(8), {
							kind: "font", faceName: decodeUtf16LeZ(bytes, off + 40, 32).trim() || "sans-serif",
							height: lfH ? Math.abs(lfH) : 12, escapement: i32(20), weight: i32(28),
							italic: (bytes[off + 32] ?? 0) !== 0, underline: (bytes[off + 33] ?? 0) !== 0, strikeOut: (bytes[off + 34] ?? 0) !== 0,
							charSet: bytes[off + 35] ?? 0,
						});
					}
					break;
				case 37: // SELECTOBJECT
					if (recSize >= 12) {
						const h = u32(8), obj = (h & 0x80000000) !== 0 ? (STOCK_OBJECTS[h >>> 0] ?? null) : (objects.get(h) ?? null);
						if (obj?.kind === "pen") dc.pen = obj; else if (obj?.kind === "brush") dc.brush = obj; else if (obj?.kind === "font") dc.font = obj;
					}
					break;
				case 59: inPath = true; finishedPathD = null; finishedPathArea = false; resetPath(); break;
				case 60:
					inPath = false; finishedPathD = pathCmds.length ? pathCmds.join("") : null;
					finishedPathArea = Number.isFinite(pMinX) && Number.isFinite(pMinY) && pMaxX - pMinX > 0.01 && pMaxY - pMinY > 0.01;
					break;
				case 68: inPath = false; finishedPathD = null; finishedPathArea = false; resetPath(); break;
				case 61: if (inPath && pathCmds.length) { pathCmds.push("Z"); pathOpen = false; } break;
				case 62: case 63: case 64: // FILL/STROKEANDFILL/STROKEPATH
					if (finishedPathD) {
						const p = paintAttrs(getXf(), recType !== 64, recType !== 62, recType !== 64);
						if (p) emit(`<path d="${finishedPathD}"${p}/>`);
					}
					finishedPathD = null; finishedPathArea = false;
					break;
				case 67: // SELECTCLIPPATH
					if (recSize >= 12) {
						const mode = u32(8), d = finishedPathD, area = finishedPathArea;
						finishedPathD = null; finishedPathArea = false;
						if (d && area && (mode === 5 || mode === 1)) pushClip(`<path d="${d}" clip-rule="${dc.polyFillMode === 2 ? "nonzero" : "evenodd"}"/>`, mode);
						else if (mode === 5 && !d) dc.clipIds = [];
					}
					break;
				case 75: // EXTSELECTCLIPRGN
					if (recSize >= 16) {
						const cb = u32(8), mode = u32(12);
						if (mode === 5 && cb === 0) dc.clipIds = [];
						else if ((mode === 5 || mode === 1) && cb >= 32 && recSize >= 48) {
							const rOff = off + 16, nCnt = v.getUint32(rOff + 8, true), rects: string[] = [];
							const addRect = (ro: number): void => {
								const [x0, y0] = applyMat(devToSvg, v.getInt32(ro, true), v.getInt32(ro + 4, true));
								const [x1, y1] = applyMat(devToSvg, v.getInt32(ro + 8, true), v.getInt32(ro + 12, true));
								const rw = Math.abs(x1 - x0), rh = Math.abs(y1 - y0);
								if (rw > 0.01 && rh > 0.01) rects.push(`<rect x="${fmtNum(Math.min(x0, x1))}" y="${fmtNum(Math.min(y0, y1))}" width="${fmtNum(rw)}" height="${fmtNum(rh)}"/>`);
							};
							if (nCnt > 0) for (let i = 0, m = Math.min(nCnt, Math.floor((recSize - 48) / 16)); i < m; i++) addRect(rOff + 32 + i * 16);
							else addRect(rOff + 16);
							if (rects.length) pushClip(rects.join(""), mode); else if (mode === 5) dc.clipIds = [];
						}
					}
					break;
				case 30: // INTERSECTCLIPRECT
					if (recSize >= 24) {
						const [l, top, r, b] = [i32(8), i32(12), i32(16), i32(20)], t = getXf();
						const [x0, y0] = applyMat(t, l, top), [x1, y1] = applyMat(t, r, top), [x2, y2] = applyMat(t, r, b), [x3, y3] = applyMat(t, l, b);
						if (Math.max(x0, x1, x2, x3) - Math.min(x0, x1, x2, x3) > 0.01 && Math.max(y0, y1, y2, y3) - Math.min(y0, y1, y2, y3) > 0.01) {
							pushClip(`<path d="M${fmtNum(x0)} ${fmtNum(y0)}L${fmtNum(x1)} ${fmtNum(y1)}L${fmtNum(x2)} ${fmtNum(y2)}L${fmtNum(x3)} ${fmtNum(y3)}Z"/>`, 1);
						}
					}
					break;
				case 27: // MOVETOEX
					if (recSize >= 16) {
						dc.curX = i32(8); dc.curY = i32(12);
						if (inPath) { const [sx, sy] = applyMat(getXf(), dc.curX, dc.curY); trackPt(sx, sy); pathCmds.push(`M${fmtNum(sx)} ${fmtNum(sy)}`); pathOpen = true; }
					}
					break;
				case 54: case 6: case 89: { // LINETO, POLYLINETO, POLYLINETO16
					const pts: Array<[number, number]> = recType === 54 ? (recSize >= 16 ? [[i32(8), i32(12)]] : []) : (recSize >= 28 ? readPts(off, recSize, 28, u32(24), recType === 89) : []);
					if (pts.length) {
						const t = getXf(), [sx0, sy0] = applyMat(t, dc.curX, dc.curY), segs: string[] = [];
						if (!inPath || !pathOpen) { if (inPath) trackPt(sx0, sy0); segs.push(`M${fmtNum(sx0)} ${fmtNum(sy0)}`); }
						for (const [px, py] of pts) { const [sx, sy] = applyMat(t, px, py); if (inPath) trackPt(sx, sy); segs.push(`L${fmtNum(sx)} ${fmtNum(sy)}`); }
						if (inPath) { pathCmds.push(segs.join("")); pathOpen = true; }
						else { const p = paintAttrs(t, false, true, false); if (p) emit(`<path d="${segs.join("")}"${p}/>`); }
						const last = pts[pts.length - 1]; if (last) { dc.curX = last[0]; dc.curY = last[1]; }
					}
					break;
				}
				case 2: case 85: case 5: case 88: // POLYBEZIER/16, POLYBEZIERTO/16
					if (recSize >= 28) {
						const isTo = recType === 5 || recType === 88, pts = readPts(off, recSize, 28, u32(24), recType === 85 || recType === 88);
						if (pts.length >= (isTo ? 3 : 4)) {
							const t = getXf(), [stX, stY] = isTo ? [dc.curX, dc.curY] : (pts[0] ?? [0, 0]), [sx0, sy0] = applyMat(t, stX, stY), segs: string[] = [];
							if (!isTo || !inPath || !pathOpen) { if (inPath) trackPt(sx0, sy0); segs.push(`M${fmtNum(sx0)} ${fmtNum(sy0)}`); }
							for (let i = isTo ? 0 : 1; i + 2 < pts.length; i += 3) {
								const [p1, p2, p3] = [pts[i], pts[i + 1], pts[i + 2]];
								if (!p1 || !p2 || !p3) continue;
								const [x1, y1] = applyMat(t, p1[0], p1[1]), [x2, y2] = applyMat(t, p2[0], p2[1]), [x3, y3] = applyMat(t, p3[0], p3[1]);
								if (inPath) { trackPt(x1, y1); trackPt(x2, y2); trackPt(x3, y3); }
								segs.push(`C${fmtNum(x1)} ${fmtNum(y1)} ${fmtNum(x2)} ${fmtNum(y2)} ${fmtNum(x3)} ${fmtNum(y3)}`);
							}
							if (inPath) { pathCmds.push(segs.join("")); pathOpen = true; }
							else { const p = paintAttrs(t, false, true, false); if (p) emit(`<path d="${segs.join("")}"${p}/>`); }
							if (isTo) { const last = pts[Math.floor(pts.length / 3) * 3 - 1]; if (last) { dc.curX = last[0]; dc.curY = last[1]; } }
						}
					}
					break;
				case 3: case 86: case 4: case 87: // POLYGON/16, POLYLINE/16
					if (recSize >= 28) {
						const pts = readPts(off, recSize, 28, u32(24), recType === 86 || recType === 87);
						if (pts.length >= 2) emitPolyGroups([pts], recType === 3 || recType === 86);
					}
					break;
				case 8: case 91: case 7: case 90: // POLYPOLYGON/16, POLYPOLYLINE/16
					if (recSize >= 32) {
						const nPolys = u32(24), countsEnd = 32 + nPolys * 4;
						if (nPolys > 0 && countsEnd <= recSize) {
							const pts = readPts(off, recSize, countsEnd, u32(28), recType === 91 || recType === 90);
							const groups: Array<Array<[number, number]>> = [];
							for (let i = 0, pIdx = 0; i < nPolys; i++) {
								const c = u32(32 + i * 4);
								if (pIdx + c > pts.length) break;
								groups.push(pts.slice(pIdx, pIdx + c)); pIdx += c;
							}
							emitPolyGroups(groups, recType === 8 || recType === 91);
						}
					}
					break;
				case 43: // RECTANGLE
					if (recSize >= 24) {
						const [l, top, r, b] = [i32(8), i32(12), i32(16), i32(20)], t = getXf();
						const [x0, y0] = applyMat(t, l, top), [x1, y1] = applyMat(t, r, top), [x2, y2] = applyMat(t, r, b), [x3, y3] = applyMat(t, l, b);
						const d = `M${fmtNum(x0)} ${fmtNum(y0)}L${fmtNum(x1)} ${fmtNum(y1)}L${fmtNum(x2)} ${fmtNum(y2)}L${fmtNum(x3)} ${fmtNum(y3)}Z`;
						if (inPath) { trackPt(x0, y0); trackPt(x1, y1); trackPt(x2, y2); trackPt(x3, y3); pathCmds.push(d); pathOpen = false; }
						else {
							const p = paintAttrs(t, true, true, false);
							if (p) emit(Math.abs(t.m12) < 1e-6 && Math.abs(t.m21) < 1e-6
								? `<rect x="${fmtNum(Math.min(x0, x2))}" y="${fmtNum(Math.min(y0, y2))}" width="${fmtNum(Math.abs(x2 - x0))}" height="${fmtNum(Math.abs(y2 - y0))}"${p}/>`
								: `<path d="${d}"${p}/>`);
						}
					}
					break;
				case 44: // ROUNDRECT
					if (recSize >= 32) {
						const t = getXf(), [x0, y0] = applyMat(t, i32(8), i32(12)), [x2, y2] = applyMat(t, i32(16), i32(20));
						const rx = Math.min(x0, x2), ry = Math.min(y0, y2), rw = Math.abs(x2 - x0), rh = Math.abs(y2 - y0);
						const crx = Math.min(rw / 2, (Math.abs(i32(24)) / 2) * Math.hypot(t.m11, t.m12));
						const cry = Math.min(rh / 2, (Math.abs(i32(28)) / 2) * Math.hypot(t.m21, t.m22));
						if (inPath) {
							trackPt(rx, ry); trackPt(rx + rw, ry + rh);
							const kx = crx * 0.55228475, ky = cry * 0.55228475;
							pathCmds.push(
								`M${fmtNum(rx + crx)} ${fmtNum(ry)}L${fmtNum(rx + rw - crx)} ${fmtNum(ry)}` +
								`C${fmtNum(rx + rw - crx + kx)} ${fmtNum(ry)} ${fmtNum(rx + rw)} ${fmtNum(ry + cry - ky)} ${fmtNum(rx + rw)} ${fmtNum(ry + cry)}` +
								`L${fmtNum(rx + rw)} ${fmtNum(ry + rh - cry)}C${fmtNum(rx + rw)} ${fmtNum(ry + rh - cry + ky)} ${fmtNum(rx + rw - crx + kx)} ${fmtNum(ry + rh)} ${fmtNum(rx + rw - crx)} ${fmtNum(ry + rh)}` +
								`L${fmtNum(rx + crx)} ${fmtNum(ry + rh)}C${fmtNum(rx + crx - kx)} ${fmtNum(ry + rh)} ${fmtNum(rx)} ${fmtNum(ry + rh - cry + ky)} ${fmtNum(rx)} ${fmtNum(ry + rh - cry)}` +
								`L${fmtNum(rx)} ${fmtNum(ry + cry)}C${fmtNum(rx)} ${fmtNum(ry + cry - ky)} ${fmtNum(rx + crx - kx)} ${fmtNum(ry)} ${fmtNum(rx + crx)} ${fmtNum(ry)}Z`
							);
							pathOpen = false;
						} else {
							const p = paintAttrs(t, true, true, false);
							if (p) emit(`<rect x="${fmtNum(rx)}" y="${fmtNum(ry)}" width="${fmtNum(rw)}" height="${fmtNum(rh)}" rx="${fmtNum(crx)}" ry="${fmtNum(cry)}"${p}/>`);
						}
					}
					break;
				case 42: // ELLIPSE
					if (recSize >= 24) {
						const [l, top, r, b] = [i32(8), i32(12), i32(16), i32(20)], t = getXf();
						const cxL = (l + r) / 2, cyL = (top + b) / 2, rxL = Math.abs(r - l) / 2, ryL = Math.abs(b - top) / 2;
						const [cx, cy] = applyMat(t, cxL, cyL), erx = Math.hypot(rxL * t.m11, ryL * t.m21), ery = Math.hypot(rxL * t.m12, ryL * t.m22);
						if (inPath || t.m12 !== 0 || t.m21 !== 0) {
							const k = 0.55228475;
							const pt = (x: number, y: number): string => { const [sx, sy] = applyMat(t, cxL + x * rxL, cyL + y * ryL); return `${fmtNum(sx)} ${fmtNum(sy)}`; };
							const d = `M${pt(1, 0)}C${pt(1, k)} ${pt(k, 1)} ${pt(0, 1)}C${pt(-k, 1)} ${pt(-1, k)} ${pt(-1, 0)}C${pt(-1, -k)} ${pt(-k, -1)} ${pt(0, -1)}C${pt(k, -1)} ${pt(1, -k)} ${pt(1, 0)}Z`;
							if (inPath) { trackPt(cx - erx, cy - ery); trackPt(cx + erx, cy + ery); pathCmds.push(d); pathOpen = false; }
							else { const p = paintAttrs(t, true, true, false); if (p && rxL > 0 && ryL > 0) emit(`<path d="${d}"${p}/>`); }
						} else {
							const p = paintAttrs(t, true, true, false);
							if (p && erx > 0 && ery > 0) emit(`<ellipse cx="${fmtNum(cx)}" cy="${fmtNum(cy)}" rx="${fmtNum(erx)}" ry="${fmtNum(ery)}"${p}/>`);
						}
					}
					break;
				case 84: case 83: // EXTTEXTOUTW, EXTTEXTOUTA
					if (recSize >= 56 && !inPath) {
						const refX = dc.textAlign & 1 ? dc.curX : i32(36), refY = dc.textAlign & 1 ? dc.curY : i32(40);
						const nChars = u32(44), offStr = u32(48), fOpts = u32(52), t = getXf();
						if ((fOpts & 0x02) !== 0 && (fOpts & 0x100) === 0 && recSize >= 72) {
							const [rl, rt, rr, rb] = [i32(56), i32(60), i32(64), i32(68)];
							if (rr > rl && rb > rt) {
								const [bx0, by0] = applyMat(t, rl, rt), [bx1, by1] = applyMat(t, rr, rb);
								const bw = Math.abs(bx1 - bx0), bh = Math.abs(by1 - by0);
								if (bw > 0 && bh > 0) emit(`<rect x="${fmtNum(Math.min(bx0, bx1))}" y="${fmtNum(Math.min(by0, by1))}" width="${fmtNum(bw)}" height="${fmtNum(bh)}" fill="${dc.bkColor}"/>`);
							}
						}
						if ((fOpts & 0x10) === 0 && nChars > 0 && offStr >= 56) {
							const isLegacySym = isLegacySymbolFont(dc.font.faceName);
							const raw = recType === 84
								? (offStr + nChars * 2 <= recSize ? decodeUtf16LeZ(bytes, off + offStr, nChars) : "")
								: (offStr + nChars <= recSize
									? (isLegacySym
										? decodeRawBytesZ(bytes, off + offStr, nChars)
										: decodeAnsiWithCharset(bytes.subarray(off + offStr, off + offStr + nChars), dc.font.charSet))
									: "");
							const clean = stripCtrlChars(raw);
							if (clean) {
								const [sx, sy] = applyMat(t, refX, refY), scX = Math.hypot(t.m11, t.m12), scY = Math.hypot(t.m21, t.m22);
								const fs = Math.max(1, dc.font.height * (scY > 0 ? scY : scX || 1));
								const hA = dc.textAlign & 6, vA = dc.textAlign & 24;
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
								const wt = normWt ? ` font-weight="${normWt}"` : "", it = resolvedFont.italic ? ' font-style="italic"' : "";
								const deco = dc.font.underline && dc.font.strikeOut ? ' text-decoration="underline line-through"' : dc.font.underline ? ' text-decoration="underline"' : dc.font.strikeOut ? ' text-decoration="line-through"' : "";
								const rot = (Math.abs(t.m12) > 1e-6 || Math.abs(t.m21) > 1e-6 ? (Math.atan2(t.m12, t.m11) * 180) / Math.PI : 0) - dc.font.escapement / 10;
								const xfs: string[] = [];
								if (Math.abs(rot) > 0.05) xfs.push(`rotate(${fmtNum(rot)} ${fmtNum(sx)} ${fmtNum(sy)})`);
								if (scY > 0 && Math.abs(scX / scY - 1) > 0.05) xfs.push(`translate(${fmtNum(sx)} ${fmtNum(sy)}) scale(${fmtNum(scX / scY)} 1) translate(${fmtNum(-sx)} ${fmtNum(-sy)})`);
								emit(`<text x="${fmtNum(sx)}" y="${fmtNum(sy)}" fill="${dc.textColor}" font-family="${escXml(fontFamily, true)}" font-size="${fmtNum(fs)}"${wt}${it}${deco}${anchor}${base}${xfs.length ? ` transform="${xfs.join(" ")}"` : ""}>${textContentMarkup}</text>`);
							}
						}
					}
					break;
				case 118: // GRADIENTFILL
					if (recSize >= 36) {
						const nVer = u32(24), nTri = u32(28), mode = u32(32), meshOff = 36 + nVer * 16;
						if (nVer > 0 && nTri > 0 && meshOff + nTri * (mode === 2 ? 12 : 8) <= recSize) {
							const t = getXf();
							if (nVer === 2 && nTri === 1 && (mode === 0 || mode === 1)) {
								const i0 = u32(meshOff), i1 = u32(meshOff + 4);
								if (i0 < 2 && i1 < 2) {
									const o0 = off + 36 + i0 * 16, o1 = off + 36 + i1 * 16;
									const [sx0, sy0] = applyMat(t, v.getInt32(o0, true), v.getInt32(o0 + 4, true));
									const [sx1, sy1] = applyMat(t, v.getInt32(o1, true), v.getInt32(o1 + 4, true));
									emitGradRect(sx0, sy0, sx1, sy1,
										rgbHex(v.getUint16(o0 + 8, true) >>> 8, v.getUint16(o0 + 10, true) >>> 8, v.getUint16(o0 + 12, true) >>> 8),
										rgbHex(v.getUint16(o1 + 8, true) >>> 8, v.getUint16(o1 + 10, true) >>> 8, v.getUint16(o1 + 12, true) >>> 8), mode === 1);
								}
							} else {
								const vx = new Float64Array(nVer), vy = new Float64Array(nVer), vr = new Uint8Array(nVer), vg = new Uint8Array(nVer), vb = new Uint8Array(nVer);
								for (let i = 0; i < nVer; i++) {
									const vo = off + 36 + i * 16, [sx, sy] = applyMat(t, v.getInt32(vo, true), v.getInt32(vo + 4, true));
									vx[i] = sx; vy[i] = sy; vr[i] = v.getUint16(vo + 8, true) >>> 8; vg[i] = v.getUint16(vo + 10, true) >>> 8; vb[i] = v.getUint16(vo + 12, true) >>> 8;
								}
								if (mode === 0 || mode === 1) {
									for (let i = 0; i < nTri; i++) {
										const i0 = u32(meshOff + i * 8), i1 = u32(meshOff + i * 8 + 4);
										if (i0 < nVer && i1 < nVer) emitGradRect(vx[i0] ?? 0, vy[i0] ?? 0, vx[i1] ?? 0, vy[i1] ?? 0, rgbHex(vr[i0] ?? 0, vg[i0] ?? 0, vb[i0] ?? 0), rgbHex(vr[i1] ?? 0, vg[i1] ?? 0, vb[i1] ?? 0), mode === 1);
									}
								} else if (mode === 2) {
									for (let i = 0; i < nTri; i++) {
										const mo = meshOff + i * 12, [i0, i1, i2] = [u32(mo), u32(mo + 4), u32(mo + 8)];
										if (i0 >= nVer || i1 >= nVer || i2 >= nVer) continue;
										const fill = rgbHex(Math.round(((vr[i0] ?? 0) + (vr[i1] ?? 0) + (vr[i2] ?? 0)) / 3), Math.round(((vg[i0] ?? 0) + (vg[i1] ?? 0) + (vg[i2] ?? 0)) / 3), Math.round(((vb[i0] ?? 0) + (vb[i1] ?? 0) + (vb[i2] ?? 0)) / 3));
										emit(`<polygon points="${fmtNum(vx[i0] ?? 0)},${fmtNum(vy[i0] ?? 0)} ${fmtNum(vx[i1] ?? 0)},${fmtNum(vy[i1] ?? 0)} ${fmtNum(vx[i2] ?? 0)},${fmtNum(vy[i2] ?? 0)}" fill="${fill}"/>`);
									}
								}
							}
						}
					}
					break;
				case 114: case 76: case 77: { // ALPHABLEND, BITBLT, STRETCHBLT
					const isBit = recType === 76, isAlpha = recType === 114;
					if (recSize >= (isBit ? 100 : 108)) {
						const [xD, yD, cxD, cyD, xS, yS] = [i32(24), i32(28), i32(32), i32(36), i32(44), i32(48)];
						const [m11, m22, dx, dy] = [f32(52), f32(64), f32(68), f32(72)];
						const cxS = isBit ? cxD : i32(100), cyS = isBit ? cyD : i32(104);
						const h11 = Number.isFinite(m11) && m11 !== 0, h22 = Number.isFinite(m22) && m22 !== 0;
						const hasSrcA = isAlpha && ((bytes[off + 43] ?? 0) & 1) !== 0;
						emitBlit(xD, yD, cxD, cyD, h11 ? Math.round(xS * m11 + dx) : xS, h22 ? Math.round(yS * m22 + dy) : yS,
							h11 ? Math.round(cxS * m11) : isBit ? 0 : cxS, h22 ? Math.round(cyS * m22) : isBit ? 0 : cyS,
							u32(84), u32(88), u32(92), u32(96), off, recSize,
							{ hasSrcAlpha: hasSrcA, premultipliedAlpha: hasSrcA, constantAlpha: isAlpha ? (bytes[off + 42] ?? 255) : 255 },
							isAlpha ? undefined : u32(40));
					}
					break;
				}
				case 81: // STRETCHDIBITS
					if (recSize >= 80) {
						const [xS, yS, cxS, cyS] = [i32(32), i32(36), i32(40), i32(44)];
						emitBlit(i32(24), i32(28), i32(72), i32(76), xS, yS, cxS, cyS, u32(48), u32(52), u32(56), u32(60), off, recSize,
							{ hasSrcAlpha: false, constantAlpha: 255, crop: { xSrc: xS, ySrc: yS, cxSrc: cxS, cySrc: cyS, bottomUpSrcCoords: true } }, u32(68));
					}
					break;
				default: break;
			}
		} catch { /* skip malformed record */ }
		off += recSize;
	}

	if (drawables === 0) return null;
	for (let i = activeClips.length - 1; i >= 0; i--) body.push("</g>");
	return `<svg xmlns="${SVG_NS}" viewBox="0 0 ${svgW} ${svgH}" width="${svgW}px" height="${svgH}px">${defs.length ? `<defs>${defs.join("")}</defs>` : ""}${body.join("")}</svg>`;
}
