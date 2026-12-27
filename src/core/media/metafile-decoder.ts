import { gunzipSync } from "fflate";
import * as EMFJS from "rtf.js/dist/EMFJS.bundle";
import * as WMFJS from "rtf.js/dist/WMFJS.bundle";
import { sanitizeSvg } from "../ooxml/sanitizer";
import {
	analyzeEmfRecords, buildRasterWrapperSvg, detectMisnamedRaster,
	tryDecodeEmfPlusImage, tryRenderExtendedGdiEmf,
	type DecodedRasterExt, type DetectedRasterImage,
} from "./emf-extended";
import { tryRenderCompositeEmfPlusSvg } from "./emf-plus-renderer";

const SVG_NS = "http://www.w3.org/2000/svg";
const DEFS_TAG_RE = /^(?:defs|clippath|mask|pattern)$/i;
const DRAWABLE_TAG_RE = /^(?:path|rect|circle|ellipse|line|polyline|polygon|text|image|use)$/i;
const SVG_TAG_RE = /<(\/?)(?:[A-Za-z][\w-]*:)?([A-Za-z][\w-]*)(?:"[^"]*"|'[^']*'|[^>"'])*?(\/?)>/g;

const utf8Enc = new TextEncoder();
let domParser: DOMParser | null = null;
let xmlSerializer: XMLSerializer | null = null;
let loggingDisabled = false;

export type MetafileFormat = "emf" | "wmf" | "emz" | "wmz";
export interface MetafileDimensions {
	width: number; height: number; xExt: number; yExt: number; wExt: number; hExt: number; mapMode: number;
}
export interface DecodedMetafileSvg {
	format: "emf" | "wmf"; width: number; height: number;
	svgString: string; svgBytes: Uint8Array; svgElement: SVGElement;
	isFallback: boolean; rasterBytes?: Uint8Array; rasterExt?: DecodedRasterExt;
}

const makeDims = (width: number, height: number, wExt = width, hExt = height): MetafileDimensions =>
	({ width, height, xExt: width, yExt: height, wExt, hExt, mapMode: 8 });

function clampAspect(rawW: number, rawH: number): { width: number; height: number } {
	let w = Number.isFinite(rawW) && rawW > 0 ? rawW : 400;
	let h = Number.isFinite(rawH) && rawH > 0 ? rawH : 300;
	const maxSide = Math.max(w, h);
	if (maxSide > 4096) { const s = 4096 / maxSide; w *= s; h *= s; }
	return { width: Math.max(1, Math.round(w)), height: Math.max(1, Math.round(h)) };
}

const toExactBuf = (b: Uint8Array): ArrayBuffer =>
	b.byteOffset === 0 && b.byteLength === b.buffer.byteLength && b.buffer instanceof ArrayBuffer
		? b.buffer
		: b.slice().buffer;

function hasDrawableSvgMarkup(svg: string): boolean {
	let skipDepth = 0;
	SVG_TAG_RE.lastIndex = 0;
	let m: RegExpExecArray | null;
	while ((m = SVG_TAG_RE.exec(svg)) !== null) {
		const isClose = m[1] === "/";
		const tag = m[2] ?? "";
		if (DEFS_TAG_RE.test(tag)) {
			if (m[3] !== "/") skipDepth = Math.max(0, skipDepth + (isClose ? -1 : 1));
		} else if (!isClose && skipDepth === 0 && DRAWABLE_TAG_RE.test(tag)) {
			return true;
		}
	}
	return false;
}

function parseSvgEl(svg: string, width: number, height: number): SVGElement {
	const doc = (domParser ??= new DOMParser()).parseFromString(svg, "image/svg+xml");
	const root = doc.documentElement;
	if (root && root.localName.toLowerCase() === "svg" && doc.getElementsByTagName("parsererror").length === 0) {
		return root as unknown as SVGElement;
	}
	const fb = doc.createElementNS(SVG_NS, "svg");
	fb.setAttribute("viewBox", `0 0 ${width} ${height}`);
	fb.setAttribute("width", `${width}px`);
	fb.setAttribute("height", `${height}px`);
	return fb;
}

function makeLazyResult(
	format: "emf" | "wmf", width: number, height: number, getSvg: () => string, isFallback: boolean, raster?: DetectedRasterImage
): DecodedMetafileSvg {
	let cachedSvg: string | undefined;
	let cachedBytes: Uint8Array | undefined;
	let cachedEl: SVGElement | undefined;
	const res: DecodedMetafileSvg = {
		format, width, height, isFallback,
		get svgString(): string { return (cachedSvg ??= getSvg()); },
		get svgBytes(): Uint8Array { return (cachedBytes ??= utf8Enc.encode(this.svgString)); },
		get svgElement(): SVGElement { return (cachedEl ??= parseSvgEl(this.svgString, width, height)); },
	};
	if (raster) { res.rasterBytes = raster.bytes; res.rasterExt = raster.ext; }
	return res;
}

function makeRasterResult(format: "emf" | "wmf", raster: DetectedRasterImage): DecodedMetafileSvg {
	const { width, height } = clampAspect(raster.width, raster.height);
	return makeLazyResult(format, width, height, () => buildRasterWrapperSvg({ ...raster, width, height }), false, raster);
}

function makeFallback(format: "emf" | "wmf", width: number, height: number): DecodedMetafileSvg {
	const w = Math.max(1, Math.round(width));
	const h = Math.max(1, Math.round(height));
	const lbl = format.toUpperCase();
	const svg =
		`<svg xmlns="${SVG_NS}" viewBox="0 0 ${w} ${h}" width="${w}px" height="${h}px" role="img" aria-label="${lbl} vector placeholder">` +
		`<rect x="1" y="1" width="${Math.max(1, w - 2)}" height="${Math.max(1, h - 2)}" fill="#f5f5f5" stroke="#cccccc" stroke-width="1" stroke-dasharray="4 3"/>` +
		`<text x="50%" y="50%" dominant-baseline="middle" text-anchor="middle" fill="#666666" font-family="sans-serif" font-size="13">${lbl}</text></svg>`;
	return makeLazyResult(format, w, h, () => svg, true);
}

export function isEmfBuffer(bytes: Uint8Array): boolean {
	if (bytes.byteLength < 88) return false;
	const v = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	return v.getUint32(0, true) === 1 && v.getUint32(40, true) === 0x464d4520;
}

export function isWmfBuffer(bytes: Uint8Array): boolean {
	if (bytes.byteLength < 18) return false;
	const v = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	if (bytes.byteLength >= 40 && v.getUint32(0, true) === 0x9ac6cdd7) return true;
	const [type, hdrWords, ver] = [v.getUint16(0, true), v.getUint16(2, true), v.getUint16(4, true)];
	return (type === 1 || type === 2) && hdrWords === 9 && (ver === 0x0100 || ver === 0x0300);
}

/** Parses EMF ENHMETAHEADER (`rclBounds`/`rclFrame`) preserving physical aspect ratio. */
export function parseEmfHeaderDimensions(bytes: Uint8Array): MetafileDimensions {
	if (!isEmfBuffer(bytes)) return makeDims(400, 300);
	const v = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	const bW = Math.abs(v.getInt32(16, true) - v.getInt32(8, true));
	const bH = Math.abs(v.getInt32(20, true) - v.getInt32(12, true));
	const fW = Math.abs(v.getInt32(32, true) - v.getInt32(24, true));
	const fH = Math.abs(v.getInt32(36, true) - v.getInt32(28, true));
	const { width, height } = clampAspect(
		fW > 0 && fH > 0 ? (fW * 96) / 2540 : bW > 0 && bH > 0 ? bW : 400,
		fW > 0 && fH > 0 ? (fH * 96) / 2540 : bW > 0 && bH > 0 ? bH : 300
	);
	return makeDims(width, height, bW || width, bH || height);
}

/** Parses WMF Aldus Placeable Header (`0x9AC6CDD7`) for aspect-ratio dimensions. */
export function parseWmfHeaderDimensions(bytes: Uint8Array): MetafileDimensions {
	if (bytes.byteLength >= 22) {
		const v = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
		if (v.getUint32(0, true) === 0x9ac6cdd7) {
			const logW = Math.abs(v.getInt16(10, true) - v.getInt16(6, true));
			const logH = Math.abs(v.getInt16(12, true) - v.getInt16(8, true));
			const upi = v.getUint16(14, true);
			if (logW > 0 && logH > 0) {
				const { width, height } = clampAspect(upi ? (logW * 96) / upi : logW, upi ? (logH * 96) / upi : logH);
				return makeDims(width, height, logW, logH);
			}
		}
	}
	return makeDims(400, 300);
}

/** Decodes `.emf`, `.wmf`, `.emz`, and `.wmz` metafiles into SVG/raster output with graceful fallback. */
export function decodeMetafileToSvg(bytes: Uint8Array, formatHint?: MetafileFormat): DecodedMetafileSvg {
	if (!loggingDisabled) { EMFJS.loggingEnabled(false); WMFJS.loggingEnabled(false); loggingDisabled = true; }
	const hintFmt: "emf" | "wmf" = formatHint === "wmz" || formatHint === "wmf" ? "wmf" : "emf";

	let payload = bytes;
	if (formatHint === "emz" || formatHint === "wmz" || (bytes.byteLength >= 2 && bytes[0] === 0x1f && bytes[1] === 0x8b)) {
		try { payload = gunzipSync(bytes); } catch { return makeFallback(hintFmt, 240, 160); }
	}
	const misnamed = detectMisnamedRaster(payload);
	if (misnamed) return makeRasterResult(hintFmt, misnamed);

	const isEmf = isEmfBuffer(payload);
	const detected: "emf" | "wmf" = isEmf ? "emf" : isWmfBuffer(payload) ? "wmf" : hintFmt;
	const dims = detected === "emf" ? parseEmfHeaderDimensions(payload) : parseWmfHeaderDimensions(payload);

	let triedExt = false;
	const tryExtended = (): DecodedMetafileSvg | null => {
		if (triedExt || !isEmf) return null;
		triedExt = true;
		const svg = tryRenderExtendedGdiEmf(payload, dims);
		return svg ? makeLazyResult("emf", dims.width, dims.height, () => svg, false) : null;
	};
	let triedEmfPlusImg = false;
	const tryEmfPlusImg = (): DecodedMetafileSvg | null => {
		if (triedEmfPlusImg || !isEmf) return null;
		triedEmfPlusImg = true;
		const img = tryDecodeEmfPlusImage(payload);
		return img ? makeRasterResult("emf", img) : null;
	};
	let triedEmfPlusSvg = false;
	const tryEmfPlusSvg = (): DecodedMetafileSvg | null => {
		if (triedEmfPlusSvg || !isEmf) return null;
		triedEmfPlusSvg = true;
		const svg = tryRenderCompositeEmfPlusSvg(payload, dims);
		return svg ? makeLazyResult("emf", dims.width, dims.height, () => svg, false) : null;
	};
	const rescueEmf = (): DecodedMetafileSvg | null => {
		if (!isEmf) return null;
		return tryEmfPlusImg() ?? tryEmfPlusSvg() ?? tryExtended();
	};

	if (isEmf) {
		const info = analyzeEmfRecords(payload);
		if (info.hasEmfPlus && !info.hasGdiDrawRecords) {
			const emfPlusRes = tryEmfPlusImg() ?? tryEmfPlusSvg();
			if (emfPlusRes) return emfPlusRes;
		}
		if (info.hasExtendedGdiRecords) {
			const extRes = tryExtended();
			if (extRes) return extRes;
		}
	}

	try {
		const buf = toExactBuf(payload);
		const settings = { width: `${dims.width}px`, height: `${dims.height}px`, xExt: dims.xExt, yExt: dims.yExt, mapMode: dims.mapMode };
		const rendered = detected === "emf"
			? new EMFJS.Renderer(buf).render({ ...settings, wExt: dims.wExt, hExt: dims.hExt })
			: new WMFJS.Renderer(buf).render(settings);
		const sanitized = sanitizeSvg((xmlSerializer ??= new XMLSerializer()).serializeToString(rendered));
		if (detected === "emf" && !hasDrawableSvgMarkup(sanitized)) {
			return rescueEmf() ?? makeFallback(detected, dims.width, dims.height);
		}
		return makeLazyResult(detected, dims.width, dims.height, () => sanitized, false);
	} catch {
		return rescueEmf() ?? makeFallback(detected, dims.width, dims.height);
	}
}
