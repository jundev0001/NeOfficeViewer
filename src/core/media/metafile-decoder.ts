import { gunzipSync } from "fflate";
import * as EMFJS from "rtf.js/dist/EMFJS.bundle";
import * as WMFJS from "rtf.js/dist/WMFJS.bundle";
import { sanitizeSvg } from "../ooxml/sanitizer";
import {
	analyzeEmfRecords,
	buildRasterWrapperSvg,
	detectMisnamedRaster,
	tryDecodeEmfPlusImage,
	tryRenderExtendedGdiEmf,
	type DecodedRasterExt,
	type DetectedRasterImage,
} from "./emf-extended";

const SVG_NAMESPACE = "http://www.w3.org/2000/svg";
const GZIP_MAGIC_0 = 0x1f;
const GZIP_MAGIC_1 = 0x8b;

const EMF_HEADER_TYPE = 0x00000001;
const EMF_SIGNATURE = 0x464d4520; // " EMF"
const EMF_MIN_HEADER_SIZE = 88;
const HIMETRIC_PER_INCH = 2540;
const CSS_DPI = 96;

const WMF_PLACEABLE_KEY = 0x9ac6cdd7;
const WMF_PLACEABLE_HEADER_SIZE = 22;
const WMF_STANDARD_HEADER_SIZE = 18;

const MAP_MODE_ANISOTROPIC = 8;
const DEFAULT_WIDTH_PX = 400;
const DEFAULT_HEIGHT_PX = 300;
const MAX_RENDER_EXTENT_PX = 4096;

export type MetafileFormat = "emf" | "wmf" | "emz" | "wmz";

export interface MetafileDimensions {
	width: number;
	height: number;
	xExt: number;
	yExt: number;
	wExt: number;
	hExt: number;
	mapMode: number;
}

export interface DecodedMetafileSvg {
	format: "emf" | "wmf";
	width: number;
	height: number;
	svgString: string;
	svgBytes: Uint8Array;
	svgElement: SVGElement;
	isFallback: boolean;
	preserveOriginal?: boolean;
	rasterBytes?: Uint8Array;
	rasterExt?: DecodedRasterExt;
}

const DRAWABLE_SVG_TAGS: ReadonlySet<string> = new Set([
	"path",
	"rect",
	"circle",
	"ellipse",
	"line",
	"polyline",
	"polygon",
	"text",
	"image",
	"use",
]);

function hasDrawableSvgElements(svgEl: SVGElement): boolean {
	const descendants = svgEl.getElementsByTagName("*");
	for (let i = 0; i < descendants.length; i++) {
		const el = descendants[i];
		if (!el) {
			continue;
		}
		if (!DRAWABLE_SVG_TAGS.has(el.localName.toLowerCase())) {
			continue;
		}
		let parent: Node | null = el.parentNode;
		let insideDefs = false;
		while (parent && parent !== svgEl) {
			if (parent.nodeType === 1) {
				const parentTag = (parent as Element).localName.toLowerCase();
				if (
					parentTag === "defs" ||
					parentTag === "clippath" ||
					parentTag === "mask" ||
					parentTag === "pattern"
				) {
					insideDefs = true;
					break;
				}
			}
			parent = parent.parentNode;
		}
		if (!insideDefs) {
			return true;
		}
	}
	return false;
}

function createRasterDecodedResult(
	format: "emf" | "wmf",
	raster: DetectedRasterImage
): DecodedMetafileSvg {
	const safeDims = clampAspectDimensions(raster.width, raster.height);
	const rawSvg = buildRasterWrapperSvg({
		...raster,
		width: safeDims.width,
		height: safeDims.height,
	});
	const sanitizedString = sanitizeSvg(rawSvg);
	const svgElement = createSvgElementFromSanitizedString(
		sanitizedString,
		safeDims.width,
		safeDims.height
	);
	return {
		format,
		width: safeDims.width,
		height: safeDims.height,
		svgString: sanitizedString,
		svgBytes: new TextEncoder().encode(sanitizedString),
		svgElement,
		isFallback: false,
		rasterBytes: raster.bytes,
		rasterExt: raster.ext,
	};
}

function buildSanitizedSvgResult(
	format: "emf" | "wmf",
	rawSvgString: string,
	width: number,
	height: number
): DecodedMetafileSvg {
	const sanitizedString = sanitizeSvg(rawSvgString);
	const svgElement = createSvgElementFromSanitizedString(sanitizedString, width, height);
	const svgBytes = new TextEncoder().encode(sanitizedString);
	return {
		format,
		width,
		height,
		svgString: sanitizedString,
		svgBytes,
		svgElement,
		isFallback: false,
	};
}

let loggingDisabled = false;

function ensureLoggingDisabled(): void {
	if (loggingDisabled) {
		return;
	}
	EMFJS.loggingEnabled(false);
	WMFJS.loggingEnabled(false);
	loggingDisabled = true;
}

function isGzipBuffer(bytes: Uint8Array): boolean {
	return bytes.byteLength >= 2 && bytes[0] === GZIP_MAGIC_0 && bytes[1] === GZIP_MAGIC_1;
}

function toExactArrayBuffer(bytes: Uint8Array): ArrayBuffer {
	const copy = new ArrayBuffer(bytes.byteLength);
	new Uint8Array(copy).set(bytes);
	return copy;
}

function clampAspectDimensions(rawW: number, rawH: number): { width: number; height: number } {
	let w = Number.isFinite(rawW) && rawW > 0 ? rawW : DEFAULT_WIDTH_PX;
	let h = Number.isFinite(rawH) && rawH > 0 ? rawH : DEFAULT_HEIGHT_PX;
	const maxSide = Math.max(w, h);
	if (maxSide > MAX_RENDER_EXTENT_PX) {
		const scale = MAX_RENDER_EXTENT_PX / maxSide;
		w *= scale;
		h *= scale;
	}
	return {
		width: Math.max(1, Math.round(w)),
		height: Math.max(1, Math.round(h)),
	};
}

export function isEmfBuffer(bytes: Uint8Array): boolean {
	if (bytes.byteLength < EMF_MIN_HEADER_SIZE) {
		return false;
	}
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	return view.getUint32(0, true) === EMF_HEADER_TYPE && view.getUint32(40, true) === EMF_SIGNATURE;
}

export function isWmfBuffer(bytes: Uint8Array): boolean {
	if (bytes.byteLength < WMF_STANDARD_HEADER_SIZE) {
		return false;
	}
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	if (
		bytes.byteLength >= WMF_PLACEABLE_HEADER_SIZE + WMF_STANDARD_HEADER_SIZE &&
		view.getUint32(0, true) === WMF_PLACEABLE_KEY
	) {
		return true;
	}
	const fileType = view.getUint16(0, true);
	const headerSizeWords = view.getUint16(2, true);
	const version = view.getUint16(4, true);
	return (
		(fileType === 1 || fileType === 2) &&
		headerSizeWords === 9 &&
		(version === 0x0100 || version === 0x0300)
	);
}

/**
 * Parses an EMF `ENHMETAHEADER` (`rclBounds` and `rclFrame`) to compute accurate
 * viewport/window extents preserving original physical aspect ratio.
 */
export function parseEmfHeaderDimensions(bytes: Uint8Array): MetafileDimensions {
	if (!isEmfBuffer(bytes)) {
		return {
			width: DEFAULT_WIDTH_PX,
			height: DEFAULT_HEIGHT_PX,
			xExt: DEFAULT_WIDTH_PX,
			yExt: DEFAULT_HEIGHT_PX,
			wExt: DEFAULT_WIDTH_PX,
			hExt: DEFAULT_HEIGHT_PX,
			mapMode: MAP_MODE_ANISOTROPIC,
		};
	}

	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	// rclBounds (device units) at bytes 8..23
	const boundsLeft = view.getInt32(8, true);
	const boundsTop = view.getInt32(12, true);
	const boundsRight = view.getInt32(16, true);
	const boundsBottom = view.getInt32(20, true);
	const boundsW = Math.abs(boundsRight - boundsLeft);
	const boundsH = Math.abs(boundsBottom - boundsTop);

	// rclFrame (0.01 mm / HIMETRIC) at bytes 24..39
	const frameLeft = view.getInt32(24, true);
	const frameTop = view.getInt32(28, true);
	const frameRight = view.getInt32(32, true);
	const frameBottom = view.getInt32(36, true);
	const frameW = Math.abs(frameRight - frameLeft);
	const frameH = Math.abs(frameBottom - frameTop);

	let rawPxW: number;
	let rawPxH: number;
	if (frameW > 0 && frameH > 0) {
		rawPxW = (frameW * CSS_DPI) / HIMETRIC_PER_INCH;
		rawPxH = (frameH * CSS_DPI) / HIMETRIC_PER_INCH;
	} else if (boundsW > 0 && boundsH > 0) {
		rawPxW = boundsW;
		rawPxH = boundsH;
	} else {
		rawPxW = DEFAULT_WIDTH_PX;
		rawPxH = DEFAULT_HEIGHT_PX;
	}

	const { width, height } = clampAspectDimensions(rawPxW, rawPxH);
	const wExt = boundsW > 0 ? boundsW : width;
	const hExt = boundsH > 0 ? boundsH : height;

	return {
		width,
		height,
		xExt: width,
		yExt: height,
		wExt,
		hExt,
		mapMode: MAP_MODE_ANISOTROPIC,
	};
}

/**
 * Parses a WMF Aldus Placeable Header (`0x9AC6CDD7` bounding box + units/inch)
 * to compute accurate aspect-ratio rendering dimensions.
 */
export function parseWmfHeaderDimensions(bytes: Uint8Array): MetafileDimensions {
	if (bytes.byteLength >= WMF_PLACEABLE_HEADER_SIZE) {
		const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
		if (view.getUint32(0, true) === WMF_PLACEABLE_KEY) {
			const left = view.getInt16(6, true);
			const top = view.getInt16(8, true);
			const right = view.getInt16(10, true);
			const bottom = view.getInt16(12, true);
			const unitsPerInch = view.getUint16(14, true);

			const logicalW = Math.abs(right - left);
			const logicalH = Math.abs(bottom - top);
			if (logicalW > 0 && logicalH > 0) {
				const rawPxW = unitsPerInch > 0 ? (logicalW * CSS_DPI) / unitsPerInch : logicalW;
				const rawPxH = unitsPerInch > 0 ? (logicalH * CSS_DPI) / unitsPerInch : logicalH;
				const { width, height } = clampAspectDimensions(rawPxW, rawPxH);
				return {
					width,
					height,
					xExt: width,
					yExt: height,
					wExt: logicalW,
					hExt: logicalH,
					mapMode: MAP_MODE_ANISOTROPIC,
				};
			}
		}
	}

	return {
		width: DEFAULT_WIDTH_PX,
		height: DEFAULT_HEIGHT_PX,
		xExt: DEFAULT_WIDTH_PX,
		yExt: DEFAULT_HEIGHT_PX,
		wExt: DEFAULT_WIDTH_PX,
		hExt: DEFAULT_HEIGHT_PX,
		mapMode: MAP_MODE_ANISOTROPIC,
	};
}

function createSvgElementFromSanitizedString(
	svgString: string,
	width: number,
	height: number
): SVGElement {
	const doc = new DOMParser().parseFromString(svgString, "image/svg+xml");
	const root = doc.documentElement;
	if (
		root &&
		root.localName.toLowerCase() === "svg" &&
		doc.getElementsByTagName("parsererror").length === 0
	) {
		return root as unknown as SVGElement;
	}
	const fallback = doc.createElementNS(SVG_NAMESPACE, "svg");
	fallback.setAttribute("viewBox", `0 0 ${width} ${height}`);
	fallback.setAttribute("width", `${width}px`);
	fallback.setAttribute("height", `${height}px`);
	return fallback;
}

function createFallbackSvg(
	format: "emf" | "wmf",
	width: number,
	height: number
): DecodedMetafileSvg {
	const safeW = Math.max(1, Math.round(width));
	const safeH = Math.max(1, Math.round(height));
	const label = format.toUpperCase();
	const rawFallback = [
		`<svg xmlns="${SVG_NAMESPACE}" viewBox="0 0 ${safeW} ${safeH}" width="${safeW}px" height="${safeH}px" role="img" aria-label="${label} vector placeholder">`,
		`<rect x="1" y="1" width="${Math.max(1, safeW - 2)}" height="${Math.max(1, safeH - 2)}" fill="#f5f5f5" stroke="#cccccc" stroke-width="1" stroke-dasharray="4 3"/>`,
		`<text x="50%" y="50%" dominant-baseline="middle" text-anchor="middle" fill="#666666" font-family="sans-serif" font-size="13">${label}</text>`,
		`</svg>`,
	].join("");

	const sanitized = sanitizeSvg(rawFallback);
	return {
		format,
		width: safeW,
		height: safeH,
		svgString: sanitized,
		svgBytes: new TextEncoder().encode(sanitized),
		svgElement: createSvgElementFromSanitizedString(sanitized, safeW, safeH),
		isFallback: true,
	};
}

function detectFormat(
	decompressed: Uint8Array,
	hint?: MetafileFormat
): "emf" | "wmf" {
	if (isEmfBuffer(decompressed)) {
		return "emf";
	}
	if (isWmfBuffer(decompressed)) {
		return "wmf";
	}
	if (hint === "wmf" || hint === "wmz") {
		return "wmf";
	}
	return "emf";
}

/**
 * Decodes `.emf`, `.wmf`, `.emz` (gzipped EMF), and `.wmz` (gzipped WMF) metafiles
 * into sanitized SVG output (`svgString`, UTF-8 `svgBytes`, and `svgElement`) using `rtf.js`.
 * Falls back gracefully to a sanitized SVG placeholder if the metafile is malformed.
 */
export function decodeMetafileToSvg(
	bytes: Uint8Array,
	formatHint?: MetafileFormat
): DecodedMetafileSvg {
	ensureLoggingDisabled();

	let payload = bytes;
	const expectsGzip = formatHint === "emz" || formatHint === "wmz" || isGzipBuffer(bytes);
	if (expectsGzip) {
		try {
			payload = gunzipSync(bytes);
		} catch {
			const fallbackFmt: "emf" | "wmf" =
				formatHint === "wmz" || formatHint === "wmf" ? "wmf" : "emf";
			return createFallbackSvg(fallbackFmt, 240, 160);
		}
	}

	// Step 1: Detect misnamed raster files (PNG/JPEG/GIF/WebP/BMP/TIFF) stored with metafile extensions.
	const hintFormat: "emf" | "wmf" =
		formatHint === "wmz" || formatHint === "wmf" ? "wmf" : "emf";
	const misnamedRaster = detectMisnamedRaster(payload);
	if (misnamedRaster) {
		return createRasterDecodedResult(hintFormat, misnamedRaster);
	}

	const detected = detectFormat(payload, formatHint);
	const dims =
		detected === "emf"
			? parseEmfHeaderDimensions(payload)
			: parseWmfHeaderDimensions(payload);

	let triedExtendedGdi = false;
	if (detected === "emf" && isEmfBuffer(payload)) {
		const analysis = analyzeEmfRecords(payload);

		// Step 2: EMF+ bitmap-only metafiles (no classic GDI draw records).
		if (analysis.hasEmfPlus && !analysis.hasGdiDrawRecords) {
			const emfPlusImage = tryDecodeEmfPlusImage(payload);
			if (emfPlusImage) {
				return createRasterDecodedResult("emf", emfPlusImage);
			}
			return {
				...createFallbackSvg(detected, dims.width, dims.height),
				preserveOriginal: true,
			};
		}

		// Step 3: Classic GDI EMFs containing records ignored by rtf.js (text, gradients, bitmaps).
		if (analysis.hasExtendedGdiRecords) {
			triedExtendedGdi = true;
			const extendedSvg = tryRenderExtendedGdiEmf(payload, dims);
			if (extendedSvg) {
				const result = buildSanitizedSvgResult(
					"emf",
					extendedSvg,
					dims.width,
					dims.height
				);
				if (hasDrawableSvgElements(result.svgElement)) {
					return result;
				}
			}
		}
	}

	// Step 4: Standard rtf.js renderer, with EMF+/extended-GDI rescue on empty SVGs or errors.
	try {
		let renderedSvg: SVGElement;
		const buffer = toExactArrayBuffer(payload);
		if (detected === "emf") {
			const renderer = new EMFJS.Renderer(buffer);
			renderedSvg = renderer.render({
				width: `${dims.width}px`,
				height: `${dims.height}px`,
				xExt: dims.xExt,
				yExt: dims.yExt,
				wExt: dims.wExt,
				hExt: dims.hExt,
				mapMode: dims.mapMode,
			});
		} else {
			const renderer = new WMFJS.Renderer(buffer);
			renderedSvg = renderer.render({
				width: `${dims.width}px`,
				height: `${dims.height}px`,
				xExt: dims.xExt,
				yExt: dims.yExt,
				mapMode: dims.mapMode,
			});
		}

		const rawSvgString = new XMLSerializer().serializeToString(renderedSvg);
		const result = buildSanitizedSvgResult(detected, rawSvgString, dims.width, dims.height);

		if (detected === "emf" && !hasDrawableSvgElements(result.svgElement)) {
			const emfPlusImage = tryDecodeEmfPlusImage(payload);
			if (emfPlusImage) {
				return createRasterDecodedResult("emf", emfPlusImage);
			}
			if (!triedExtendedGdi && isEmfBuffer(payload)) {
				const extendedSvg = tryRenderExtendedGdiEmf(payload, dims);
				if (extendedSvg) {
					const rescued = buildSanitizedSvgResult(
						"emf",
						extendedSvg,
						dims.width,
						dims.height
					);
					if (hasDrawableSvgElements(rescued.svgElement)) {
						return rescued;
					}
				}
			}
		}

		return result;
	} catch {
		if (detected === "emf" && isEmfBuffer(payload)) {
			const emfPlusImage = tryDecodeEmfPlusImage(payload);
			if (emfPlusImage) {
				return createRasterDecodedResult("emf", emfPlusImage);
			}
			if (!triedExtendedGdi) {
				const extendedSvg = tryRenderExtendedGdiEmf(payload, dims);
				if (extendedSvg) {
					const rescued = buildSanitizedSvgResult(
						"emf",
						extendedSvg,
						dims.width,
						dims.height
					);
					if (hasDrawableSvgElements(rescued.svgElement)) {
						return rescued;
					}
				}
			}
		}
		return createFallbackSvg(detected, dims.width, dims.height);
	}
}
