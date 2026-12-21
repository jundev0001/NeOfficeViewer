import { isBmpBuffer, parseDibHeader } from "./dib-bmp";
import type { MetafileDimensions } from "./metafile-decoder";
import { isTiffBuffer, rgbaToPngBytes, tiffFirstPageToPng } from "./tiff-decoder";

const SVG_NAMESPACE = "http://www.w3.org/2000/svg";
const EMF_HEADER_TYPE = 0x00000001;
const EMF_SIGNATURE = 0x464d4520; // " EMF"
const EMF_MIN_HEADER_SIZE = 88;
const EMFPLUS_COMMENT_SIGNATURE = 0x2b464d45; // "EMF+"

const DEFAULT_RASTER_WIDTH = 400;
const DEFAULT_RASTER_HEIGHT = 300;
const MAX_BITMAP_SIDE = 8192;
const MAX_BITMAP_PIXELS = 25_000_000;

// MS-EMF RecordType constants
const EMR_POLYBEZIER = 2;
const EMR_POLYGON = 3;
const EMR_POLYLINE = 4;
const EMR_POLYBEZIERTO = 5;
const EMR_POLYLINETO = 6;
const EMR_POLYPOLYLINE = 7;
const EMR_POLYPOLYGON = 8;
const EMR_SETWINDOWEXTEX = 9;
const EMR_SETWINDOWORGEX = 10;
const EMR_SETVIEWPORTEXTEX = 11;
const EMR_SETVIEWPORTORGEX = 12;
const EMR_EOF = 14;
const EMR_SETPIXELV = 15;
const EMR_SETMAPMODE = 17;
const EMR_SETBKMODE = 18;
const EMR_SETPOLYFILLMODE = 19;
const EMR_SETTEXTALIGN = 22;
const EMR_SETTEXTCOLOR = 24;
const EMR_SETBKCOLOR = 25;
const EMR_MOVETOEX = 27;
const EMR_INTERSECTCLIPRECT = 30;
const EMR_SCALEVIEWPORTEXTEX = 31;
const EMR_SCALEWINDOWEXTEX = 32;
const EMR_SAVEDC = 33;
const EMR_RESTOREDC = 34;
const EMR_SETWORLDTRANSFORM = 35;
const EMR_MODIFYWORLDTRANSFORM = 36;
const EMR_SELECTOBJECT = 37;
const EMR_CREATEPEN = 38;
const EMR_CREATEBRUSHINDIRECT = 39;
const EMR_DELETEOBJECT = 40;
const EMR_ANGLEARC = 41;
const EMR_ELLIPSE = 42;
const EMR_RECTANGLE = 43;
const EMR_ROUNDRECT = 44;
const EMR_ARC = 45;
const EMR_CHORD = 46;
const EMR_PIE = 47;
const EMR_LINETO = 54;
const EMR_ARCTO = 55;
const EMR_POLYDRAW = 56;
const EMR_BEGINPATH = 59;
const EMR_ENDPATH = 60;
const EMR_CLOSEFIGURE = 61;
const EMR_FILLPATH = 62;
const EMR_STROKEANDFILLPATH = 63;
const EMR_STROKEPATH = 64;
const EMR_SELECTCLIPPATH = 67;
const EMR_ABORTPATH = 68;
const EMR_COMMENT = 70;
const EMR_FILLRGN = 71;
const EMR_FRAMERGN = 72;
const EMR_INVERTRGN = 73;
const EMR_PAINTRGN = 74;
const EMR_EXTSELECTCLIPRGN = 75;
const EMR_BITBLT = 76;
const EMR_STRETCHBLT = 77;
const EMR_MASKBLT = 78;
const EMR_PLGBLT = 79;
const EMR_SETDIBITSTODEVICE = 80;
const EMR_STRETCHDIBITS = 81;
const EMR_EXTCREATEFONTINDIRECTW = 82;
const EMR_EXTTEXTOUTA = 83;
const EMR_EXTTEXTOUTW = 84;
const EMR_POLYBEZIER16 = 85;
const EMR_POLYGON16 = 86;
const EMR_POLYLINE16 = 87;
const EMR_POLYBEZIERTO16 = 88;
const EMR_POLYLINETO16 = 89;
const EMR_POLYPOLYLINE16 = 90;
const EMR_POLYPOLYGON16 = 91;
const EMR_POLYDRAW16 = 92;
const EMR_CREATEMONOBRUSH = 93;
const EMR_CREATEDIBPATTERNBRUSHPT = 94;
const EMR_EXTCREATEPEN = 95;
const EMR_POLYTEXTOUTA = 96;
const EMR_POLYTEXTOUTW = 97;
const EMR_ALPHABLEND = 114;
const EMR_TRANSPARENTBLT = 116;
const EMR_GRADIENTFILL = 118;

const EXTENDED_GDI_RECORDS: ReadonlySet<number> = new Set([
	EMR_EXTTEXTOUTA,
	EMR_EXTTEXTOUTW,
	EMR_ALPHABLEND,
	EMR_STRETCHDIBITS,
	EMR_BITBLT,
	EMR_STRETCHBLT,
	EMR_GRADIENTFILL,
]);

const GDI_DRAW_RECORDS: ReadonlySet<number> = new Set([
	EMR_POLYBEZIER,
	EMR_POLYGON,
	EMR_POLYLINE,
	EMR_POLYBEZIERTO,
	EMR_POLYLINETO,
	EMR_POLYPOLYLINE,
	EMR_POLYPOLYGON,
	EMR_SETPIXELV,
	EMR_ANGLEARC,
	EMR_ELLIPSE,
	EMR_RECTANGLE,
	EMR_ROUNDRECT,
	EMR_ARC,
	EMR_CHORD,
	EMR_PIE,
	EMR_LINETO,
	EMR_ARCTO,
	EMR_POLYDRAW,
	EMR_FILLPATH,
	EMR_STROKEANDFILLPATH,
	EMR_STROKEPATH,
	EMR_FILLRGN,
	EMR_FRAMERGN,
	EMR_INVERTRGN,
	EMR_PAINTRGN,
	EMR_BITBLT,
	EMR_STRETCHBLT,
	EMR_MASKBLT,
	EMR_PLGBLT,
	EMR_SETDIBITSTODEVICE,
	EMR_STRETCHDIBITS,
	EMR_EXTTEXTOUTA,
	EMR_EXTTEXTOUTW,
	EMR_POLYBEZIER16,
	EMR_POLYGON16,
	EMR_POLYLINE16,
	EMR_POLYBEZIERTO16,
	EMR_POLYLINETO16,
	EMR_POLYPOLYLINE16,
	EMR_POLYPOLYGON16,
	EMR_POLYDRAW16,
	EMR_POLYTEXTOUTA,
	EMR_POLYTEXTOUTW,
	EMR_ALPHABLEND,
	EMR_TRANSPARENTBLT,
	EMR_GRADIENTFILL,
]);

// MS-EMFPLUS constants
const EMFPLUS_REC_OBJECT = 0x4008;
const EMFPLUS_REC_DRAWIMAGE = 0x401a;
const EMFPLUS_REC_HEADER = 0x4001;
const EMFPLUS_REC_ENDOFFILE = 0x4002;
const EMFPLUS_OBJECT_TYPE_IMAGE = 5;
const EMFPLUS_IMAGE_TYPE_BITMAP = 1;
const EMFPLUS_BITMAP_TYPE_PIXEL = 0;
const EMFPLUS_BITMAP_TYPE_COMPRESSED = 1;

const PIXEL_FORMAT_24BPP_RGB = 0x00021808;
const PIXEL_FORMAT_32BPP_RGB = 0x00022009;
const PIXEL_FORMAT_32BPP_ARGB = 0x0026200a;
const PIXEL_FORMAT_32BPP_PARGB = 0x000e200b;
const PIXEL_FORMAT_16BPP_RGB555 = 0x00021005;
const PIXEL_FORMAT_16BPP_RGB565 = 0x00021006;
const PIXEL_FORMAT_16BPP_ARGB1555 = 0x00061007;

// Mapping modes
const MM_TEXT = 1;
const MM_LOMETRIC = 2;
const MM_HIMETRIC = 3;
const MM_LOENGLISH = 4;
const MM_HIENGLISH = 5;
const MM_TWIPS = 6;
const MM_ISOTROPIC = 7;
const MM_ANISOTROPIC = 8;

// Clip region combine modes
const RGN_AND = 1;
const RGN_COPY = 5;

// World transform modify modes
const MWT_IDENTITY = 1;
const MWT_LEFTMULTIPLY = 2;
const MWT_RIGHTMULTIPLY = 3;
const MWT_SET = 4;

// ROP codes
const ROP_PATCOPY = 0x00f00021;
const ROP_BLACKNESS = 0x00000042;
const ROP_WHITENESS = 0x00ff0062;

// Gradient fill modes
const GRADIENT_FILL_RECT_H = 0;
const GRADIENT_FILL_RECT_V = 1;
const GRADIENT_FILL_TRIANGLE = 2;

// ExtTextOut flags
const ETO_OPAQUE = 0x0002;
const ETO_GLYPH_INDEX = 0x0010;
const ETO_NO_RECT = 0x0100;

// Pen / Brush styles
const PS_STYLE_MASK = 0x0f;
const PS_SOLID = 0;
const PS_DASH = 1;
const PS_DOT = 2;
const PS_DASHDOT = 3;
const PS_DASHDOTDOT = 4;
const PS_NULL = 5;
const PS_USERSTYLE = 7;
const PS_ENDCAP_MASK = 0x0f00;
const PS_ENDCAP_SQUARE = 0x0100;
const PS_ENDCAP_FLAT = 0x0200;
const PS_JOIN_MASK = 0xf000;
const PS_JOIN_BEVEL = 0x1000;
const PS_JOIN_MITER = 0x2000;
const PS_TYPE_MASK = 0x000f0000;
const PS_GEOMETRIC = 0x00010000;

const BS_NULL = 1;

// DIB compression
const BI_RGB = 0;
const BI_BITFIELDS = 3;
const BI_JPEG = 4;
const BI_PNG = 5;
const BI_ALPHABITFIELDS = 6;

const BASE64_ALPHABET =
	"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";

export type DecodedRasterExt = "png" | "jpeg" | "gif" | "webp";

export interface DetectedRasterImage {
	bytes: Uint8Array;
	ext: DecodedRasterExt;
	mimeType: string;
	width: number;
	height: number;
}

export interface EmfRecordAnalysis {
	isEmf: boolean;
	hasEmfPlus: boolean;
	hasGdiDrawRecords: boolean;
	hasExtendedGdiRecords: boolean;
}

export function uint8ToBase64(bytes: Uint8Array): string {
	const len = bytes.byteLength;
	if (len === 0) {
		return "";
	}
	const chunks: string[] = [];
	const chunkSize = 16_383; // multiple of 3 for clean chunk boundaries
	for (let offset = 0; offset < len; offset += chunkSize) {
		const end = Math.min(offset + chunkSize, len);
		let part = "";
		let i = offset;
		for (; i + 2 < end; i += 3) {
			const n =
				((bytes[i] ?? 0) << 16) | ((bytes[i + 1] ?? 0) << 8) | (bytes[i + 2] ?? 0);
			part +=
				(BASE64_ALPHABET[(n >>> 18) & 63] ?? "") +
				(BASE64_ALPHABET[(n >>> 12) & 63] ?? "") +
				(BASE64_ALPHABET[(n >>> 6) & 63] ?? "") +
				(BASE64_ALPHABET[n & 63] ?? "");
		}
		const rem = end - i;
		if (rem === 1) {
			const n = (bytes[i] ?? 0) << 16;
			part +=
				(BASE64_ALPHABET[(n >>> 18) & 63] ?? "") +
				(BASE64_ALPHABET[(n >>> 12) & 63] ?? "") +
				"==";
		} else if (rem === 2) {
			const n = ((bytes[i] ?? 0) << 16) | ((bytes[i + 1] ?? 0) << 8);
			part +=
				(BASE64_ALPHABET[(n >>> 18) & 63] ?? "") +
				(BASE64_ALPHABET[(n >>> 12) & 63] ?? "") +
				(BASE64_ALPHABET[(n >>> 6) & 63] ?? "") +
				"=";
		}
		chunks.push(part);
	}
	return chunks.join("");
}

function escapeXmlAttr(value: string): string {
	return value
		.replace(/&/g, "&amp;")
		.replace(/"/g, "&quot;")
		.replace(/</g, "&lt;")
		.replace(/>/g, "&gt;");
}

function escapeXmlText(value: string): string {
	return value
		.replace(/&/g, "&amp;")
		.replace(/</g, "&lt;")
		.replace(/>/g, "&gt;");
}

function fmtNum(n: number): string {
	if (!Number.isFinite(n)) {
		return "0";
	}
	const rounded = Math.round(n * 100) / 100;
	return Object.is(rounded, -0) ? "0" : String(rounded);
}

function rgbToHex(r: number, g: number, b: number): string {
	const hr = (r & 0xff).toString(16).padStart(2, "0");
	const hg = (g & 0xff).toString(16).padStart(2, "0");
	const hb = (b & 0xff).toString(16).padStart(2, "0");
	return `#${hr}${hg}${hb}`;
}

function colorRefToHex(colorRef: number): string {
	return rgbToHex(colorRef & 0xff, (colorRef >>> 8) & 0xff, (colorRef >>> 16) & 0xff);
}

function parsePngDimensions(bytes: Uint8Array): { width: number; height: number } | null {
	if (bytes.byteLength < 24) {
		return null;
	}
	if (
		bytes[12] !== 0x49 ||
		bytes[13] !== 0x48 ||
		bytes[14] !== 0x44 ||
		bytes[15] !== 0x52
	) {
		return null;
	}
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	const width = view.getUint32(16, false);
	const height = view.getUint32(20, false);
	if (width > 0 && height > 0) {
		return { width, height };
	}
	return null;
}

function parseJpegDimensions(bytes: Uint8Array): { width: number; height: number } | null {
	const len = bytes.byteLength;
	if (len < 4) {
		return null;
	}
	const view = new DataView(bytes.buffer, bytes.byteOffset, len);
	let offset = 2;
	while (offset < len - 1) {
		while (offset < len && bytes[offset] !== 0xff) {
			offset++;
		}
		while (offset < len && bytes[offset] === 0xff) {
			offset++;
		}
		if (offset >= len) {
			break;
		}
		const marker = bytes[offset] ?? 0;
		offset++;
		if (marker === 0xd9 || marker === 0xda) {
			break;
		}
		if (marker === 0x01 || (marker >= 0xd0 && marker <= 0xd8)) {
			continue;
		}
		if (offset + 2 > len) {
			break;
		}
		const segmentLen = view.getUint16(offset, false);
		if (segmentLen < 2) {
			break;
		}
		const isSof =
			(marker >= 0xc0 && marker <= 0xc3) ||
			(marker >= 0xc5 && marker <= 0xc7) ||
			(marker >= 0xc9 && marker <= 0xcb) ||
			(marker >= 0xcd && marker <= 0xcf);
		if (isSof && offset + 7 <= len) {
			const height = view.getUint16(offset + 3, false);
			const width = view.getUint16(offset + 5, false);
			if (width > 0 && height > 0) {
				return { width, height };
			}
		}
		offset += segmentLen;
	}
	return null;
}

function parseGifDimensions(bytes: Uint8Array): { width: number; height: number } | null {
	if (bytes.byteLength < 10) {
		return null;
	}
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	const width = view.getUint16(6, true);
	const height = view.getUint16(8, true);
	if (width > 0 && height > 0) {
		return { width, height };
	}
	return null;
}

function parseWebpDimensions(bytes: Uint8Array): { width: number; height: number } | null {
	if (bytes.byteLength < 25) {
		return null;
	}
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	const c0 = bytes[12];
	const c1 = bytes[13];
	const c2 = bytes[14];
	const c3 = bytes[15];

	// "VP8 " (lossy)
	if (c0 === 0x56 && c1 === 0x50 && c2 === 0x38 && c3 === 0x20 && bytes.byteLength >= 30) {
		if (bytes[23] === 0x9d && bytes[24] === 0x01 && bytes[25] === 0x2a) {
			const width = view.getUint16(26, true) & 0x3fff;
			const height = view.getUint16(28, true) & 0x3fff;
			if (width > 0 && height > 0) {
				return { width, height };
			}
		}
	}

	// "VP8L" (lossless)
	if (c0 === 0x56 && c1 === 0x50 && c2 === 0x38 && c3 === 0x4c && bytes[20] === 0x2f) {
		const bits = view.getUint32(21, true);
		const width = (bits & 0x3fff) + 1;
		const height = ((bits >>> 14) & 0x3fff) + 1;
		if (width > 0 && height > 0) {
			return { width, height };
		}
	}

	// "VP8X" (extended)
	if (c0 === 0x56 && c1 === 0x50 && c2 === 0x38 && c3 === 0x58 && bytes.byteLength >= 30) {
		const width =
			((bytes[24] ?? 0) | ((bytes[25] ?? 0) << 8) | ((bytes[26] ?? 0) << 16)) + 1;
		const height =
			((bytes[27] ?? 0) | ((bytes[28] ?? 0) << 8) | ((bytes[29] ?? 0) << 16)) + 1;
		if (width > 0 && height > 0) {
			return { width, height };
		}
	}

	return null;
}

/**
 * Sniffs misnamed raster files (PNG, JPEG, GIF, WebP, BMP, TIFF) stored with a metafile extension.
 * Converts TIFF and BMP buffers to browser-native PNG when decodable and extracts image dimensions.
 */
export function detectMisnamedRaster(bytes: Uint8Array): DetectedRasterImage | null {
	const len = bytes.byteLength;
	if (len < 4) {
		return null;
	}

	// PNG: 89 50 4E 47 0D 0A 1A 0A
	if (
		len >= 8 &&
		bytes[0] === 0x89 &&
		bytes[1] === 0x50 &&
		bytes[2] === 0x4e &&
		bytes[3] === 0x47 &&
		bytes[4] === 0x0d &&
		bytes[5] === 0x0a &&
		bytes[6] === 0x1a &&
		bytes[7] === 0x0a
	) {
		const dims = parsePngDimensions(bytes);
		return {
			bytes,
			ext: "png",
			mimeType: "image/png",
			width: dims?.width ?? DEFAULT_RASTER_WIDTH,
			height: dims?.height ?? DEFAULT_RASTER_HEIGHT,
		};
	}

	// JPEG: FF D8 FF
	if (bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) {
		const dims = parseJpegDimensions(bytes);
		return {
			bytes,
			ext: "jpeg",
			mimeType: "image/jpeg",
			width: dims?.width ?? DEFAULT_RASTER_WIDTH,
			height: dims?.height ?? DEFAULT_RASTER_HEIGHT,
		};
	}

	// GIF: GIF87a / GIF89a
	if (
		len >= 6 &&
		bytes[0] === 0x47 &&
		bytes[1] === 0x49 &&
		bytes[2] === 0x46 &&
		bytes[3] === 0x38 &&
		(bytes[4] === 0x37 || bytes[4] === 0x39) &&
		bytes[5] === 0x61
	) {
		const dims = parseGifDimensions(bytes);
		return {
			bytes,
			ext: "gif",
			mimeType: "image/gif",
			width: dims?.width ?? DEFAULT_RASTER_WIDTH,
			height: dims?.height ?? DEFAULT_RASTER_HEIGHT,
		};
	}

	// WebP: RIFF....WEBP
	if (
		len >= 12 &&
		bytes[0] === 0x52 &&
		bytes[1] === 0x49 &&
		bytes[2] === 0x46 &&
		bytes[3] === 0x46 &&
		bytes[8] === 0x57 &&
		bytes[9] === 0x45 &&
		bytes[10] === 0x42 &&
		bytes[11] === 0x50
	) {
		const dims = parseWebpDimensions(bytes);
		return {
			bytes,
			ext: "webp",
			mimeType: "image/webp",
			width: dims?.width ?? DEFAULT_RASTER_WIDTH,
			height: dims?.height ?? DEFAULT_RASTER_HEIGHT,
		};
	}

	// TIFF: II*\0 or MM\0* -> convert to PNG
	if (isTiffBuffer(bytes)) {
		try {
			const pngBytes = tiffFirstPageToPng(bytes);
			const dims = parsePngDimensions(pngBytes);
			return {
				bytes: pngBytes,
				ext: "png",
				mimeType: "image/png",
				width: dims?.width ?? DEFAULT_RASTER_WIDTH,
				height: dims?.height ?? DEFAULT_RASTER_HEIGHT,
			};
		} catch {
			return null;
		}
	}

	// BMP: "BM" + valid DIB header -> decode to PNG
	if (isBmpBuffer(bytes)) {
		const dibSlice = bytes.subarray(14);
		const header = parseDibHeader(dibSlice);
		if (!header) {
			return null;
		}
		const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
		const pixelOffset = view.getUint32(10, true);
		const safePixelOffset =
			pixelOffset >= 14 && pixelOffset < bytes.byteLength
				? pixelOffset
				: 14 + header.pixelDataOffsetInDib;
		const decoded = decodeDibToRgba(
			dibSlice,
			bytes.subarray(Math.min(safePixelOffset, bytes.byteLength))
		);
		if (decoded) {
			if (decoded.encoded) {
				return decoded.encoded;
			}
			const pngBytes = rgbaToPngBytes(decoded.rgba, decoded.width, decoded.height);
			return {
				bytes: pngBytes,
				ext: "png",
				mimeType: "image/png",
				width: decoded.width,
				height: decoded.height,
			};
		}
		return null;
	}

	return null;
}

/**
 * Wraps a decoded raster image into a standalone SVG document containing a base64 `<image>` element.
 */
export function buildRasterWrapperSvg(raster: DetectedRasterImage): string {
	const w = Math.max(1, Math.round(raster.width));
	const h = Math.max(1, Math.round(raster.height));
	const dataUri = `data:${raster.mimeType};base64,${uint8ToBase64(raster.bytes)}`;
	return (
		`<svg xmlns="${SVG_NAMESPACE}" viewBox="0 0 ${w} ${h}" width="${w}px" height="${h}px">` +
		`<image href="${dataUri}" x="0" y="0" width="${w}" height="${h}" preserveAspectRatio="none"/>` +
		`</svg>`
	);
}

function isValidEmfBuffer(bytes: Uint8Array): boolean {
	if (bytes.byteLength < EMF_MIN_HEADER_SIZE) {
		return false;
	}
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	return view.getUint32(0, true) === EMF_HEADER_TYPE && view.getUint32(40, true) === EMF_SIGNATURE;
}

/**
 * Scans an EMF buffer in a single pass to classify whether it contains EMF+ comments,
 * classic GDI draw records, or extended GDI records ignored by `rtf.js`.
 */
export function analyzeEmfRecords(bytes: Uint8Array): EmfRecordAnalysis {
	if (!isValidEmfBuffer(bytes)) {
		return {
			isEmf: false,
			hasEmfPlus: false,
			hasGdiDrawRecords: false,
			hasExtendedGdiRecords: false,
		};
	}

	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	const len = bytes.byteLength;
	let offset = 0;
	let hasEmfPlus = false;
	let hasGdiDrawRecords = false;
	let hasExtendedGdiRecords = false;

	while (offset + 8 <= len) {
		const recType = view.getUint32(offset, true);
		const recSize = view.getUint32(offset + 4, true);
		if (recSize < 8 || offset + recSize > len) {
			break;
		}
		if (recType === EMR_COMMENT && recSize >= 16) {
			const dataSize = view.getUint32(offset + 8, true);
			if (dataSize >= 4 && 12 + dataSize <= recSize) {
				if (view.getUint32(offset + 12, true) === EMFPLUS_COMMENT_SIGNATURE) {
					hasEmfPlus = true;
				}
			}
		} else {
			if (GDI_DRAW_RECORDS.has(recType)) {
				hasGdiDrawRecords = true;
			}
			if (EXTENDED_GDI_RECORDS.has(recType)) {
				hasExtendedGdiRecords = true;
			}
		}
		if (recType === EMR_EOF) {
			break;
		}
		offset += recSize;
	}

	return {
		isEmf: true,
		hasEmfPlus,
		hasGdiDrawRecords,
		hasExtendedGdiRecords,
	};
}

function concatUint8Arrays(chunks: readonly Uint8Array[], maxBytes?: number): Uint8Array {
	let total = 0;
	for (const c of chunks) {
		total += c.byteLength;
	}
	const outLen = maxBytes !== undefined && maxBytes > 0 ? Math.min(total, maxBytes) : total;
	const out = new Uint8Array(outLen);
	let offset = 0;
	for (const c of chunks) {
		if (offset >= outLen) {
			break;
		}
		const remaining = outLen - offset;
		if (c.byteLength <= remaining) {
			out.set(c, offset);
			offset += c.byteLength;
		} else {
			out.set(c.subarray(0, remaining), offset);
			offset += remaining;
		}
	}
	return out;
}

function decodeEmfPlusPixelBitmap(
	data: Uint8Array,
	pixelOffset: number,
	width: number,
	height: number,
	stride: number,
	pixelFormat: number
): DetectedRasterImage | null {
	if (
		width <= 0 ||
		height <= 0 ||
		width > MAX_BITMAP_SIDE ||
		height > MAX_BITMAP_SIDE ||
		width * height > MAX_BITMAP_PIXELS
	) {
		return null;
	}

	let bpp = 0;
	switch (pixelFormat) {
		case PIXEL_FORMAT_32BPP_PARGB:
		case PIXEL_FORMAT_32BPP_ARGB:
		case PIXEL_FORMAT_32BPP_RGB:
			bpp = 32;
			break;
		case PIXEL_FORMAT_24BPP_RGB:
			bpp = 24;
			break;
		case PIXEL_FORMAT_16BPP_RGB555:
		case PIXEL_FORMAT_16BPP_RGB565:
		case PIXEL_FORMAT_16BPP_ARGB1555:
			bpp = 16;
			break;
		default:
			return null;
	}

	const bytesPerPixel = bpp / 8;
	const minRowBytes = width * bytesPerPixel;
	const absStride = stride !== 0 ? Math.abs(stride) : Math.ceil(minRowBytes / 4) * 4;
	if (absStride < minRowBytes) {
		return null;
	}
	const requiredEnd = pixelOffset + (height - 1) * absStride + minRowBytes;
	if (requiredEnd > data.byteLength) {
		return null;
	}

	const rgba = new Uint8Array(width * height * 4);
	const flipY = stride < 0;

	for (let y = 0; y < height; y++) {
		const srcY = flipY ? height - 1 - y : y;
		const srcRow = pixelOffset + srcY * absStride;
		const dstRow = y * width * 4;

		if (pixelFormat === PIXEL_FORMAT_32BPP_PARGB) {
			for (let x = 0; x < width; x++) {
				const s = srcRow + x * 4;
				const d = dstRow + x * 4;
				const b = data[s] ?? 0;
				const g = data[s + 1] ?? 0;
				const r = data[s + 2] ?? 0;
				const a = data[s + 3] ?? 0;
				if (a === 0) {
					rgba[d] = 0;
					rgba[d + 1] = 0;
					rgba[d + 2] = 0;
					rgba[d + 3] = 0;
				} else if (a === 255) {
					rgba[d] = r;
					rgba[d + 1] = g;
					rgba[d + 2] = b;
					rgba[d + 3] = 255;
				} else {
					rgba[d] = Math.min(255, Math.round((r * 255) / a));
					rgba[d + 1] = Math.min(255, Math.round((g * 255) / a));
					rgba[d + 2] = Math.min(255, Math.round((b * 255) / a));
					rgba[d + 3] = a;
				}
			}
		} else if (pixelFormat === PIXEL_FORMAT_32BPP_ARGB) {
			for (let x = 0; x < width; x++) {
				const s = srcRow + x * 4;
				const d = dstRow + x * 4;
				rgba[d] = data[s + 2] ?? 0;
				rgba[d + 1] = data[s + 1] ?? 0;
				rgba[d + 2] = data[s] ?? 0;
				rgba[d + 3] = data[s + 3] ?? 255;
			}
		} else if (pixelFormat === PIXEL_FORMAT_32BPP_RGB) {
			for (let x = 0; x < width; x++) {
				const s = srcRow + x * 4;
				const d = dstRow + x * 4;
				rgba[d] = data[s + 2] ?? 0;
				rgba[d + 1] = data[s + 1] ?? 0;
				rgba[d + 2] = data[s] ?? 0;
				rgba[d + 3] = 255;
			}
		} else if (pixelFormat === PIXEL_FORMAT_24BPP_RGB) {
			for (let x = 0; x < width; x++) {
				const s = srcRow + x * 3;
				const d = dstRow + x * 4;
				rgba[d] = data[s + 2] ?? 0;
				rgba[d + 1] = data[s + 1] ?? 0;
				rgba[d + 2] = data[s] ?? 0;
				rgba[d + 3] = 255;
			}
		} else if (pixelFormat === PIXEL_FORMAT_16BPP_RGB565) {
			for (let x = 0; x < width; x++) {
				const s = srcRow + x * 2;
				const d = dstRow + x * 4;
				const px = (data[s] ?? 0) | ((data[s + 1] ?? 0) << 8);
				const r5 = (px >>> 11) & 0x1f;
				const g6 = (px >>> 5) & 0x3f;
				const b5 = px & 0x1f;
				rgba[d] = (r5 << 3) | (r5 >>> 2);
				rgba[d + 1] = (g6 << 2) | (g6 >>> 4);
				rgba[d + 2] = (b5 << 3) | (b5 >>> 2);
				rgba[d + 3] = 255;
			}
		} else {
			// 16bpp RGB555 or ARGB1555
			const hasAlpha = pixelFormat === PIXEL_FORMAT_16BPP_ARGB1555;
			for (let x = 0; x < width; x++) {
				const s = srcRow + x * 2;
				const d = dstRow + x * 4;
				const px = (data[s] ?? 0) | ((data[s + 1] ?? 0) << 8);
				const r5 = (px >>> 10) & 0x1f;
				const g5 = (px >>> 5) & 0x1f;
				const b5 = px & 0x1f;
				rgba[d] = (r5 << 3) | (r5 >>> 2);
				rgba[d + 1] = (g5 << 3) | (g5 >>> 2);
				rgba[d + 2] = (b5 << 3) | (b5 >>> 2);
				rgba[d + 3] = hasAlpha ? ((px & 0x8000) !== 0 ? 255 : 0) : 255;
			}
		}
	}

	const pngBytes = rgbaToPngBytes(rgba, width, height);
	return {
		bytes: pngBytes,
		ext: "png",
		mimeType: "image/png",
		width,
		height,
	};
}

function decodeEmfPlusImageObject(objectData: Uint8Array): DetectedRasterImage | null {
	if (objectData.byteLength < 8) {
		return null;
	}
	const view = new DataView(
		objectData.buffer,
		objectData.byteOffset,
		objectData.byteLength
	);
	// offset 0: version (u32), offset 4: imageType (u32)
	const imageType = view.getUint32(4, true);
	if (imageType !== EMFPLUS_IMAGE_TYPE_BITMAP) {
		return null;
	}
	if (objectData.byteLength < 28) {
		return null;
	}
	const width = view.getInt32(8, true);
	const height = view.getInt32(12, true);
	const stride = view.getInt32(16, true);
	const pixelFormat = view.getUint32(20, true);
	const bitmapType = view.getUint32(24, true);

	if (bitmapType === EMFPLUS_BITMAP_TYPE_PIXEL) {
		return decodeEmfPlusPixelBitmap(objectData, 28, width, height, stride, pixelFormat);
	}

	if (bitmapType === EMFPLUS_BITMAP_TYPE_COMPRESSED) {
		const compressed = objectData.subarray(28);
		const detected = detectMisnamedRaster(compressed);
		if (!detected) {
			return null;
		}
		return {
			...detected,
			width:
				detected.width > 0 && detected.width !== DEFAULT_RASTER_WIDTH
					? detected.width
					: width > 0
						? width
						: detected.width,
			height:
				detected.height > 0 && detected.height !== DEFAULT_RASTER_HEIGHT
					? detected.height
					: height > 0
						? height
						: detected.height,
		};
	}

	return null;
}

/**
 * Walks `EMR_COMMENT("EMF+")` records to extract and decode an embedded `EmfPlusObject`
 * (`0x4008`, `ObjectTypeImage = 5`), supporting multi-part continued objects (`0x8000`),
 * raw pixel bitmaps (32bpp PARGB/ARGB/RGB, 24bpp RGB, 16bpp), and compressed bitmaps
 * (PNG, JPEG, GIF, WebP, TIFF, BMP).
 */
export function tryDecodeEmfPlusImage(bytes: Uint8Array): DetectedRasterImage | null {
	if (!isValidEmfBuffer(bytes)) {
		return null;
	}

	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	const len = bytes.byteLength;
	const emfPlusChunks: Uint8Array[] = [];
	if (analyzeEmfRecords(bytes).hasGdiDrawRecords) {
		return null;
	}
	let offset = 0;

	while (offset + 8 <= len) {
		const recType = view.getUint32(offset, true);
		const recSize = view.getUint32(offset + 4, true);
		if (recSize < 8 || offset + recSize > len) {
			break;
		}
		if (recType === EMR_COMMENT && recSize >= 16) {
			const dataSize = view.getUint32(offset + 8, true);
			if (dataSize > 4 && 12 + dataSize <= recSize) {
				if (view.getUint32(offset + 12, true) === EMFPLUS_COMMENT_SIGNATURE) {
					emfPlusChunks.push(bytes.subarray(offset + 16, offset + 12 + dataSize));
				}
			}
		}
		if (recType === EMR_EOF) {
			break;
		}
		offset += recSize;
	}

	const firstEmfPlusChunk = emfPlusChunks[0];
	if (!firstEmfPlusChunk) {
		return null;
	}

	const stream =
		emfPlusChunks.length === 1 ? firstEmfPlusChunk : concatUint8Arrays(emfPlusChunks);
	const sView = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
	const sLen = stream.byteLength;

	interface PendingContinuation {
		objectId: number;
		objectType: number;
		totalSize: number;
		received: number;
		chunks: Uint8Array[];
	}

	const pendingByKey = new Map<number, PendingContinuation>();
	const completedImages: Array<{ objectId: number; data: Uint8Array }> = [];
	let drawOffset = -1;
	let drawFlags = 0;
	let hasHeader = false;

	const finalizePending = (key: number): void => {
		const pending = pendingByKey.get(key);
		if (!pending) {
			return;
		}
		pendingByKey.delete(key);
		if (pending.objectType === EMFPLUS_OBJECT_TYPE_IMAGE) {
			completedImages.push({
				objectId: pending.objectId,
				data: concatUint8Arrays(pending.chunks, pending.totalSize),
			});
		}
	};

	let pos = 0;
	while (pos + 12 <= sLen) {
		const recType = sView.getUint16(pos, true);
		const recFlags = sView.getUint16(pos + 2, true);
		const recSize = sView.getUint32(pos + 4, true);
		const recDataSize = sView.getUint32(pos + 8, true);
		if (recSize < 12 || pos + recSize > sLen || recDataSize > recSize - 12) {
			return null;
		}
		const safeDataSize = Math.min(recDataSize, recSize - 12);
		const dataStart = pos + 12;
		const dataSlice = stream.subarray(dataStart, dataStart + safeDataSize);

		if (recType === EMFPLUS_REC_HEADER) {
			if (pos !== 0) return null;
			hasHeader = true;
		} else if (recType === EMFPLUS_REC_ENDOFFILE) {
			if (pos + recSize !== sLen) return null;
		} else if (recType === EMFPLUS_REC_DRAWIMAGE) {
			// Only an unmodified, single rectangular draw can replace the entire metafile.
			if (
				drawOffset !== -1 || completedImages.length !== 1 ||
				completedImages[0]?.objectId !== (recFlags & 0xff) ||
				(recFlags & ~0x40ff) !== 0 ||
				recDataSize !== ((recFlags & 0x4000) !== 0 ? 32 : 40) ||
				sView.getUint32(dataStart, true) !== 0xffffffff ||
				sView.getUint32(dataStart + 4, true) !== 2
			) {
				return null;
			}
			drawOffset = dataStart;
			drawFlags = recFlags;
		} else if (recType === EMFPLUS_REC_OBJECT) {
			const isContinued = (recFlags & 0x8000) !== 0;
			const objectType = (recFlags >>> 8) & 0x7f;
			const objectId = recFlags & 0xff;
			const key = (objectType << 8) | objectId;

			const existing = pendingByKey.get(key);
			if (!existing) {
				if (!isContinued) {
					if (objectType === EMFPLUS_OBJECT_TYPE_IMAGE) {
						completedImages.push({ objectId, data: dataSlice });
					}
				} else if (dataSlice.byteLength >= 4) {
					const totalSize = sView.getUint32(dataStart, true);
					const firstChunk = dataSlice.subarray(4);
					const pending: PendingContinuation = {
						objectId,
						objectType,
						totalSize,
						received: firstChunk.byteLength,
						chunks: [firstChunk],
					};
					pendingByKey.set(key, pending);
					if (totalSize > 0 && pending.received >= totalSize) {
						finalizePending(key);
					}
				}
			} else {
				let chunkPayload = dataSlice;
				if (
					isContinued &&
					dataSlice.byteLength >= 4 &&
					sView.getUint32(dataStart, true) === existing.totalSize &&
					existing.received + dataSlice.byteLength !== existing.totalSize
				) {
					chunkPayload = dataSlice.subarray(4);
				}
				existing.chunks.push(chunkPayload);
				existing.received += chunkPayload.byteLength;
				if (!isContinued || (existing.totalSize > 0 && existing.received >= existing.totalSize)) {
					finalizePending(key);
				}
			}
		} else {
			// Other drawing, clipping, transform and graphics-state records require rendering.
			return null;
		}

		pos += recSize;
	}

	const entry = completedImages[0];
	if (pos !== sLen || pendingByKey.size !== 0 || completedImages.length !== 1 || !entry) {
		return null;
	}
	const decoded = decodeEmfPlusImageObject(entry.data);
	if (!decoded) return null;
	// Preserve legacy bitmap-only containers without an EMF+ drawing stream.
	if (drawOffset === -1) return hasHeader ? null : decoded;

	const compressed = (drawFlags & 0x4000) !== 0;
	const dest = (i: number): number => compressed
		? sView.getInt16(drawOffset + 24 + i * 2, true)
		: sView.getFloat32(drawOffset + 24 + i * 4, true);
	const left = view.getInt32(8, true);
	const top = view.getInt32(12, true);
	const width = view.getInt32(16, true) - left;
	const height = view.getInt32(20, true) - top;
	if (
		sView.getFloat32(drawOffset + 8, true) !== 0 ||
		sView.getFloat32(drawOffset + 12, true) !== 0 ||
		sView.getFloat32(drawOffset + 16, true) !== decoded.width ||
		sView.getFloat32(drawOffset + 20, true) !== decoded.height ||
		width <= 0 || height <= 0 ||
		dest(0) !== left || dest(1) !== top || dest(2) !== width || dest(3) !== height
	) {
		return null;
	}
	return decoded;
}

// ---------------------------------------------------------------------------
// DIB-to-RGBA decoder (shared by BMP sniffer and GDI EMF bitmap blits)
// ---------------------------------------------------------------------------

interface MaskInfo {
	mask: number;
	shift: number;
	maxVal: number;
}

function buildMaskInfo(mask: number): MaskInfo {
	const u = mask >>> 0;
	if (u === 0) {
		return { mask: 0, shift: 0, maxVal: 0 };
	}
	let shift = 0;
	let shifted = u;
	while ((shifted & 1) === 0 && shift < 32) {
		shifted >>>= 1;
		shift++;
	}
	return { mask: u, shift, maxVal: shifted >>> 0 };
}

function extractMaskedChannel(pixel: number, info: MaskInfo): number {
	if (info.maxVal === 0) {
		return 0;
	}
	const raw = ((pixel & info.mask) >>> info.shift) >>> 0;
	if (info.maxVal === 255) {
		return raw & 0xff;
	}
	return Math.min(255, Math.round((raw * 255) / info.maxVal));
}

interface DibDecodeOptions {
	hasSrcAlpha?: boolean;
	premultipliedAlpha?: boolean;
	constantAlpha?: number;
	crop?: {
		xSrc: number;
		ySrc: number;
		cxSrc: number;
		cySrc: number;
		bottomUpSrcCoords?: boolean;
	};
}

interface DecodedDibResult {
	width: number;
	height: number;
	rgba: Uint8Array;
	encoded?: DetectedRasterImage;
}

function decodeDibToRgba(
	bmiBytes: Uint8Array,
	bitsBytes: Uint8Array,
	options?: DibDecodeOptions
): DecodedDibResult | null {
	if (bmiBytes.byteLength < 12) {
		return null;
	}
	const view = new DataView(bmiBytes.buffer, bmiBytes.byteOffset, bmiBytes.byteLength);
	const headerSize = view.getUint32(0, true);
	if (headerSize < 12 || headerSize > bmiBytes.byteLength) {
		return null;
	}

	let width = 0;
	let rawHeight = 0;
	let bitCount = 0;
	let compression = BI_RGB;
	let clrUsed = 0;
	let isCore = false;

	if (headerSize === 12) {
		isCore = true;
		width = view.getUint16(4, true);
		rawHeight = view.getUint16(6, true);
		bitCount = view.getUint16(10, true);
	} else {
		if (headerSize < 40) {
			return null;
		}
		width = view.getInt32(4, true);
		rawHeight = view.getInt32(8, true);
		bitCount = view.getUint16(14, true);
		compression = view.getUint32(16, true);
		clrUsed = view.getUint32(32, true);
	}

	const height = Math.abs(rawHeight);
	const isBottomUp = rawHeight > 0;
	if (
		width <= 0 ||
		height <= 0 ||
		width > MAX_BITMAP_SIDE ||
		height > MAX_BITMAP_SIDE ||
		width * height > MAX_BITMAP_PIXELS
	) {
		return null;
	}

	if (compression === BI_JPEG || compression === BI_PNG) {
		const detected = detectMisnamedRaster(bitsBytes);
		if (detected) {
			return {
				width: detected.width,
				height: detected.height,
				rgba: new Uint8Array(0),
				encoded: detected,
			};
		}
		return null;
	}

	if (
		compression !== BI_RGB &&
		compression !== BI_BITFIELDS &&
		compression !== BI_ALPHABITFIELDS
	) {
		return null;
	}

	let rMask = buildMaskInfo(0x00ff0000);
	let gMask = buildMaskInfo(0x0000ff00);
	let bMask = buildMaskInfo(0x000000ff);
	let aMask = buildMaskInfo(0xff000000);
	let maskBytesAfterHeader = 0;

	if (compression === BI_BITFIELDS || compression === BI_ALPHABITFIELDS) {
		const maskOff = headerSize === 40 ? 40 : 40;
		const neededMasks = compression === BI_ALPHABITFIELDS ? 4 : 3;
		if (maskOff + neededMasks * 4 <= bmiBytes.byteLength) {
			rMask = buildMaskInfo(view.getUint32(maskOff, true));
			gMask = buildMaskInfo(view.getUint32(maskOff + 4, true));
			bMask = buildMaskInfo(view.getUint32(maskOff + 8, true));
			if (compression === BI_ALPHABITFIELDS) {
				aMask = buildMaskInfo(view.getUint32(maskOff + 12, true));
			} else if (headerSize >= 56 && maskOff + 16 <= bmiBytes.byteLength) {
				const maybeA = view.getUint32(maskOff + 12, true);
				if (maybeA !== 0) {
					aMask = buildMaskInfo(maybeA);
				}
			}
		}
		if (headerSize === 40) {
			maskBytesAfterHeader = neededMasks * 4;
		}
	} else if (bitCount === 16) {
		rMask = buildMaskInfo(0x7c00);
		gMask = buildMaskInfo(0x03e0);
		bMask = buildMaskInfo(0x001f);
		aMask = buildMaskInfo(0);
	}

	const paletteOffset = headerSize + maskBytesAfterHeader;
	const paletteEntrySize = isCore ? 3 : 4;
	const maxPaletteEntries =
		bitCount <= 8 ? (clrUsed > 0 ? Math.min(clrUsed, 256) : 1 << bitCount) : 0;
	const paletteR = new Uint8Array(256);
	const paletteG = new Uint8Array(256);
	const paletteB = new Uint8Array(256);

	for (let i = 0; i < maxPaletteEntries; i++) {
		const pOff = paletteOffset + i * paletteEntrySize;
		if (pOff + 3 > bmiBytes.byteLength) {
			break;
		}
		paletteB[i] = bmiBytes[pOff] ?? 0;
		paletteG[i] = bmiBytes[pOff + 1] ?? 0;
		paletteR[i] = bmiBytes[pOff + 2] ?? 0;
	}

	const rowStride = Math.floor((width * bitCount + 31) / 32) * 4;
	if (rowStride <= 0 || bitsBytes.byteLength < rowStride * height) {
		// Allow slightly truncated final padding bytes on last scanline
		const minLastRow = Math.ceil((width * bitCount) / 8);
		if (bitsBytes.byteLength < (height - 1) * rowStride + minLastRow) {
			return null;
		}
	}

	const constAlpha = options?.constantAlpha ?? 255;
	const useSrcAlpha = options?.hasSrcAlpha === true && bitCount === 32;
	const unpremultiply = options?.premultipliedAlpha === true;

	const fullRgba = new Uint8Array(width * height * 4);
	const bitsView = new DataView(bitsBytes.buffer, bitsBytes.byteOffset, bitsBytes.byteLength);

	for (let y = 0; y < height; y++) {
		const srcY = isBottomUp ? height - 1 - y : y;
		const srcRow = srcY * rowStride;
		const dstRow = y * width * 4;

		if (bitCount === 32) {
			for (let x = 0; x < width; x++) {
				const s = srcRow + x * 4;
				const d = dstRow + x * 4;
				let r: number;
				let g: number;
				let b: number;
				let a: number;
				if (compression === BI_BITFIELDS || compression === BI_ALPHABITFIELDS) {
					const px = bitsView.getUint32(s, true);
					r = extractMaskedChannel(px, rMask);
					g = extractMaskedChannel(px, gMask);
					b = extractMaskedChannel(px, bMask);
					a = useSrcAlpha ? extractMaskedChannel(px, aMask) : 255;
				} else {
					b = bitsBytes[s] ?? 0;
					g = bitsBytes[s + 1] ?? 0;
					r = bitsBytes[s + 2] ?? 0;
					a = useSrcAlpha ? (bitsBytes[s + 3] ?? 0) : 255;
				}

				if (useSrcAlpha) {
					if (unpremultiply && a > 0 && a < 255) {
						r = Math.min(255, Math.round((r * 255) / a));
						g = Math.min(255, Math.round((g * 255) / a));
						b = Math.min(255, Math.round((b * 255) / a));
					} else if (unpremultiply && a === 0) {
						r = 0;
						g = 0;
						b = 0;
					}
					a = constAlpha === 255 ? a : Math.round((a * constAlpha) / 255);
				} else {
					a = constAlpha;
				}
				fullRgba[d] = r;
				fullRgba[d + 1] = g;
				fullRgba[d + 2] = b;
				fullRgba[d + 3] = a;
			}
		} else if (bitCount === 24) {
			for (let x = 0; x < width; x++) {
				const s = srcRow + x * 3;
				const d = dstRow + x * 4;
				fullRgba[d] = bitsBytes[s + 2] ?? 0;
				fullRgba[d + 1] = bitsBytes[s + 1] ?? 0;
				fullRgba[d + 2] = bitsBytes[s] ?? 0;
				fullRgba[d + 3] = constAlpha;
			}
		} else if (bitCount === 16) {
			for (let x = 0; x < width; x++) {
				const s = srcRow + x * 2;
				const d = dstRow + x * 4;
				const px = (bitsBytes[s] ?? 0) | ((bitsBytes[s + 1] ?? 0) << 8);
				fullRgba[d] = extractMaskedChannel(px, rMask);
				fullRgba[d + 1] = extractMaskedChannel(px, gMask);
				fullRgba[d + 2] = extractMaskedChannel(px, bMask);
				fullRgba[d + 3] = constAlpha;
			}
		} else if (bitCount === 8) {
			for (let x = 0; x < width; x++) {
				const idx = bitsBytes[srcRow + x] ?? 0;
				const d = dstRow + x * 4;
				fullRgba[d] = paletteR[idx] ?? 0;
				fullRgba[d + 1] = paletteG[idx] ?? 0;
				fullRgba[d + 2] = paletteB[idx] ?? 0;
				fullRgba[d + 3] = constAlpha;
			}
		} else if (bitCount === 4) {
			for (let x = 0; x < width; x++) {
				const byteVal = bitsBytes[srcRow + (x >>> 1)] ?? 0;
				const idx = (x & 1) === 0 ? (byteVal >>> 4) & 0x0f : byteVal & 0x0f;
				const d = dstRow + x * 4;
				fullRgba[d] = paletteR[idx] ?? 0;
				fullRgba[d + 1] = paletteG[idx] ?? 0;
				fullRgba[d + 2] = paletteB[idx] ?? 0;
				fullRgba[d + 3] = constAlpha;
			}
		} else if (bitCount === 1) {
			for (let x = 0; x < width; x++) {
				const byteVal = bitsBytes[srcRow + (x >>> 3)] ?? 0;
				const idx = (byteVal >>> (7 - (x & 7))) & 1;
				const d = dstRow + x * 4;
				fullRgba[d] = paletteR[idx] ?? 0;
				fullRgba[d + 1] = paletteG[idx] ?? 0;
				fullRgba[d + 2] = paletteB[idx] ?? 0;
				fullRgba[d + 3] = constAlpha;
			}
		} else {
			return null;
		}
	}

	const crop = options?.crop;
	if (!crop) {
		return { width, height, rgba: fullRgba };
	}

	const srcW = Math.abs(crop.cxSrc);
	const srcH = Math.abs(crop.cySrc);
	if (srcW === 0 || srcH === 0) {
		return { width, height, rgba: fullRgba };
	}

	const flipX = crop.cxSrc < 0;
	const flipY = crop.cySrc < 0;
	const rawStartX = flipX ? crop.xSrc + crop.cxSrc : crop.xSrc;
	let rawStartY = flipY ? crop.ySrc + crop.cySrc : crop.ySrc;
	if (crop.bottomUpSrcCoords && isBottomUp) {
		rawStartY = height - rawStartY - srcH;
	}

	if (
		!flipX &&
		!flipY &&
		rawStartX === 0 &&
		rawStartY === 0 &&
		srcW === width &&
		srcH === height
	) {
		return { width, height, rgba: fullRgba };
	}

	const startX = rawStartX;
	const startY = rawStartY;
	if (
		startX < 0 ||
		startY < 0 ||
		startX >= width ||
		startY >= height ||
		startX + srcW > width + 2 ||
		startY + srcH > height + 2
	) {
		// Embedded DIB in EMF records is frequently pre-sliced to the source rect.
		if (!flipX && !flipY) {
			return { width, height, rgba: fullRgba };
		}
	}
	const clampedX = Math.max(0, Math.min(width - 1, startX));
	const clampedY = Math.max(0, Math.min(height - 1, startY));
	const outW = Math.max(1, Math.min(srcW, width - clampedX));
	const outH = Math.max(1, Math.min(srcH, height - clampedY));
	const cropped = new Uint8Array(outW * outH * 4);

	for (let y = 0; y < outH; y++) {
		const sy = clampedY + (flipY ? outH - 1 - y : y);
		for (let x = 0; x < outW; x++) {
			const sx = clampedX + (flipX ? outW - 1 - x : x);
			const s = (sy * width + sx) * 4;
			const d = (y * outW + x) * 4;
			cropped[d] = fullRgba[s] ?? 0;
			cropped[d + 1] = fullRgba[s + 1] ?? 0;
			cropped[d + 2] = fullRgba[s + 2] ?? 0;
			cropped[d + 3] = fullRgba[s + 3] ?? 255;
		}
	}

	return { width: outW, height: outH, rgba: cropped };
}

// ---------------------------------------------------------------------------
// Extended GDI EMF-to-SVG Renderer
// ---------------------------------------------------------------------------

interface AffineMatrix {
	m11: number;
	m12: number;
	m21: number;
	m22: number;
	dx: number;
	dy: number;
}

interface GdiPen {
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

interface GdiBrush {
	kind: "brush";
	isNull: boolean;
	color: string;
}

interface GdiFont {
	kind: "font";
	faceName: string;
	height: number;
	escapement: number;
	weight: number;
	italic: boolean;
	underline: boolean;
	strikeOut: boolean;
}

type GdiObject = GdiPen | GdiBrush | GdiFont;

interface GdiDcState {
	world: AffineMatrix;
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

const IDENTITY_MATRIX: AffineMatrix = {
	m11: 1,
	m12: 0,
	m21: 0,
	m22: 1,
	dx: 0,
	dy: 0,
};

function multiplyMatrices(a: AffineMatrix, b: AffineMatrix): AffineMatrix {
	return {
		m11: a.m11 * b.m11 + a.m12 * b.m21,
		m12: a.m11 * b.m12 + a.m12 * b.m22,
		m21: a.m21 * b.m11 + a.m22 * b.m21,
		m22: a.m21 * b.m12 + a.m22 * b.m22,
		dx: a.dx * b.m11 + a.dy * b.m21 + b.dx,
		dy: a.dx * b.m12 + a.dy * b.m22 + b.dy,
	};
}

function applyMatrix(m: AffineMatrix, x: number, y: number): [number, number] {
	return [x * m.m11 + y * m.m21 + m.dx, x * m.m12 + y * m.m22 + m.dy];
}

function cloneDcState(dc: GdiDcState): GdiDcState {
	return {
		...dc,
		world: { ...dc.world },
		clipIds: [...dc.clipIds],
	};
}

const STOCK_WHITE_BRUSH: GdiBrush = { kind: "brush", isNull: false, color: "#ffffff" };
const STOCK_LTGRAY_BRUSH: GdiBrush = { kind: "brush", isNull: false, color: "#c0c0c0" };
const STOCK_GRAY_BRUSH: GdiBrush = { kind: "brush", isNull: false, color: "#808080" };
const STOCK_DKGRAY_BRUSH: GdiBrush = { kind: "brush", isNull: false, color: "#404040" };
const STOCK_BLACK_BRUSH: GdiBrush = { kind: "brush", isNull: false, color: "#000000" };
const STOCK_NULL_BRUSH: GdiBrush = { kind: "brush", isNull: true, color: "none" };

const STOCK_WHITE_PEN: GdiPen = {
	kind: "pen",
	isNull: false,
	color: "#ffffff",
	width: 1,
	style: PS_SOLID,
	isGeometric: false,
	lineCap: "round",
	lineJoin: "round",
};
const STOCK_BLACK_PEN: GdiPen = {
	kind: "pen",
	isNull: false,
	color: "#000000",
	width: 1,
	style: PS_SOLID,
	isGeometric: false,
	lineCap: "round",
	lineJoin: "round",
};
const STOCK_NULL_PEN: GdiPen = {
	kind: "pen",
	isNull: true,
	color: "none",
	width: 0,
	style: PS_NULL,
	isGeometric: false,
	lineCap: "round",
	lineJoin: "round",
};

const STOCK_SANS_FONT: GdiFont = {
	kind: "font",
	faceName: "sans-serif",
	height: 12,
	escapement: 0,
	weight: 400,
	italic: false,
	underline: false,
	strikeOut: false,
};
const STOCK_MONO_FONT: GdiFont = {
	kind: "font",
	faceName: "monospace",
	height: 12,
	escapement: 0,
	weight: 400,
	italic: false,
	underline: false,
	strikeOut: false,
};

function getStockObject(handle: number): GdiObject | null {
	switch (handle >>> 0) {
		case 0x80000000:
			return STOCK_WHITE_BRUSH;
		case 0x80000001:
			return STOCK_LTGRAY_BRUSH;
		case 0x80000002:
			return STOCK_GRAY_BRUSH;
		case 0x80000003:
			return STOCK_DKGRAY_BRUSH;
		case 0x80000004:
			return STOCK_BLACK_BRUSH;
		case 0x80000005:
			return STOCK_NULL_BRUSH;
		case 0x80000006:
			return STOCK_WHITE_PEN;
		case 0x80000007:
			return STOCK_BLACK_PEN;
		case 0x80000008:
			return STOCK_NULL_PEN;
		case 0x8000000a:
		case 0x8000000b:
		case 0x80000010:
			return STOCK_MONO_FONT;
		case 0x8000000c:
		case 0x8000000d:
		case 0x8000000e:
		case 0x80000011:
			return STOCK_SANS_FONT;
		default:
			return null;
	}
}

function decodeUtf16LeNullTerminated(
	bytes: Uint8Array,
	offset: number,
	maxChars: number
): string {
	let out = "";
	for (let i = 0; i < maxChars; i++) {
		const pos = offset + i * 2;
		if (pos + 2 > bytes.byteLength) {
			break;
		}
		const code = (bytes[pos] ?? 0) | ((bytes[pos + 1] ?? 0) << 8);
		if (code === 0) {
			break;
		}
		out += String.fromCharCode(code);
	}
	return out;
}

function stripIllegalXmlControlChars(text: string): string {
	let out = "";
	for (let i = 0; i < text.length; i++) {
		const code = text.charCodeAt(i);
		if (
			code === 0x09 ||
			code === 0x0a ||
			code === 0x0d ||
			(code >= 0x20 && code !== 0xfffe && code !== 0xffff)
		) {
			out += text[i] ?? "";
		}
	}
	return out;
}

let ansiDecoder: TextDecoder | null = null;
function decodeAnsiBytes(slice: Uint8Array): string {
	if (!ansiDecoder) {
		try {
			ansiDecoder = new TextDecoder("windows-1252");
		} catch {
			ansiDecoder = new TextDecoder("utf-8");
		}
	}
	return ansiDecoder.decode(slice);
}

/**
 * Pure TypeScript GDI EMF-to-SVG renderer supporting records skipped by `rtf.js`:
 * `EMR_EXTTEXTOUTW`/`A`, `EMR_EXTCREATEFONTINDIRECTW`, `EMR_GRADIENTFILL`,
 * `EMR_ALPHABLEND`, `EMR_STRETCHDIBITS`, `EMR_BITBLT`, `EMR_STRETCHBLT`, plus
 * full GDI transforms, paths, clipping, pens, brushes, and geometric primitives.
 */
export function tryRenderExtendedGdiEmf(
	bytes: Uint8Array,
	dims: MetafileDimensions
): string | null {
	if (!isValidEmfBuffer(bytes)) {
		return null;
	}

	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	const len = bytes.byteLength;
	const headerSize = view.getUint32(4, true);
	if (headerSize < EMF_MIN_HEADER_SIZE || headerSize > len) {
		return null;
	}

	const svgW = Math.max(1, Math.round(dims.width));
	const svgH = Math.max(1, Math.round(dims.height));

	// ENHMETAHEADER bounds and reference device metrics
	const boundsL = view.getInt32(8, true);
	const boundsT = view.getInt32(12, true);
	const boundsR = view.getInt32(16, true);
	const boundsB = view.getInt32(20, true);
	const boundsW = boundsR - boundsL;
	const boundsH = boundsB - boundsT;

	const frameL = view.getInt32(24, true);
	const frameT = view.getInt32(28, true);
	const frameR = view.getInt32(32, true);
	const frameB = view.getInt32(36, true);

	const szlDevCx = view.getInt32(72, true);
	const szlDevCy = view.getInt32(76, true);
	const szlMmCx = view.getInt32(80, true);
	const szlMmCy = view.getInt32(84, true);
	const szlUmCx = headerSize >= 108 ? view.getInt32(100, true) : 0;
	const szlUmCy = headerSize >= 108 ? view.getInt32(104, true) : 0;

	const pxPerMmX =
		szlUmCx > 0 && szlDevCx > 0
			? (szlDevCx * 1000) / szlUmCx
			: szlMmCx > 0 && szlDevCx > 0
				? szlDevCx / szlMmCx
				: 96 / 25.4;
	const pxPerMmY =
		szlUmCy > 0 && szlDevCy > 0
			? (szlDevCy * 1000) / szlUmCy
			: szlMmCy > 0 && szlDevCy > 0
				? szlDevCy / szlMmCy
				: 96 / 25.4;

	// Compute Win32 PlayEnhMetaFile device frame, with safe fallback to rclBounds when
	// synthetic/mismatched DPI headers place rclBounds outside the nominal device frame.
	let devOriginX = 0;
	let devOriginY = 0;
	let devWidth = svgW;
	let devHeight = svgH;

	const frameDevL = (frameL / 100) * pxPerMmX;
	const frameDevT = (frameT / 100) * pxPerMmY;
	const frameDevR = (frameR / 100) * pxPerMmX;
	const frameDevB = (frameB / 100) * pxPerMmY;
	const frameDevW = frameDevR - frameDevL;
	const frameDevH = frameDevB - frameDevT;

	const hasValidBounds = boundsW > 0 && boundsH > 0;
	const hasValidFrameDev = frameDevW > 0 && frameDevH > 0 && szlDevCx > 0 && szlMmCx > 0;

	if (hasValidFrameDev && hasValidBounds) {
		const tolX = frameDevW * 0.05 + 4;
		const tolY = frameDevH * 0.05 + 4;
		const boundsFitInFrame =
			boundsL >= frameDevL - tolX &&
			boundsR <= frameDevR + tolX &&
			boundsT >= frameDevT - tolY &&
			boundsB <= frameDevB + tolY;
		if (boundsFitInFrame) {
			devOriginX = frameDevL;
			devOriginY = frameDevT;
			devWidth = frameDevW;
			devHeight = frameDevH;
		} else {
			devOriginX = boundsL;
			devOriginY = boundsT;
			devWidth = boundsW;
			devHeight = boundsH;
		}
	} else if (hasValidBounds) {
		devOriginX = boundsL;
		devOriginY = boundsT;
		devWidth = boundsW;
		devHeight = boundsH;
	} else if (hasValidFrameDev) {
		devOriginX = frameDevL;
		devOriginY = frameDevT;
		devWidth = frameDevW;
		devHeight = frameDevH;
	}

	const devToSvg: AffineMatrix = {
		m11: svgW / devWidth,
		m12: 0,
		m21: 0,
		m22: svgH / devHeight,
		dx: -devOriginX * (svgW / devWidth),
		dy: -devOriginY * (svgH / devHeight),
	};

	const initExtX = Math.max(1, Math.round(devWidth));
	const initExtY = Math.max(1, Math.round(devHeight));

	let dc: GdiDcState = {
		world: { ...IDENTITY_MATRIX },
		mapMode: MM_TEXT,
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
		font: STOCK_SANS_FONT,
		textColor: "#000000",
		bkColor: "#ffffff",
		bkMode: 2, // OPAQUE
		polyFillMode: 1, // ALTERNATE
		textAlign: 0, // TA_LEFT | TA_TOP
		curX: 0,
		curY: 0,
		clipIds: [],
	};

	const dcStack: GdiDcState[] = [];
	const objects = new Map<number, GdiObject>();

	const defs: string[] = [];
	const body: string[] = [];
	const gradientCache = new Map<string, string>();
	let nextGradientId = 1;
	let nextClipId = 1;
	let activeClipIds: string[] = [];
	let drawableCount = 0;

	let inPath = false;
	let pathCmds: string[] = [];
	let pathHasOpenSubpath = false;
	let pathMinX = Infinity;
	let pathMinY = Infinity;
	let pathMaxX = -Infinity;
	let pathMaxY = -Infinity;
	let finishedPathD: string | null = null;
	let finishedPathHasArea = false;

	const resetPathTracker = (): void => {
		pathCmds = [];
		pathHasOpenSubpath = false;
		pathMinX = Infinity;
		pathMinY = Infinity;
		pathMaxX = -Infinity;
		pathMaxY = -Infinity;
	};

	const recordPathPt = (sx: number, sy: number): void => {
		if (sx < pathMinX) pathMinX = sx;
		if (sy < pathMinY) pathMinY = sy;
		if (sx > pathMaxX) pathMaxX = sx;
		if (sy > pathMaxY) pathMaxY = sy;
	};

	const getTotalTransform = (): AffineMatrix => {
		let sx = 1;
		let sy = 1;
		if (dc.mapMode === MM_TEXT) {
			sx = 1;
			sy = 1;
		} else if (dc.mapMode === MM_ISOTROPIC) {
			const rawSx = dc.winExtX !== 0 ? dc.vpExtX / dc.winExtX : 1;
			const rawSy = dc.winExtY !== 0 ? dc.vpExtY / dc.winExtY : 1;
			const mag = Math.min(Math.abs(rawSx), Math.abs(rawSy));
			sx = rawSx < 0 ? -mag : mag;
			sy = rawSy < 0 ? -mag : mag;
		} else {
			sx = dc.winExtX !== 0 ? dc.vpExtX / dc.winExtX : 1;
			sy = dc.winExtY !== 0 ? dc.vpExtY / dc.winExtY : 1;
		}
		const pageToDev: AffineMatrix = {
			m11: sx,
			m12: 0,
			m21: 0,
			m22: sy,
			dx: dc.vpOrgX - dc.winOrgX * sx,
			dy: dc.vpOrgY - dc.winOrgY * sy,
		};
		return multiplyMatrices(multiplyMatrices(dc.world, pageToDev), devToSvg);
	};

	const syncClipGroups = (): void => {
		let common = 0;
		while (
			common < activeClipIds.length &&
			common < dc.clipIds.length &&
			activeClipIds[common] === dc.clipIds[common]
		) {
			common++;
		}
		for (let i = activeClipIds.length - 1; i >= common; i--) {
			body.push("</g>");
		}
		for (let i = common; i < dc.clipIds.length; i++) {
			const cid = dc.clipIds[i];
			if (cid) {
				body.push(`<g clip-path="url(#${cid})">`);
			}
		}
		activeClipIds = [...dc.clipIds];
	};

	const emitDrawable = (markup: string): void => {
		syncClipGroups();
		body.push(markup);
		drawableCount++;
	};

	const getFillRuleAttr = (): string =>
		dc.polyFillMode === 2 ? ` fill-rule="nonzero"` : ` fill-rule="evenodd"`;

	const buildStrokeAttrs = (t: AffineMatrix): string => {
		if (dc.pen.isNull) {
			return "";
		}
		const avgScale =
			(Math.hypot(t.m11, t.m12) + Math.hypot(t.m21, t.m22)) / 2;
		const devScale = (Math.abs(devToSvg.m11) + Math.abs(devToSvg.m22)) / 2;
		const rawW =
			dc.pen.width <= 0 || (!dc.pen.isGeometric && dc.pen.width <= 1)
				? Math.max(0.5, devScale)
				: dc.pen.width * avgScale;
		const sw = Math.max(0.25, rawW);
		let attrs = ` stroke="${dc.pen.color}" stroke-width="${fmtNum(sw)}"`;
		if (dc.pen.lineCap !== "butt") {
			attrs += ` stroke-linecap="${dc.pen.lineCap}"`;
		}
		if (dc.pen.lineJoin !== "miter") {
			attrs += ` stroke-linejoin="${dc.pen.lineJoin}"`;
		}
		const dashBase = Math.max(1, sw);
		if (dc.pen.style === PS_DASH) {
			attrs += ` stroke-dasharray="${fmtNum(dashBase * 3)} ${fmtNum(dashBase * 1.5)}"`;
		} else if (dc.pen.style === PS_DOT) {
			attrs += ` stroke-dasharray="${fmtNum(dashBase)} ${fmtNum(dashBase)}"`;
		} else if (dc.pen.style === PS_DASHDOT) {
			attrs += ` stroke-dasharray="${fmtNum(dashBase * 3)} ${fmtNum(dashBase)} ${fmtNum(dashBase)} ${fmtNum(dashBase)}"`;
		} else if (dc.pen.style === PS_DASHDOTDOT) {
			attrs += ` stroke-dasharray="${fmtNum(dashBase * 3)} ${fmtNum(dashBase)} ${fmtNum(dashBase)} ${fmtNum(dashBase)} ${fmtNum(dashBase)} ${fmtNum(dashBase)}"`;
		} else if (dc.pen.style === PS_USERSTYLE && dc.pen.dashEntries && dc.pen.dashEntries.length > 0) {
			const scaled = dc.pen.dashEntries
				.map((v) => fmtNum(Math.max(0.5, v * avgScale)))
				.join(" ");
			attrs += ` stroke-dasharray="${scaled}"`;
		}
		return attrs;
	};

	const buildShapePaintAttrs = (
		t: AffineMatrix,
		doFill: boolean,
		doStroke: boolean,
		includeFillRule: boolean
	): string | null => {
		const hasFill = doFill && !dc.brush.isNull;
		const hasStroke = doStroke && !dc.pen.isNull;
		if (!hasFill && !hasStroke) {
			return null;
		}
		let attrs = hasFill ? ` fill="${dc.brush.color}"` : ` fill="none"`;
		if (hasFill && includeFillRule) {
			attrs += getFillRuleAttr();
		}
		if (hasStroke) {
			attrs += buildStrokeAttrs(t);
		}
		return attrs;
	};

	const getOrCreateLinearGradient = (
		vertical: boolean,
		c0: string,
		c1: string
	): string => {
		const dir = vertical ? "v" : "h";
		const key = `${dir}:${c0}:${c1}`;
		const existing = gradientCache.get(key);
		if (existing) {
			return existing;
		}
		const id = `g${nextGradientId++}`;
		const coords = vertical
			? `x1="0%" y1="0%" x2="0%" y2="100%"`
			: `x1="0%" y1="0%" x2="100%" y2="0%"`;
		defs.push(
			`<linearGradient id="${id}" ${coords}>` +
				`<stop offset="0%" stop-color="${c0}"/>` +
				`<stop offset="100%" stop-color="${c1}"/>` +
				`</linearGradient>`
		);
		gradientCache.set(key, id);
		return id;
	};

	const readPoints = (
		recOff: number,
		recSize: number,
		pointsOffset: number,
		count: number,
		is16Bit: boolean
	): Array<[number, number]> => {
		const stride = is16Bit ? 4 : 8;
		const maxAvail = Math.max(0, Math.floor((recSize - pointsOffset) / stride));
		const n = Math.min(count, maxAvail);
		const pts: Array<[number, number]> = [];
		for (let i = 0; i < n; i++) {
			const p = recOff + pointsOffset + i * stride;
			if (is16Bit) {
				pts.push([view.getInt16(p, true), view.getInt16(p + 2, true)]);
			} else {
				pts.push([view.getInt32(p, true), view.getInt32(p + 4, true)]);
			}
		}
		return pts;
	};

	const emitBitmapBlit = (
		xDest: number,
		yDest: number,
		cxDest: number,
		cyDest: number,
		xSrc: number,
		ySrc: number,
		cxSrc: number,
		cySrc: number,
		offBmiSrc: number,
		cbBmiSrc: number,
		offBitsSrc: number,
		cbBitsSrc: number,
		recOff: number,
		recSize: number,
		dibOpts: DibDecodeOptions,
		ropForSolid?: number
	): void => {
		const t = getTotalTransform();
		const isAxisAligned = Math.abs(t.m12) < 1e-6 && Math.abs(t.m21) < 1e-6;

		if (cbBmiSrc === 0 || cbBitsSrc === 0) {
			// Handle solid ROP fills (PATCOPY / WHITENESS / BLACKNESS)
			let fillColor: string | null = null;
			if (ropForSolid === ROP_WHITENESS) {
				fillColor = "#ffffff";
			} else if (ropForSolid === ROP_BLACKNESS) {
				fillColor = "#000000";
			} else if (ropForSolid === ROP_PATCOPY && !dc.brush.isNull) {
				fillColor = dc.brush.color;
			}
			if (fillColor) {
				const [x0, y0] = applyMatrix(t, xDest, yDest);
				const [x1, y1] = applyMatrix(t, xDest + cxDest, yDest + cyDest);
				if (isAxisAligned) {
					const rx = Math.min(x0, x1);
					const ry = Math.min(y0, y1);
					const rw = Math.abs(x1 - x0);
					const rh = Math.abs(y1 - y0);
					if (rw > 0 && rh > 0) {
						emitDrawable(
							`<rect x="${fmtNum(rx)}" y="${fmtNum(ry)}" width="${fmtNum(rw)}" height="${fmtNum(rh)}" fill="${fillColor}"/>`
						);
					}
				} else {
					const [p1x, p1y] = applyMatrix(t, xDest + cxDest, yDest);
					const [p3x, p3y] = applyMatrix(t, xDest, yDest + cyDest);
					emitDrawable(
						`<path d="M${fmtNum(x0)} ${fmtNum(y0)}L${fmtNum(p1x)} ${fmtNum(p1y)}L${fmtNum(x1)} ${fmtNum(y1)}L${fmtNum(p3x)} ${fmtNum(p3y)}Z" fill="${fillColor}"/>`
					);
				}
			}
			return;
		}

		if (
			offBmiSrc < 8 ||
			offBitsSrc < 8 ||
			offBmiSrc + cbBmiSrc > recSize ||
			offBitsSrc + cbBitsSrc > recSize
		) {
			return;
		}

		const bmiBytes = bytes.subarray(recOff + offBmiSrc, recOff + offBmiSrc + cbBmiSrc);
		const bitsBytes = bytes.subarray(recOff + offBitsSrc, recOff + offBitsSrc + cbBitsSrc);
		const decoded = decodeDibToRgba(bmiBytes, bitsBytes, {
			...dibOpts,
			crop: {
				xSrc,
				ySrc,
				cxSrc,
				cySrc,
				bottomUpSrcCoords: dibOpts.crop?.bottomUpSrcCoords,
			},
		});
		if (!decoded) {
			return;
		}

		let mimeType: string;
		let imgBytes: Uint8Array;
		if (decoded.encoded) {
			mimeType = decoded.encoded.mimeType;
			imgBytes = decoded.encoded.bytes;
		} else {
			mimeType = "image/png";
			imgBytes = rgbaToPngBytes(decoded.rgba, decoded.width, decoded.height);
		}
		const href = `data:${mimeType};base64,${uint8ToBase64(imgBytes)}`;

		if (isAxisAligned) {
			const [x0, y0] = applyMatrix(t, xDest, yDest);
			const [x1, y1] = applyMatrix(t, xDest + cxDest, yDest + cyDest);
			const rx = Math.min(x0, x1);
			const ry = Math.min(y0, y1);
			const rw = Math.abs(x1 - x0);
			const rh = Math.abs(y1 - y0);
			if (rw <= 0 || rh <= 0) {
				return;
			}
			const flipX = x1 < x0;
			const flipY = y1 < y0;
			let transformAttr = "";
			if (flipX || flipY) {
				const sx = flipX ? -1 : 1;
				const sy = flipY ? -1 : 1;
				const tx = flipX ? rx * 2 + rw : 0;
				const ty = flipY ? ry * 2 + rh : 0;
				transformAttr = ` transform="translate(${fmtNum(tx)} ${fmtNum(ty)}) scale(${sx} ${sy})"`;
			}
			emitDrawable(
				`<image href="${href}" x="${fmtNum(rx)}" y="${fmtNum(ry)}" width="${fmtNum(rw)}" height="${fmtNum(rh)}" preserveAspectRatio="none"${transformAttr}/>`
			);
		} else {
			const w = Math.abs(cxDest);
			const h = Math.abs(cyDest);
			if (w <= 0 || h <= 0) {
				return;
			}
			const x = cxDest < 0 ? xDest + cxDest : xDest;
			const y = cyDest < 0 ? yDest + cyDest : yDest;
			const mat = `matrix(${fmtNum(t.m11)} ${fmtNum(t.m12)} ${fmtNum(t.m21)} ${fmtNum(t.m22)} ${fmtNum(t.dx)} ${fmtNum(t.dy)})`;
			emitDrawable(
				`<image href="${href}" x="${fmtNum(x)}" y="${fmtNum(y)}" width="${fmtNum(w)}" height="${fmtNum(h)}" preserveAspectRatio="none" transform="${mat}"/>`
			);
		}
	};

	let offset = headerSize;
	while (offset + 8 <= len) {
		const recType = view.getUint32(offset, true);
		const recSize = view.getUint32(offset + 4, true);
		if (recSize < 8 || offset + recSize > len) {
			break;
		}
		if (recType === EMR_EOF) {
			break;
		}

		try {
			switch (recType) {
				case EMR_SETMAPMODE: {
					if (recSize >= 12) {
						const mode = view.getUint32(offset + 8, true);
						dc.mapMode = mode;
						const refDevX = szlDevCx > 0 ? szlDevCx : initExtX;
						const refDevY = szlDevCy > 0 ? szlDevCy : initExtY;
						const refMmX = szlMmCx > 0 ? szlMmCx : refDevX / (96 / 25.4);
						const refMmY = szlMmCy > 0 ? szlMmCy : refDevY / (96 / 25.4);
						if (mode === MM_TEXT) {
							dc.winExtX = initExtX;
							dc.winExtY = initExtY;
							dc.vpExtX = initExtX;
							dc.vpExtY = initExtY;
						} else if (mode === MM_LOMETRIC) {
							dc.winExtX = Math.round(refMmX * 10);
							dc.winExtY = Math.round(refMmY * 10);
							dc.vpExtX = refDevX;
							dc.vpExtY = -refDevY;
						} else if (mode === MM_HIMETRIC) {
							dc.winExtX = Math.round(refMmX * 100);
							dc.winExtY = Math.round(refMmY * 100);
							dc.vpExtX = refDevX;
							dc.vpExtY = -refDevY;
						} else if (mode === MM_LOENGLISH) {
							dc.winExtX = Math.round((refMmX / 25.4) * 100);
							dc.winExtY = Math.round((refMmY / 25.4) * 100);
							dc.vpExtX = refDevX;
							dc.vpExtY = -refDevY;
						} else if (mode === MM_HIENGLISH) {
							dc.winExtX = Math.round((refMmX / 25.4) * 1000);
							dc.winExtY = Math.round((refMmY / 25.4) * 1000);
							dc.vpExtX = refDevX;
							dc.vpExtY = -refDevY;
						} else if (mode === MM_TWIPS) {
							dc.winExtX = Math.round((refMmX / 25.4) * 1440);
							dc.winExtY = Math.round((refMmY / 25.4) * 1440);
							dc.vpExtX = refDevX;
							dc.vpExtY = -refDevY;
						}
					}
					break;
				}

				case EMR_SETWINDOWORGEX: {
					if (recSize >= 16) {
						dc.winOrgX = view.getInt32(offset + 8, true);
						dc.winOrgY = view.getInt32(offset + 12, true);
					}
					break;
				}

				case EMR_SETWINDOWEXTEX: {
					if (
						recSize >= 16 &&
						(dc.mapMode === MM_ISOTROPIC || dc.mapMode === MM_ANISOTROPIC)
					) {
						const cx = view.getInt32(offset + 8, true);
						const cy = view.getInt32(offset + 12, true);
						if (cx !== 0) dc.winExtX = cx;
						if (cy !== 0) dc.winExtY = cy;
					}
					break;
				}

				case EMR_SETVIEWPORTORGEX: {
					if (recSize >= 16) {
						dc.vpOrgX = view.getInt32(offset + 8, true);
						dc.vpOrgY = view.getInt32(offset + 12, true);
					}
					break;
				}

				case EMR_SETVIEWPORTEXTEX: {
					if (
						recSize >= 16 &&
						(dc.mapMode === MM_ISOTROPIC || dc.mapMode === MM_ANISOTROPIC)
					) {
						const cx = view.getInt32(offset + 8, true);
						const cy = view.getInt32(offset + 12, true);
						if (cx !== 0) dc.vpExtX = cx;
						if (cy !== 0) dc.vpExtY = cy;
					}
					break;
				}

				case EMR_SCALEWINDOWEXTEX: {
					if (
						recSize >= 24 &&
						(dc.mapMode === MM_ISOTROPIC || dc.mapMode === MM_ANISOTROPIC)
					) {
						const xNum = view.getInt32(offset + 8, true);
						const xDen = view.getInt32(offset + 12, true);
						const yNum = view.getInt32(offset + 16, true);
						const yDen = view.getInt32(offset + 20, true);
						if (xDen !== 0 && xNum !== 0) dc.winExtX = (dc.winExtX * xNum) / xDen;
						if (yDen !== 0 && yNum !== 0) dc.winExtY = (dc.winExtY * yNum) / yDen;
					}
					break;
				}

				case EMR_SCALEVIEWPORTEXTEX: {
					if (
						recSize >= 24 &&
						(dc.mapMode === MM_ISOTROPIC || dc.mapMode === MM_ANISOTROPIC)
					) {
						const xNum = view.getInt32(offset + 8, true);
						const xDen = view.getInt32(offset + 12, true);
						const yNum = view.getInt32(offset + 16, true);
						const yDen = view.getInt32(offset + 20, true);
						if (xDen !== 0 && xNum !== 0) dc.vpExtX = (dc.vpExtX * xNum) / xDen;
						if (yDen !== 0 && yNum !== 0) dc.vpExtY = (dc.vpExtY * yNum) / yDen;
					}
					break;
				}

				case EMR_SETWORLDTRANSFORM: {
					if (recSize >= 32) {
						dc.world = {
							m11: view.getFloat32(offset + 8, true),
							m12: view.getFloat32(offset + 12, true),
							m21: view.getFloat32(offset + 16, true),
							m22: view.getFloat32(offset + 20, true),
							dx: view.getFloat32(offset + 24, true),
							dy: view.getFloat32(offset + 28, true),
						};
					}
					break;
				}

				case EMR_MODIFYWORLDTRANSFORM: {
					if (recSize >= 36) {
						const xf: AffineMatrix = {
							m11: view.getFloat32(offset + 8, true),
							m12: view.getFloat32(offset + 12, true),
							m21: view.getFloat32(offset + 16, true),
							m22: view.getFloat32(offset + 20, true),
							dx: view.getFloat32(offset + 24, true),
							dy: view.getFloat32(offset + 28, true),
						};
						const mode = view.getUint32(offset + 32, true);
						if (mode === MWT_IDENTITY) {
							dc.world = { ...IDENTITY_MATRIX };
						} else if (mode === MWT_LEFTMULTIPLY) {
							dc.world = multiplyMatrices(xf, dc.world);
						} else if (mode === MWT_RIGHTMULTIPLY) {
							dc.world = multiplyMatrices(dc.world, xf);
						} else if (mode === MWT_SET) {
							dc.world = xf;
						}
					}
					break;
				}

				case EMR_SAVEDC: {
					dcStack.push(cloneDcState(dc));
					break;
				}

				case EMR_RESTOREDC: {
					if (recSize >= 12) {
						const rel = view.getInt32(offset + 8, true);
						const idx = rel < 0 ? dcStack.length + rel : rel - 1;
						if (idx >= 0 && idx < dcStack.length) {
							const restored = dcStack[idx];
							if (restored) {
								dc = restored;
							}
							dcStack.length = idx;
						}
					}
					break;
				}

				case EMR_SETBKMODE: {
					if (recSize >= 12) {
						dc.bkMode = view.getUint32(offset + 8, true);
					}
					break;
				}

				case EMR_SETBKCOLOR: {
					if (recSize >= 12) {
						dc.bkColor = colorRefToHex(view.getUint32(offset + 8, true));
					}
					break;
				}

				case EMR_SETTEXTCOLOR: {
					if (recSize >= 12) {
						dc.textColor = colorRefToHex(view.getUint32(offset + 8, true));
					}
					break;
				}

				case EMR_SETTEXTALIGN: {
					if (recSize >= 12) {
						dc.textAlign = view.getUint32(offset + 8, true);
					}
					break;
				}

				case EMR_SETPOLYFILLMODE: {
					if (recSize >= 12) {
						dc.polyFillMode = view.getUint32(offset + 8, true);
					}
					break;
				}

				case EMR_CREATEPEN: {
					if (recSize >= 28) {
						const handle = view.getUint32(offset + 8, true);
						const rawStyle = view.getUint32(offset + 12, true);
						const style = rawStyle & PS_STYLE_MASK;
						const width = Math.abs(view.getInt32(offset + 16, true));
						const color = colorRefToHex(view.getUint32(offset + 24, true));
						objects.set(handle, {
							kind: "pen",
							isNull: style === PS_NULL,
							color,
							width,
							style,
							isGeometric: width > 1,
							lineCap: "round",
							lineJoin: "round",
						});
					}
					break;
				}

				case EMR_EXTCREATEPEN: {
					if (recSize >= 52) {
						const handle = view.getUint32(offset + 8, true);
						const penStyle = view.getUint32(offset + 28, true);
						const style = penStyle & PS_STYLE_MASK;
						const endCapBits = penStyle & PS_ENDCAP_MASK;
						const joinBits = penStyle & PS_JOIN_MASK;
						const isGeometric = (penStyle & PS_TYPE_MASK) === PS_GEOMETRIC;
						const width = view.getUint32(offset + 32, true);
						const brushStyle = view.getUint32(offset + 36, true);
						const color = colorRefToHex(view.getUint32(offset + 40, true));
						const numEntries = view.getUint32(offset + 48, true);
						let dashEntries: number[] | undefined;
						if (style === PS_USERSTYLE && numEntries > 0 && 52 + numEntries * 4 <= recSize) {
							dashEntries = [];
							for (let i = 0; i < numEntries; i++) {
								dashEntries.push(view.getUint32(offset + 52 + i * 4, true));
							}
						}
						const pen: GdiPen = {
							kind: "pen",
							isNull: style === PS_NULL || brushStyle === BS_NULL,
							color,
							width,
							style,
							isGeometric,
							lineCap:
								endCapBits === PS_ENDCAP_SQUARE
									? "square"
									: endCapBits === PS_ENDCAP_FLAT
										? "butt"
										: "round",
							lineJoin:
								joinBits === PS_JOIN_BEVEL
									? "bevel"
									: joinBits === PS_JOIN_MITER
										? "miter"
										: "round",
						};
						if (dashEntries) {
							pen.dashEntries = dashEntries;
						}
						objects.set(handle, pen);
					}
					break;
				}

				case EMR_CREATEBRUSHINDIRECT: {
					if (recSize >= 24) {
						const handle = view.getUint32(offset + 8, true);
						const style = view.getUint32(offset + 12, true);
						const color = colorRefToHex(view.getUint32(offset + 16, true));
						objects.set(handle, {
							kind: "brush",
							isNull: style === BS_NULL,
							color,
						});
					}
					break;
				}

				case EMR_CREATEMONOBRUSH:
				case EMR_CREATEDIBPATTERNBRUSHPT: {
					if (recSize >= 12) {
						const handle = view.getUint32(offset + 8, true);
						objects.set(handle, STOCK_NULL_BRUSH);
					}
					break;
				}

				case EMR_EXTCREATEFONTINDIRECTW: {
					if (recSize >= 104) {
						const handle = view.getUint32(offset + 8, true);
						const lfHeight = view.getInt32(offset + 12, true);
						const lfEscapement = view.getInt32(offset + 20, true);
						const lfWeight = view.getInt32(offset + 28, true);
						const lfItalic = (bytes[offset + 32] ?? 0) !== 0;
						const lfUnderline = (bytes[offset + 33] ?? 0) !== 0;
						const lfStrikeOut = (bytes[offset + 34] ?? 0) !== 0;
						const rawFace = decodeUtf16LeNullTerminated(bytes, offset + 40, 32).trim();
						objects.set(handle, {
							kind: "font",
							faceName: rawFace || "sans-serif",
							height: lfHeight !== 0 ? Math.abs(lfHeight) : 12,
							escapement: lfEscapement,
							weight: lfWeight,
							italic: lfItalic,
							underline: lfUnderline,
							strikeOut: lfStrikeOut,
						});
					}
					break;
				}

				case EMR_SELECTOBJECT: {
					if (recSize >= 12) {
						const handle = view.getUint32(offset + 8, true);
						const obj =
							(handle & 0x80000000) !== 0
								? getStockObject(handle)
								: (objects.get(handle) ?? null);
						if (obj) {
							if (obj.kind === "pen") {
								dc.pen = obj;
							} else if (obj.kind === "brush") {
								dc.brush = obj;
							} else if (obj.kind === "font") {
								dc.font = obj;
							}
						}
					}
					break;
				}

				case EMR_DELETEOBJECT: {
					if (recSize >= 12) {
						objects.delete(view.getUint32(offset + 8, true));
					}
					break;
				}

				case EMR_BEGINPATH: {
					inPath = true;
					finishedPathD = null;
					finishedPathHasArea = false;
					resetPathTracker();
					break;
				}

				case EMR_ENDPATH: {
					inPath = false;
					finishedPathD = pathCmds.length > 0 ? pathCmds.join("") : null;
					finishedPathHasArea =
						Number.isFinite(pathMinX) &&
						Number.isFinite(pathMinY) &&
						pathMaxX - pathMinX > 0.01 &&
						pathMaxY - pathMinY > 0.01;
					break;
				}

				case EMR_ABORTPATH: {
					inPath = false;
					finishedPathD = null;
					finishedPathHasArea = false;
					resetPathTracker();
					break;
				}

				case EMR_CLOSEFIGURE: {
					if (inPath && pathCmds.length > 0) {
						pathCmds.push("Z");
						pathHasOpenSubpath = false;
					}
					break;
				}

				case EMR_FILLPATH:
				case EMR_STROKEPATH:
				case EMR_STROKEANDFILLPATH: {
					if (finishedPathD) {
						const t = getTotalTransform();
						const doFill =
							recType === EMR_FILLPATH || recType === EMR_STROKEANDFILLPATH;
						const doStroke =
							recType === EMR_STROKEPATH || recType === EMR_STROKEANDFILLPATH;
						const paint = buildShapePaintAttrs(t, doFill, doStroke, doFill);
						if (paint) {
							emitDrawable(`<path d="${finishedPathD}"${paint}/>`);
						}
					}
					finishedPathD = null;
					finishedPathHasArea = false;
					break;
				}

				case EMR_SELECTCLIPPATH: {
					if (recSize >= 12) {
						const mode = view.getUint32(offset + 8, true);
						const d = finishedPathD;
						const hasArea = finishedPathHasArea;
						finishedPathD = null;
						finishedPathHasArea = false;

						if (d && hasArea && (mode === RGN_COPY || mode === RGN_AND)) {
							const cid = `c${nextClipId++}`;
							const clipRule = dc.polyFillMode === 2 ? "nonzero" : "evenodd";
							defs.push(
								`<clipPath id="${cid}"><path d="${d}" clip-rule="${clipRule}"/></clipPath>`
							);
							if (mode === RGN_COPY) {
								dc.clipIds = [cid];
							} else {
								dc.clipIds = [...dc.clipIds, cid];
							}
						} else if (mode === RGN_COPY && !d) {
							dc.clipIds = [];
						}
					}
					break;
				}

				case EMR_EXTSELECTCLIPRGN: {
					if (recSize >= 16) {
						const cbRgnData = view.getUint32(offset + 8, true);
						const mode = view.getUint32(offset + 12, true);
						if (mode === RGN_COPY && cbRgnData === 0) {
							dc.clipIds = [];
						} else if (
							(mode === RGN_COPY || mode === RGN_AND) &&
							cbRgnData >= 32 &&
							16 + 32 <= recSize
						) {
							const rgnOff = offset + 16;
							const nCount = view.getUint32(rgnOff + 8, true);
							const rects: string[] = [];

							if (nCount > 0) {
								const maxRects = Math.min(
									nCount,
									Math.floor((recSize - (16 + 32)) / 16)
								);
								for (let i = 0; i < maxRects; i++) {
									const ro = rgnOff + 32 + i * 16;
									const rl = view.getInt32(ro, true);
									const rt = view.getInt32(ro + 4, true);
									const rr = view.getInt32(ro + 8, true);
									const rb = view.getInt32(ro + 12, true);
									// RGNDATA rects are in device units -> transform by devToSvg only.
									const [sx0, sy0] = applyMatrix(devToSvg, rl, rt);
									const [sx1, sy1] = applyMatrix(devToSvg, rr, rb);
									const x = Math.min(sx0, sx1);
									const y = Math.min(sy0, sy1);
									const w = Math.abs(sx1 - sx0);
									const h = Math.abs(sy1 - sy0);
									if (w > 0.01 && h > 0.01) {
										rects.push(
											`<rect x="${fmtNum(x)}" y="${fmtNum(y)}" width="${fmtNum(w)}" height="${fmtNum(h)}"/>`
										);
									}
								}
							} else {
								const bl = view.getInt32(rgnOff + 16, true);
								const bt = view.getInt32(rgnOff + 20, true);
								const br = view.getInt32(rgnOff + 24, true);
								const bb = view.getInt32(rgnOff + 28, true);
								const [sx0, sy0] = applyMatrix(devToSvg, bl, bt);
								const [sx1, sy1] = applyMatrix(devToSvg, br, bb);
								const x = Math.min(sx0, sx1);
								const y = Math.min(sy0, sy1);
								const w = Math.abs(sx1 - sx0);
								const h = Math.abs(sy1 - sy0);
								if (w > 0.01 && h > 0.01) {
									rects.push(
										`<rect x="${fmtNum(x)}" y="${fmtNum(y)}" width="${fmtNum(w)}" height="${fmtNum(h)}"/>`
									);
								}
							}

							if (rects.length > 0) {
								const cid = `c${nextClipId++}`;
								defs.push(`<clipPath id="${cid}">${rects.join("")}</clipPath>`);
								if (mode === RGN_COPY) {
									dc.clipIds = [cid];
								} else {
									dc.clipIds = [...dc.clipIds, cid];
								}
							} else if (mode === RGN_COPY) {
								dc.clipIds = [];
							}
						}
					}
					break;
				}

				case EMR_INTERSECTCLIPRECT: {
					if (recSize >= 24) {
						const l = view.getInt32(offset + 8, true);
						const top = view.getInt32(offset + 12, true);
						const r = view.getInt32(offset + 16, true);
						const b = view.getInt32(offset + 20, true);
						const t = getTotalTransform();
						const [x0, y0] = applyMatrix(t, l, top);
						const [x1, y1] = applyMatrix(t, r, top);
						const [x2, y2] = applyMatrix(t, r, b);
						const [x3, y3] = applyMatrix(t, l, b);
						const minX = Math.min(x0, x1, x2, x3);
						const maxX = Math.max(x0, x1, x2, x3);
						const minY = Math.min(y0, y1, y2, y3);
						const maxY = Math.max(y0, y1, y2, y3);
						if (maxX - minX > 0.01 && maxY - minY > 0.01) {
							const cid = `c${nextClipId++}`;
							defs.push(
								`<clipPath id="${cid}"><path d="M${fmtNum(x0)} ${fmtNum(y0)}L${fmtNum(x1)} ${fmtNum(y1)}L${fmtNum(x2)} ${fmtNum(y2)}L${fmtNum(x3)} ${fmtNum(y3)}Z"/></clipPath>`
							);
							dc.clipIds = [...dc.clipIds, cid];
						}
					}
					break;
				}

				case EMR_MOVETOEX: {
					if (recSize >= 16) {
						const x = view.getInt32(offset + 8, true);
						const y = view.getInt32(offset + 12, true);
						dc.curX = x;
						dc.curY = y;
						if (inPath) {
							const t = getTotalTransform();
							const [sx, sy] = applyMatrix(t, x, y);
							recordPathPt(sx, sy);
							pathCmds.push(`M${fmtNum(sx)} ${fmtNum(sy)}`);
							pathHasOpenSubpath = true;
						}
					}
					break;
				}

				case EMR_LINETO: {
					if (recSize >= 16) {
						const x = view.getInt32(offset + 8, true);
						const y = view.getInt32(offset + 12, true);
						const t = getTotalTransform();
						const [sx0, sy0] = applyMatrix(t, dc.curX, dc.curY);
						const [sx1, sy1] = applyMatrix(t, x, y);
						if (inPath) {
							if (!pathHasOpenSubpath) {
								recordPathPt(sx0, sy0);
								pathCmds.push(`M${fmtNum(sx0)} ${fmtNum(sy0)}`);
								pathHasOpenSubpath = true;
							}
							recordPathPt(sx1, sy1);
							pathCmds.push(`L${fmtNum(sx1)} ${fmtNum(sy1)}`);
						} else {
							const paint = buildShapePaintAttrs(t, false, true, false);
							if (paint) {
								emitDrawable(
									`<path d="M${fmtNum(sx0)} ${fmtNum(sy0)}L${fmtNum(sx1)} ${fmtNum(sy1)}"${paint}/>`
								);
							}
						}
						dc.curX = x;
						dc.curY = y;
					}
					break;
				}

				case EMR_POLYLINETO:
				case EMR_POLYLINETO16: {
					if (recSize >= 28) {
						const count = view.getUint32(offset + 24, true);
						const pts = readPoints(offset, recSize, 28, count, recType === EMR_POLYLINETO16);
						if (pts.length > 0) {
							const t = getTotalTransform();
							const [sx0, sy0] = applyMatrix(t, dc.curX, dc.curY);
							if (inPath) {
								if (!pathHasOpenSubpath) {
									recordPathPt(sx0, sy0);
									pathCmds.push(`M${fmtNum(sx0)} ${fmtNum(sy0)}`);
									pathHasOpenSubpath = true;
								}
								for (const [px, py] of pts) {
									const [sx, sy] = applyMatrix(t, px, py);
									recordPathPt(sx, sy);
									pathCmds.push(`L${fmtNum(sx)} ${fmtNum(sy)}`);
								}
							} else {
								const paint = buildShapePaintAttrs(t, false, true, false);
								if (paint) {
									const segs = [`M${fmtNum(sx0)} ${fmtNum(sy0)}`];
									for (const [px, py] of pts) {
										const [sx, sy] = applyMatrix(t, px, py);
										segs.push(`L${fmtNum(sx)} ${fmtNum(sy)}`);
									}
									emitDrawable(`<path d="${segs.join("")}"${paint}/>`);
								}
							}
							const last = pts[pts.length - 1];
							if (last) {
								dc.curX = last[0];
								dc.curY = last[1];
							}
						}
					}
					break;
				}

				case EMR_POLYBEZIERTO:
				case EMR_POLYBEZIERTO16: {
					if (recSize >= 28) {
						const count = view.getUint32(offset + 24, true);
						const pts = readPoints(
							offset,
							recSize,
							28,
							count,
							recType === EMR_POLYBEZIERTO16
						);
						if (pts.length >= 3) {
							const t = getTotalTransform();
							const [sx0, sy0] = applyMatrix(t, dc.curX, dc.curY);
							const segs: string[] = [];
							if (inPath) {
								if (!pathHasOpenSubpath) {
									recordPathPt(sx0, sy0);
									pathCmds.push(`M${fmtNum(sx0)} ${fmtNum(sy0)}`);
									pathHasOpenSubpath = true;
								}
								for (let i = 0; i + 2 < pts.length; i += 3) {
									const p1 = pts[i];
									const p2 = pts[i + 1];
									const p3 = pts[i + 2];
									if (!p1 || !p2 || !p3) continue;
									const [x1, y1] = applyMatrix(t, p1[0], p1[1]);
									const [x2, y2] = applyMatrix(t, p2[0], p2[1]);
									const [x3, y3] = applyMatrix(t, p3[0], p3[1]);
									recordPathPt(x1, y1);
									recordPathPt(x2, y2);
									recordPathPt(x3, y3);
									pathCmds.push(
										`C${fmtNum(x1)} ${fmtNum(y1)} ${fmtNum(x2)} ${fmtNum(y2)} ${fmtNum(x3)} ${fmtNum(y3)}`
									);
								}
							} else {
								const paint = buildShapePaintAttrs(t, false, true, false);
								if (paint) {
									segs.push(`M${fmtNum(sx0)} ${fmtNum(sy0)}`);
									for (let i = 0; i + 2 < pts.length; i += 3) {
										const p1 = pts[i];
										const p2 = pts[i + 1];
										const p3 = pts[i + 2];
										if (!p1 || !p2 || !p3) continue;
										const [x1, y1] = applyMatrix(t, p1[0], p1[1]);
										const [x2, y2] = applyMatrix(t, p2[0], p2[1]);
										const [x3, y3] = applyMatrix(t, p3[0], p3[1]);
										segs.push(
											`C${fmtNum(x1)} ${fmtNum(y1)} ${fmtNum(x2)} ${fmtNum(y2)} ${fmtNum(x3)} ${fmtNum(y3)}`
										);
									}
									emitDrawable(`<path d="${segs.join("")}"${paint}/>`);
								}
							}
							const lastIdx = Math.floor(pts.length / 3) * 3 - 1;
							const last = pts[lastIdx];
							if (last) {
								dc.curX = last[0];
								dc.curY = last[1];
							}
						}
					}
					break;
				}

				case EMR_POLYBEZIER:
				case EMR_POLYBEZIER16: {
					if (recSize >= 28) {
						const count = view.getUint32(offset + 24, true);
						const pts = readPoints(offset, recSize, 28, count, recType === EMR_POLYBEZIER16);
						if (pts.length >= 4) {
							const t = getTotalTransform();
							const p0 = pts[0];
							if (!p0) break;
							const [sx0, sy0] = applyMatrix(t, p0[0], p0[1]);
							const segs = [`M${fmtNum(sx0)} ${fmtNum(sy0)}`];
							if (inPath) {
								recordPathPt(sx0, sy0);
							}
							for (let i = 1; i + 2 < pts.length; i += 3) {
								const p1 = pts[i];
								const p2 = pts[i + 1];
								const p3 = pts[i + 2];
								if (!p1 || !p2 || !p3) continue;
								const [x1, y1] = applyMatrix(t, p1[0], p1[1]);
								const [x2, y2] = applyMatrix(t, p2[0], p2[1]);
								const [x3, y3] = applyMatrix(t, p3[0], p3[1]);
								if (inPath) {
									recordPathPt(x1, y1);
									recordPathPt(x2, y2);
									recordPathPt(x3, y3);
								}
								segs.push(
									`C${fmtNum(x1)} ${fmtNum(y1)} ${fmtNum(x2)} ${fmtNum(y2)} ${fmtNum(x3)} ${fmtNum(y3)}`
								);
							}
							if (inPath) {
								pathCmds.push(segs.join(""));
								pathHasOpenSubpath = true;
							} else {
								const paint = buildShapePaintAttrs(t, false, true, false);
								if (paint) {
									emitDrawable(`<path d="${segs.join("")}"${paint}/>`);
								}
							}
						}
					}
					break;
				}

				case EMR_POLYGON:
				case EMR_POLYGON16:
				case EMR_POLYLINE:
				case EMR_POLYLINE16: {
					if (recSize >= 28) {
						const isPoly = recType === EMR_POLYGON || recType === EMR_POLYGON16;
						const is16 = recType === EMR_POLYGON16 || recType === EMR_POLYLINE16;
						const count = view.getUint32(offset + 24, true);
						const pts = readPoints(offset, recSize, 28, count, is16);
						if (pts.length >= 2) {
							const t = getTotalTransform();
							const segs: string[] = [];
							for (let i = 0; i < pts.length; i++) {
								const pt = pts[i];
								if (!pt) continue;
								const [sx, sy] = applyMatrix(t, pt[0], pt[1]);
								if (inPath) {
									recordPathPt(sx, sy);
								}
								segs.push(`${i === 0 ? "M" : "L"}${fmtNum(sx)} ${fmtNum(sy)}`);
							}
							if (isPoly) {
								segs.push("Z");
							}
							if (inPath) {
								pathCmds.push(segs.join(""));
								pathHasOpenSubpath = !isPoly;
							} else {
								const paint = buildShapePaintAttrs(t, isPoly, true, isPoly);
								if (paint) {
									emitDrawable(`<path d="${segs.join("")}"${paint}/>`);
								}
							}
						}
					}
					break;
				}

				case EMR_POLYPOLYGON:
				case EMR_POLYPOLYGON16:
				case EMR_POLYPOLYLINE:
				case EMR_POLYPOLYLINE16: {
					if (recSize >= 32) {
						const isPoly = recType === EMR_POLYPOLYGON || recType === EMR_POLYPOLYGON16;
						const is16 = recType === EMR_POLYPOLYGON16 || recType === EMR_POLYPOLYLINE16;
						const nPolys = view.getUint32(offset + 24, true);
						const totalPts = view.getUint32(offset + 28, true);
						const countsEnd = 32 + nPolys * 4;
						if (nPolys > 0 && countsEnd <= recSize) {
							const counts: number[] = [];
							for (let i = 0; i < nPolys; i++) {
								counts.push(view.getUint32(offset + 32 + i * 4, true));
							}
							const pts = readPoints(offset, recSize, countsEnd, totalPts, is16);
							const t = getTotalTransform();
							const segs: string[] = [];
							let pIdx = 0;
							for (const c of counts) {
								if (pIdx + c > pts.length) {
									break;
								}
								for (let j = 0; j < c; j++) {
									const pt = pts[pIdx + j];
									if (!pt) continue;
									const [sx, sy] = applyMatrix(t, pt[0], pt[1]);
									if (inPath) {
										recordPathPt(sx, sy);
									}
									segs.push(`${j === 0 ? "M" : "L"}${fmtNum(sx)} ${fmtNum(sy)}`);
								}
								if (isPoly && c > 0) {
									segs.push("Z");
								}
								pIdx += c;
							}
							if (segs.length > 0) {
								if (inPath) {
									pathCmds.push(segs.join(""));
									pathHasOpenSubpath = !isPoly;
								} else {
									const paint = buildShapePaintAttrs(t, isPoly, true, isPoly);
									if (paint) {
										emitDrawable(`<path d="${segs.join("")}"${paint}/>`);
									}
								}
							}
						}
					}
					break;
				}

				case EMR_RECTANGLE: {
					if (recSize >= 24) {
						const l = view.getInt32(offset + 8, true);
						const top = view.getInt32(offset + 12, true);
						const r = view.getInt32(offset + 16, true);
						const b = view.getInt32(offset + 20, true);
						const t = getTotalTransform();
						const [x0, y0] = applyMatrix(t, l, top);
						const [x1, y1] = applyMatrix(t, r, top);
						const [x2, y2] = applyMatrix(t, r, b);
						const [x3, y3] = applyMatrix(t, l, b);
						if (inPath) {
							recordPathPt(x0, y0);
							recordPathPt(x1, y1);
							recordPathPt(x2, y2);
							recordPathPt(x3, y3);
							pathCmds.push(
								`M${fmtNum(x0)} ${fmtNum(y0)}L${fmtNum(x1)} ${fmtNum(y1)}L${fmtNum(x2)} ${fmtNum(y2)}L${fmtNum(x3)} ${fmtNum(y3)}Z`
							);
							pathHasOpenSubpath = false;
						} else {
							const paint = buildShapePaintAttrs(t, true, true, false);
							if (paint) {
								const isAxisAligned =
									Math.abs(t.m12) < 1e-6 && Math.abs(t.m21) < 1e-6;
								if (isAxisAligned) {
									const rx = Math.min(x0, x2);
									const ry = Math.min(y0, y2);
									const rw = Math.abs(x2 - x0);
									const rh = Math.abs(y2 - y0);
									emitDrawable(
										`<rect x="${fmtNum(rx)}" y="${fmtNum(ry)}" width="${fmtNum(rw)}" height="${fmtNum(rh)}"${paint}/>`
									);
								} else {
									emitDrawable(
										`<path d="M${fmtNum(x0)} ${fmtNum(y0)}L${fmtNum(x1)} ${fmtNum(y1)}L${fmtNum(x2)} ${fmtNum(y2)}L${fmtNum(x3)} ${fmtNum(y3)}Z"${paint}/>`
									);
								}
							}
						}
					}
					break;
				}

				case EMR_ROUNDRECT: {
					if (recSize >= 32) {
						const l = view.getInt32(offset + 8, true);
						const top = view.getInt32(offset + 12, true);
						const r = view.getInt32(offset + 16, true);
						const b = view.getInt32(offset + 20, true);
						const cw = Math.abs(view.getInt32(offset + 24, true)) / 2;
						const ch = Math.abs(view.getInt32(offset + 28, true)) / 2;
						const t = getTotalTransform();
						const [x0, y0] = applyMatrix(t, l, top);
						const [x2, y2] = applyMatrix(t, r, b);
						const rx = Math.min(x0, x2);
						const ry = Math.min(y0, y2);
						const rw = Math.abs(x2 - x0);
						const rh = Math.abs(y2 - y0);
						const crx = Math.min(rw / 2, cw * Math.hypot(t.m11, t.m12));
						const cry = Math.min(rh / 2, ch * Math.hypot(t.m21, t.m22));
						if (inPath) {
							recordPathPt(rx, ry);
							recordPathPt(rx + rw, ry + rh);
							const k = 0.55228475;
							const kx = crx * k;
							const ky = cry * k;
							pathCmds.push(
								`M${fmtNum(rx + crx)} ${fmtNum(ry)}` +
									`L${fmtNum(rx + rw - crx)} ${fmtNum(ry)}` +
									`C${fmtNum(rx + rw - crx + kx)} ${fmtNum(ry)} ${fmtNum(rx + rw)} ${fmtNum(ry + cry - ky)} ${fmtNum(rx + rw)} ${fmtNum(ry + cry)}` +
									`L${fmtNum(rx + rw)} ${fmtNum(ry + rh - cry)}` +
									`C${fmtNum(rx + rw)} ${fmtNum(ry + rh - cry + ky)} ${fmtNum(rx + rw - crx + kx)} ${fmtNum(ry + rh)} ${fmtNum(rx + rw - crx)} ${fmtNum(ry + rh)}` +
									`L${fmtNum(rx + crx)} ${fmtNum(ry + rh)}` +
									`C${fmtNum(rx + crx - kx)} ${fmtNum(ry + rh)} ${fmtNum(rx)} ${fmtNum(ry + rh - cry + ky)} ${fmtNum(rx)} ${fmtNum(ry + rh - cry)}` +
									`L${fmtNum(rx)} ${fmtNum(ry + cry)}` +
									`C${fmtNum(rx)} ${fmtNum(ry + cry - ky)} ${fmtNum(rx + crx - kx)} ${fmtNum(ry)} ${fmtNum(rx + crx)} ${fmtNum(ry)}Z`
							);
							pathHasOpenSubpath = false;
						} else {
							const paint = buildShapePaintAttrs(t, true, true, false);
							if (paint) {
								emitDrawable(
									`<rect x="${fmtNum(rx)}" y="${fmtNum(ry)}" width="${fmtNum(rw)}" height="${fmtNum(rh)}" rx="${fmtNum(crx)}" ry="${fmtNum(cry)}"${paint}/>`
								);
							}
						}
					}
					break;
				}

				case EMR_ELLIPSE: {
					if (recSize >= 24) {
						const l = view.getInt32(offset + 8, true);
						const top = view.getInt32(offset + 12, true);
						const r = view.getInt32(offset + 16, true);
						const b = view.getInt32(offset + 20, true);
						const t = getTotalTransform();
						const cxL = (l + r) / 2;
						const cyL = (top + b) / 2;
						const rxL = Math.abs(r - l) / 2;
						const ryL = Math.abs(b - top) / 2;
						const [cx, cy] = applyMatrix(t, cxL, cyL);
						const erx = Math.hypot(rxL * t.m11, ryL * t.m21);
						const ery = Math.hypot(rxL * t.m12, ryL * t.m22);
						if (inPath || t.m12 !== 0 || t.m21 !== 0) {
							const k = 0.55228475;
							const point = (x: number, y: number): string => {
								const [sx, sy] = applyMatrix(t, cxL + x * rxL, cyL + y * ryL);
								return `${fmtNum(sx)} ${fmtNum(sy)}`;
							};
							const d = `M${point(1, 0)}` +
								`C${point(1, k)} ${point(k, 1)} ${point(0, 1)}` +
								`C${point(-k, 1)} ${point(-1, k)} ${point(-1, 0)}` +
								`C${point(-1, -k)} ${point(-k, -1)} ${point(0, -1)}` +
								`C${point(k, -1)} ${point(1, -k)} ${point(1, 0)}Z`;
							if (inPath) {
								recordPathPt(cx - erx, cy - ery);
								recordPathPt(cx + erx, cy + ery);
								pathCmds.push(d);
								pathHasOpenSubpath = false;
							} else {
								const paint = buildShapePaintAttrs(t, true, true, false);
								if (paint && rxL > 0 && ryL > 0) {
									emitDrawable(`<path d="${d}"${paint}/>`);
								}
							}
						} else {
							const paint = buildShapePaintAttrs(t, true, true, false);
							if (paint && erx > 0 && ery > 0) {
								emitDrawable(
									`<ellipse cx="${fmtNum(cx)}" cy="${fmtNum(cy)}" rx="${fmtNum(erx)}" ry="${fmtNum(ery)}"${paint}/>`
								);
							}
						}
					}
					break;
				}

				case EMR_EXTTEXTOUTW:
				case EMR_EXTTEXTOUTA: {
					if (recSize >= 56 && !inPath) {
						const refX =
							(dc.textAlign & 1) !== 0 ? dc.curX : view.getInt32(offset + 36, true);
						const refY =
							(dc.textAlign & 1) !== 0 ? dc.curY : view.getInt32(offset + 40, true);
						const nChars = view.getUint32(offset + 44, true);
						const offString = view.getUint32(offset + 48, true);
						const fOptions = view.getUint32(offset + 52, true);
						const t = getTotalTransform();

						// Optional opaque background box (ETO_OPAQUE)
						if (
							(fOptions & ETO_OPAQUE) !== 0 &&
							(fOptions & ETO_NO_RECT) === 0 &&
							recSize >= 72
						) {
							const rl = view.getInt32(offset + 56, true);
							const rt = view.getInt32(offset + 60, true);
							const rr = view.getInt32(offset + 64, true);
							const rb = view.getInt32(offset + 68, true);
							if (rr > rl && rb > rt) {
								const [bx0, by0] = applyMatrix(t, rl, rt);
								const [bx1, by1] = applyMatrix(t, rr, rb);
								const bx = Math.min(bx0, bx1);
								const by = Math.min(by0, by1);
								const bw = Math.abs(bx1 - bx0);
								const bh = Math.abs(by1 - by0);
								if (bw > 0 && bh > 0) {
									emitDrawable(
										`<rect x="${fmtNum(bx)}" y="${fmtNum(by)}" width="${fmtNum(bw)}" height="${fmtNum(bh)}" fill="${dc.bkColor}"/>`
									);
								}
							}
						}

						if ((fOptions & ETO_GLYPH_INDEX) === 0 && nChars > 0 && offString >= 56) {
							let rawText = "";
							if (recType === EMR_EXTTEXTOUTW) {
								const byteLen = nChars * 2;
								if (offString + byteLen <= recSize) {
									rawText = decodeUtf16LeNullTerminated(
										bytes,
										offset + offString,
										nChars
									);
								}
							} else {
								if (offString + nChars <= recSize) {
									const slice = bytes.subarray(
										offset + offString,
										offset + offString + nChars
									);
									rawText = decodeAnsiBytes(slice).replace(/\0.*$/, "");
								}
							}

							const cleanText = stripIllegalXmlControlChars(rawText);
							if (cleanText.length > 0) {
								const [sx, sy] = applyMatrix(t, refX, refY);
								const scaleX = Math.hypot(t.m11, t.m12);
								const scaleY = Math.hypot(t.m21, t.m22);
								const fontSize = Math.max(
									1,
									dc.font.height * (scaleY > 0 ? scaleY : scaleX || 1)
								);

								const hAlign = dc.textAlign & 0x06;
								const vAlign = dc.textAlign & 0x18;
								const anchorAttr =
									hAlign === 2
										? ` text-anchor="end"`
										: hAlign === 6
											? ` text-anchor="middle"`
											: "";
								const baselineAttr =
									vAlign === 24
										? ` dominant-baseline="alphabetic"`
										: vAlign === 8
											? ` dominant-baseline="text-after-edge"`
											: ` dominant-baseline="text-before-edge"`;

								const weightAttr =
									dc.font.weight >= 700 ? ` font-weight="700"` : "";
								const styleAttr = dc.font.italic ? ` font-style="italic"` : "";
								let decoAttr = "";
								if (dc.font.underline && dc.font.strikeOut) {
									decoAttr = ` text-decoration="underline line-through"`;
								} else if (dc.font.underline) {
									decoAttr = ` text-decoration="underline"`;
								} else if (dc.font.strikeOut) {
									decoAttr = ` text-decoration="line-through"`;
								}

								const worldRotDeg =
									Math.abs(t.m12) > 1e-6 || Math.abs(t.m21) > 1e-6
										? (Math.atan2(t.m12, t.m11) * 180) / Math.PI
										: 0;
								const escDeg = -(dc.font.escapement / 10);
								const totalRot = worldRotDeg + escDeg;
								const transformParts: string[] = [];
								if (Math.abs(totalRot) > 0.05) {
									transformParts.push(
										`rotate(${fmtNum(totalRot)} ${fmtNum(sx)} ${fmtNum(sy)})`
									);
								}
								if (scaleY > 0 && Math.abs(scaleX / scaleY - 1) > 0.05) {
									const ratio = scaleX / scaleY;
									transformParts.push(
										`translate(${fmtNum(sx)} ${fmtNum(sy)}) scale(${fmtNum(ratio)} 1) translate(${fmtNum(-sx)} ${fmtNum(-sy)})`
									);
								}
								const transformAttr =
									transformParts.length > 0
										? ` transform="${transformParts.join(" ")}"`
										: "";

								const family = escapeXmlAttr(dc.font.faceName);
								emitDrawable(
									`<text x="${fmtNum(sx)}" y="${fmtNum(sy)}" fill="${dc.textColor}" font-family="${family}" font-size="${fmtNum(fontSize)}"${weightAttr}${styleAttr}${decoAttr}${anchorAttr}${baselineAttr}${transformAttr}>${escapeXmlText(cleanText)}</text>`
								);
							}
						}
					}
					break;
				}

				case EMR_GRADIENTFILL: {
					if (recSize >= 36) {
						const nVer = view.getUint32(offset + 24, true);
						const nTri = view.getUint32(offset + 28, true);
						const ulMode = view.getUint32(offset + 32, true);
						const meshOff = 36 + nVer * 16;
						const meshItemSize = ulMode === GRADIENT_FILL_TRIANGLE ? 12 : 8;
						if (
							nVer > 0 &&
							nTri > 0 &&
							meshOff + nTri * meshItemSize <= recSize
						) {
							const t = getTotalTransform();
							const vx = new Float64Array(nVer);
							const vy = new Float64Array(nVer);
							const vr = new Uint8Array(nVer);
							const vg = new Uint8Array(nVer);
							const vb = new Uint8Array(nVer);

							for (let i = 0; i < nVer; i++) {
								const vo = offset + 36 + i * 16;
								const lx = view.getInt32(vo, true);
								const ly = view.getInt32(vo + 4, true);
								const [sx, sy] = applyMatrix(t, lx, ly);
								vx[i] = sx;
								vy[i] = sy;
								vr[i] = view.getUint16(vo + 8, true) >>> 8;
								vg[i] = view.getUint16(vo + 10, true) >>> 8;
								vb[i] = view.getUint16(vo + 12, true) >>> 8;
							}

							if (ulMode === GRADIENT_FILL_RECT_H || ulMode === GRADIENT_FILL_RECT_V) {
								const isVert = ulMode === GRADIENT_FILL_RECT_V;
								for (let i = 0; i < nTri; i++) {
									const mo = offset + meshOff + i * 8;
									const i0 = view.getUint32(mo, true);
									const i1 = view.getUint32(mo + 4, true);
									if (i0 >= nVer || i1 >= nVer) {
										continue;
									}
									const sx0 = vx[i0] ?? 0;
									const sy0 = vy[i0] ?? 0;
									const sx1 = vx[i1] ?? 0;
									const sy1 = vy[i1] ?? 0;
									const x = Math.min(sx0, sx1);
									const y = Math.min(sy0, sy1);
									const w = Math.abs(sx1 - sx0);
									const h = Math.abs(sy1 - sy0);
									if (w <= 0 || h <= 0) {
										continue;
									}
									const hex0 = rgbToHex(vr[i0] ?? 0, vg[i0] ?? 0, vb[i0] ?? 0);
									const hex1 = rgbToHex(vr[i1] ?? 0, vg[i1] ?? 0, vb[i1] ?? 0);
									if (hex0 === hex1) {
										emitDrawable(
											`<rect x="${fmtNum(x)}" y="${fmtNum(y)}" width="${fmtNum(w)}" height="${fmtNum(h)}" fill="${hex0}"/>`
										);
									} else {
										const reversed = isVert ? sy0 > sy1 : sx0 > sx1;
										const gid = getOrCreateLinearGradient(
											isVert,
											reversed ? hex1 : hex0,
											reversed ? hex0 : hex1
										);
										emitDrawable(
											`<rect x="${fmtNum(x)}" y="${fmtNum(y)}" width="${fmtNum(w)}" height="${fmtNum(h)}" fill="url(#${gid})"/>`
										);
									}
								}
							} else if (ulMode === GRADIENT_FILL_TRIANGLE) {
								for (let i = 0; i < nTri; i++) {
									const mo = offset + meshOff + i * 12;
									const i0 = view.getUint32(mo, true);
									const i1 = view.getUint32(mo + 4, true);
									const i2 = view.getUint32(mo + 8, true);
									if (i0 >= nVer || i1 >= nVer || i2 >= nVer) {
										continue;
									}
									const avgR = Math.round(
										((vr[i0] ?? 0) + (vr[i1] ?? 0) + (vr[i2] ?? 0)) / 3
									);
									const avgG = Math.round(
										((vg[i0] ?? 0) + (vg[i1] ?? 0) + (vg[i2] ?? 0)) / 3
									);
									const avgB = Math.round(
										((vb[i0] ?? 0) + (vb[i1] ?? 0) + (vb[i2] ?? 0)) / 3
									);
									const fill = rgbToHex(avgR, avgG, avgB);
									const ptsStr = `${fmtNum(vx[i0] ?? 0)},${fmtNum(vy[i0] ?? 0)} ${fmtNum(vx[i1] ?? 0)},${fmtNum(vy[i1] ?? 0)} ${fmtNum(vx[i2] ?? 0)},${fmtNum(vy[i2] ?? 0)}`;
									emitDrawable(`<polygon points="${ptsStr}" fill="${fill}"/>`);
								}
							}
						}
					}
					break;
				}

				case EMR_ALPHABLEND: {
					if (recSize >= 108) {
						const xDest = view.getInt32(offset + 24, true);
						const yDest = view.getInt32(offset + 28, true);
						const cxDest = view.getInt32(offset + 32, true);
						const cyDest = view.getInt32(offset + 36, true);
						const srcConstAlpha = bytes[offset + 42] ?? 255;
						const alphaFormat = bytes[offset + 43] ?? 0;
						const xSrc = view.getInt32(offset + 44, true);
						const ySrc = view.getInt32(offset + 48, true);
						const srcM11 = view.getFloat32(offset + 52, true);
						const srcM22 = view.getFloat32(offset + 64, true);
						const srcDx = view.getFloat32(offset + 68, true);
						const srcDy = view.getFloat32(offset + 72, true);
						const offBmiSrc = view.getUint32(offset + 84, true);
						const cbBmiSrc = view.getUint32(offset + 88, true);
						const offBitsSrc = view.getUint32(offset + 92, true);
						const cbBitsSrc = view.getUint32(offset + 96, true);
						const cxSrc = view.getInt32(offset + 100, true);
						const cySrc = view.getInt32(offset + 104, true);

						const pxSrcX = Number.isFinite(srcM11) && srcM11 !== 0 ? Math.round(xSrc * srcM11 + srcDx) : xSrc;
						const pxSrcY = Number.isFinite(srcM22) && srcM22 !== 0 ? Math.round(ySrc * srcM22 + srcDy) : ySrc;
						const pxSrcW = Number.isFinite(srcM11) && srcM11 !== 0 ? Math.round(cxSrc * srcM11) : cxSrc;
						const pxSrcH = Number.isFinite(srcM22) && srcM22 !== 0 ? Math.round(cySrc * srcM22) : cySrc;

						const hasSrcAlpha = (alphaFormat & 0x01) !== 0;
						emitBitmapBlit(
							xDest,
							yDest,
							cxDest,
							cyDest,
							pxSrcX,
							pxSrcY,
							pxSrcW,
							pxSrcH,
							offBmiSrc,
							cbBmiSrc,
							offBitsSrc,
							cbBitsSrc,
							offset,
							recSize,
							{
								hasSrcAlpha,
								premultipliedAlpha: hasSrcAlpha,
								constantAlpha: srcConstAlpha,
							}
						);
					}
					break;
				}

				case EMR_STRETCHDIBITS: {
					if (recSize >= 80) {
						const xDest = view.getInt32(offset + 24, true);
						const yDest = view.getInt32(offset + 28, true);
						const xSrc = view.getInt32(offset + 32, true);
						const ySrc = view.getInt32(offset + 36, true);
						const cxSrc = view.getInt32(offset + 40, true);
						const cySrc = view.getInt32(offset + 44, true);
						const offBmiSrc = view.getUint32(offset + 48, true);
						const cbBmiSrc = view.getUint32(offset + 52, true);
						const offBitsSrc = view.getUint32(offset + 56, true);
						const cbBitsSrc = view.getUint32(offset + 60, true);
						const dwRop = view.getUint32(offset + 68, true);
						const cxDest = view.getInt32(offset + 72, true);
						const cyDest = view.getInt32(offset + 76, true);

						emitBitmapBlit(
							xDest,
							yDest,
							cxDest,
							cyDest,
							xSrc,
							ySrc,
							cxSrc,
							cySrc,
							offBmiSrc,
							cbBmiSrc,
							offBitsSrc,
							cbBitsSrc,
							offset,
							recSize,
							{
								hasSrcAlpha: false,
								constantAlpha: 255,
								crop: { xSrc, ySrc, cxSrc, cySrc, bottomUpSrcCoords: true },
							},
							dwRop
						);
					}
					break;
				}

				case EMR_BITBLT: {
					if (recSize >= 100) {
						const xDest = view.getInt32(offset + 24, true);
						const yDest = view.getInt32(offset + 28, true);
						const cxDest = view.getInt32(offset + 32, true);
						const cyDest = view.getInt32(offset + 36, true);
						const dwRop = view.getUint32(offset + 40, true);
						const xSrc = view.getInt32(offset + 44, true);
						const ySrc = view.getInt32(offset + 48, true);
						const srcM11 = view.getFloat32(offset + 52, true);
						const srcM22 = view.getFloat32(offset + 64, true);
						const srcDx = view.getFloat32(offset + 68, true);
						const srcDy = view.getFloat32(offset + 72, true);
						const offBmiSrc = view.getUint32(offset + 84, true);
						const cbBmiSrc = view.getUint32(offset + 88, true);
						const offBitsSrc = view.getUint32(offset + 92, true);
						const cbBitsSrc = view.getUint32(offset + 96, true);

						const pxSrcX = Number.isFinite(srcM11) && srcM11 !== 0 ? Math.round(xSrc * srcM11 + srcDx) : xSrc;
						const pxSrcY = Number.isFinite(srcM22) && srcM22 !== 0 ? Math.round(ySrc * srcM22 + srcDy) : ySrc;
						const pxSrcW = Number.isFinite(srcM11) && srcM11 !== 0 ? Math.round(cxDest * srcM11) : 0;
						const pxSrcH = Number.isFinite(srcM22) && srcM22 !== 0 ? Math.round(cyDest * srcM22) : 0;

						emitBitmapBlit(
							xDest,
							yDest,
							cxDest,
							cyDest,
							pxSrcX,
							pxSrcY,
							pxSrcW,
							pxSrcH,
							offBmiSrc,
							cbBmiSrc,
							offBitsSrc,
							cbBitsSrc,
							offset,
							recSize,
							{ hasSrcAlpha: false, constantAlpha: 255 },
							dwRop
						);
					}
					break;
				}

				case EMR_STRETCHBLT: {
					if (recSize >= 108) {
						const xDest = view.getInt32(offset + 24, true);
						const yDest = view.getInt32(offset + 28, true);
						const cxDest = view.getInt32(offset + 32, true);
						const cyDest = view.getInt32(offset + 36, true);
						const dwRop = view.getUint32(offset + 40, true);
						const xSrc = view.getInt32(offset + 44, true);
						const ySrc = view.getInt32(offset + 48, true);
						const srcM11 = view.getFloat32(offset + 52, true);
						const srcM22 = view.getFloat32(offset + 64, true);
						const srcDx = view.getFloat32(offset + 68, true);
						const srcDy = view.getFloat32(offset + 72, true);
						const offBmiSrc = view.getUint32(offset + 84, true);
						const cbBmiSrc = view.getUint32(offset + 88, true);
						const offBitsSrc = view.getUint32(offset + 92, true);
						const cbBitsSrc = view.getUint32(offset + 96, true);
						const cxSrc = view.getInt32(offset + 100, true);
						const cySrc = view.getInt32(offset + 104, true);

						const pxSrcX = Number.isFinite(srcM11) && srcM11 !== 0 ? Math.round(xSrc * srcM11 + srcDx) : xSrc;
						const pxSrcY = Number.isFinite(srcM22) && srcM22 !== 0 ? Math.round(ySrc * srcM22 + srcDy) : ySrc;
						const pxSrcW = Number.isFinite(srcM11) && srcM11 !== 0 ? Math.round(cxSrc * srcM11) : cxSrc;
						const pxSrcH = Number.isFinite(srcM22) && srcM22 !== 0 ? Math.round(cySrc * srcM22) : cySrc;

						emitBitmapBlit(
							xDest,
							yDest,
							cxDest,
							cyDest,
							pxSrcX,
							pxSrcY,
							pxSrcW,
							pxSrcH,
							offBmiSrc,
							cbBmiSrc,
							offBitsSrc,
							cbBitsSrc,
							offset,
							recSize,
							{ hasSrcAlpha: false, constantAlpha: 255 },
							dwRop
						);
					}
					break;
				}

				default:
					break;
			}
		} catch {
			// Skip individual malformed record while preserving the rest of the drawing.
		}

		offset += recSize;
	}

	if (drawableCount === 0) {
		return null;
	}

	for (let i = activeClipIds.length - 1; i >= 0; i--) {
		body.push("</g>");
	}

	const defsBlock = defs.length > 0 ? `<defs>${defs.join("")}</defs>` : "";
	return (
		`<svg xmlns="${SVG_NAMESPACE}" viewBox="0 0 ${svgW} ${svgH}" width="${svgW}px" height="${svgH}px">` +
		defsBlock +
		body.join("") +
		`</svg>`
	);
}
