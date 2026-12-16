import { zlibSync } from "fflate";
import UTIF, { type IFD } from "utif2";
import { CorruptedDocumentError, UnsupportedStructureError } from "../../contracts/types";

const PNG_SIGNATURE = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
const CM_PER_INCH = 2.54;

const CRC32_TABLE = (() => {
	const table = new Uint32Array(256);
	for (let n = 0; n < 256; n++) {
		let c = n;
		for (let k = 0; k < 8; k++) {
			c = (c & 1) !== 0 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
		}
		table[n] = c >>> 0;
	}
	return table;
})();

export interface TiffDecodedPage {
	pageIndex: number;
	width: number;
	height: number;
	rgba: Uint8Array;
	dpiX?: number;
	dpiY?: number;
}

export function isTiffBuffer(bytes: Uint8Array): boolean {
	if (bytes.byteLength < 4) {
		return false;
	}
	const b0 = bytes[0];
	const b1 = bytes[1];
	const b2 = bytes[2];
	const b3 = bytes[3];
	const isLittleEndianClassic = b0 === 0x49 && b1 === 0x49 && b2 === 0x2a && b3 === 0x00;
	const isBigEndianClassic = b0 === 0x4d && b1 === 0x4d && b2 === 0x00 && b3 === 0x2a;
	return isLittleEndianClassic || isBigEndianClassic;
}

function isBigTiffBuffer(bytes: Uint8Array): boolean {
	if (bytes.byteLength < 4) {
		return false;
	}
	const b0 = bytes[0];
	const b1 = bytes[1];
	const b2 = bytes[2];
	const b3 = bytes[3];
	return (
		(b0 === 0x49 && b1 === 0x49 && b2 === 0x2b && b3 === 0x00) ||
		(b0 === 0x4d && b1 === 0x4d && b2 === 0x00 && b3 === 0x2b)
	);
}

function toExactArrayBuffer(bytes: Uint8Array): ArrayBuffer {
	const copy = new ArrayBuffer(bytes.byteLength);
	new Uint8Array(copy).set(bytes);
	return copy;
}

function extractRationalValue(tag: unknown): number | undefined {
	if (!Array.isArray(tag) || tag.length === 0) {
		return undefined;
	}
	const first: unknown = tag[0];
	if (typeof first === "number" && Number.isFinite(first) && first > 0) {
		return first;
	}
	if (Array.isArray(first) && first.length >= 2) {
		const num: unknown = first[0];
		const den: unknown = first[1];
		if (
			typeof num === "number" &&
			typeof den === "number" &&
			Number.isFinite(num) &&
			Number.isFinite(den) &&
			den > 0 &&
			num > 0
		) {
			return num / den;
		}
	}
	return undefined;
}

function extractPageDpi(ifd: IFD): { dpiX?: number; dpiY?: number } {
	const rawX = extractRationalValue(ifd.t282);
	const rawY = extractRationalValue(ifd.t283);
	const unitTag = Array.isArray(ifd.t296) ? ifd.t296[0] : undefined;
	const scale = unitTag === 3 ? CM_PER_INCH : 1;

	const result: { dpiX?: number; dpiY?: number } = {};
	if (rawX !== undefined) {
		result.dpiX = Math.round(rawX * scale * 100) / 100;
	}
	if (rawY !== undefined) {
		result.dpiY = Math.round(rawY * scale * 100) / 100;
	}
	return result;
}

function decodeTiffPageList(bytes: Uint8Array, maxPages?: number): TiffDecodedPage[] {
	if (isBigTiffBuffer(bytes)) {
		throw new UnsupportedStructureError(
			"BigTIFF (64-bit offsets) is not supported.",
			"tiff",
			"bigtiff"
		);
	}
	if (!isTiffBuffer(bytes)) {
		throw new CorruptedDocumentError("Input buffer is not a valid TIFF image.", "tiff");
	}

	const buffer = toExactArrayBuffer(bytes);
	let ifds: IFD[];
	try {
		ifds = UTIF.decode(buffer);
	} catch (error) {
		throw new CorruptedDocumentError("Failed to parse TIFF directory headers.", "tiff", error);
	}

	const pages: TiffDecodedPage[] = [];
	for (const ifd of ifds) {
		if (maxPages !== undefined && pages.length >= maxPages) {
			break;
		}
		if (!ifd.t256 || !ifd.t257) {
			continue;
		}
		try {
			UTIF.decodeImage(buffer, ifd, ifds);
			const width = ifd.width;
			const height = ifd.height;
			if (!Number.isInteger(width) || !Number.isInteger(height) || width <= 0 || height <= 0) {
				continue;
			}
			const rgba = UTIF.toRGBA8(ifd);
			if (rgba.byteLength < width * height * 4) {
				continue;
			}
			const dpi = extractPageDpi(ifd);
			const page: TiffDecodedPage = {
				pageIndex: pages.length,
				width,
				height,
				rgba,
			};
			if (dpi.dpiX !== undefined) {
				page.dpiX = dpi.dpiX;
			}
			if (dpi.dpiY !== undefined) {
				page.dpiY = dpi.dpiY;
			}
			pages.push(page);
		} catch (error) {
			if (pages.length === 0 && ifds.length === 1) {
				throw new CorruptedDocumentError("Failed to decode TIFF image page.", "tiff", error);
			}
		}
	}

	if (pages.length === 0) {
		throw new CorruptedDocumentError("TIFF file contains no decodable image pages.", "tiff");
	}

	return pages;
}

/**
 * Decodes all pages from a single-page or multi-page TIFF buffer into RGBA8 pixel arrays.
 */
export function decodeTiffPages(bytes: Uint8Array): TiffDecodedPage[] {
	return decodeTiffPageList(bytes);
}

function computeCrc32(bytes: Uint8Array): number {
	let crc = 0xffffffff;
	for (let i = 0; i < bytes.byteLength; i++) {
		const idx = (crc ^ (bytes[i] ?? 0)) & 0xff;
		crc = (CRC32_TABLE[idx] ?? 0) ^ (crc >>> 8);
	}
	return (crc ^ 0xffffffff) >>> 0;
}

function createPngChunk(type: string, data: Uint8Array): Uint8Array {
	const chunk = new Uint8Array(12 + data.byteLength);
	const view = new DataView(chunk.buffer);
	view.setUint32(0, data.byteLength >>> 0, false);

	chunk[4] = type.charCodeAt(0) & 0xff;
	chunk[5] = type.charCodeAt(1) & 0xff;
	chunk[6] = type.charCodeAt(2) & 0xff;
	chunk[7] = type.charCodeAt(3) & 0xff;
	chunk.set(data, 8);

	const crc = computeCrc32(chunk.subarray(4, 8 + data.byteLength));
	view.setUint32(8 + data.byteLength, crc, false);
	return chunk;
}

/**
 * Pure TypeScript browser- and worker-safe RGBA8 to PNG encoder.
 * Works identically in browsers, Web Workers, and headless jsdom environments without Canvas 2D.
 */
export function rgbaToPngBytes(rgba: Uint8Array, width: number, height: number): Uint8Array {
	if (!Number.isInteger(width) || !Number.isInteger(height) || width <= 0 || height <= 0) {
		throw new RangeError(`Invalid PNG dimensions: ${String(width)}x${String(height)}.`);
	}
	const rowBytes = width * 4;
	const expectedLength = rowBytes * height;
	if (rgba.byteLength < expectedLength) {
		throw new RangeError(
			`RGBA buffer too short: expected at least ${expectedLength} bytes, got ${rgba.byteLength}.`
		);
	}

	const ihdrData = new Uint8Array(13);
	const ihdrView = new DataView(ihdrData.buffer);
	ihdrView.setUint32(0, width >>> 0, false);
	ihdrView.setUint32(4, height >>> 0, false);
	ihdrData[8] = 8; // Bit depth: 8 bits per channel
	ihdrData[9] = 6; // Color type: Truecolor with alpha (RGBA)
	ihdrData[10] = 0; // Compression: Deflate
	ihdrData[11] = 0; // Filter method: Adaptive
	ihdrData[12] = 0; // Interlace: None

	const scanlineLength = rowBytes + 1;
	const rawScanlines = new Uint8Array(scanlineLength * height);
	for (let y = 0; y < height; y++) {
		const dstOffset = y * scanlineLength;
		rawScanlines[dstOffset] = 0; // Filter type 0 (None)
		const srcStart = y * rowBytes;
		rawScanlines.set(rgba.subarray(srcStart, srcStart + rowBytes), dstOffset + 1);
	}

	const compressed = zlibSync(rawScanlines, { level: 6 });

	const ihdrChunk = createPngChunk("IHDR", ihdrData);
	const idatChunk = createPngChunk("IDAT", compressed);
	const iendChunk = createPngChunk("IEND", new Uint8Array(0));

	const png = new Uint8Array(
		PNG_SIGNATURE.byteLength +
			ihdrChunk.byteLength +
			idatChunk.byteLength +
			iendChunk.byteLength
	);
	let offset = 0;
	png.set(PNG_SIGNATURE, offset);
	offset += PNG_SIGNATURE.byteLength;
	png.set(ihdrChunk, offset);
	offset += ihdrChunk.byteLength;
	png.set(idatChunk, offset);
	offset += idatChunk.byteLength;
	png.set(iendChunk, offset);

	return png;
}

/**
 * Decodes the first page of a TIFF buffer and encodes it into browser-native PNG bytes.
 */
export function tiffFirstPageToPng(bytes: Uint8Array): Uint8Array {
	const [firstPage] = decodeTiffPageList(bytes, 1);
	if (!firstPage) {
		throw new CorruptedDocumentError("TIFF file contains no decodable first page.", "tiff");
	}
	return rgbaToPngBytes(firstPage.rgba, firstPage.width, firstPage.height);
}
