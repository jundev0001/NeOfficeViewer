import { zlibSync } from "fflate";
import UTIF, { type IFD } from "utif2";
import { CorruptedDocumentError, UnsupportedStructureError } from "../../contracts/types";

const PNG_SIG = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
const CRC32_TABLE = (() => {
	const t = new Uint32Array(256);
	for (let n = 0; n < 256; n++) {
		let c = n;
		for (let k = 0; k < 8; k++) c = (c & 1) !== 0 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
		t[n] = c >>> 0;
	}
	return t;
})();

export interface TiffDecodedPage {
	pageIndex: number; width: number; height: number; rgba: Uint8Array; dpiX?: number; dpiY?: number;
}

const hasTiffMagic = (b: Uint8Array, ver: number): boolean =>
	b.byteLength >= 4 &&
	((b[0] === 0x49 && b[1] === 0x49 && b[2] === ver && b[3] === 0x00) ||
		(b[0] === 0x4d && b[1] === 0x4d && b[2] === 0x00 && b[3] === ver));

export const isTiffBuffer = (bytes: Uint8Array): boolean => hasTiffMagic(bytes, 0x2a);

const toExactBuf = (b: Uint8Array): ArrayBuffer =>
	b.byteOffset === 0 && b.byteLength === b.buffer.byteLength && b.buffer instanceof ArrayBuffer
		? b.buffer
		: b.slice().buffer;

function extractRational(tag: unknown): number | undefined {
	if (!Array.isArray(tag) || tag.length === 0) return undefined;
	const first: unknown = tag[0];
	if (typeof first === "number" && Number.isFinite(first) && first > 0) return first;
	if (Array.isArray(first) && first.length >= 2) {
		const num: unknown = first[0];
		const den: unknown = first[1];
		if (typeof num === "number" && typeof den === "number" && Number.isFinite(num) && Number.isFinite(den) && num > 0 && den > 0) {
			return num / den;
		}
	}
	return undefined;
}

function decodeTiffPageList(bytes: Uint8Array, maxPages?: number): TiffDecodedPage[] {
	if (hasTiffMagic(bytes, 0x2b)) throw new UnsupportedStructureError("BigTIFF (64-bit offsets) is not supported.", "tiff", "bigtiff");
	if (!isTiffBuffer(bytes)) throw new CorruptedDocumentError("Input buffer is not a valid TIFF image.", "tiff");

	const buf = toExactBuf(bytes);
	let ifds: IFD[];
	try { ifds = UTIF.decode(buf); } catch (e) {
		throw new CorruptedDocumentError("Failed to parse TIFF directory headers.", "tiff", e);
	}

	const pages: TiffDecodedPage[] = [];
	for (const ifd of ifds) {
		if (maxPages !== undefined && pages.length >= maxPages) break;
		if (!ifd.t256 || !ifd.t257) continue;
		try {
			UTIF.decodeImage(buf, ifd, ifds);
			const { width, height } = ifd;
			if (!Number.isInteger(width) || !Number.isInteger(height) || width <= 0 || height <= 0) continue;
			const rgba = UTIF.toRGBA8(ifd);
			if (rgba.byteLength < width * height * 4) continue;
			const scale = (Array.isArray(ifd.t296) ? ifd.t296[0] : undefined) === 3 ? 2.54 : 1;
			const rawX = extractRational(ifd.t282);
			const rawY = extractRational(ifd.t283);
			const page: TiffDecodedPage = { pageIndex: pages.length, width, height, rgba };
			if (rawX !== undefined) page.dpiX = Math.round(rawX * scale * 100) / 100;
			if (rawY !== undefined) page.dpiY = Math.round(rawY * scale * 100) / 100;
			pages.push(page);
		} catch (e) {
			if (pages.length === 0 && ifds.length === 1) {
				throw new CorruptedDocumentError("Failed to decode TIFF image page.", "tiff", e);
			}
		}
	}
	if (pages.length === 0) throw new CorruptedDocumentError("TIFF file contains no decodable image pages.", "tiff");
	return pages;
}

/** Decodes all pages from a single-page or multi-page TIFF buffer into RGBA8 pixel arrays. */
export const decodeTiffPages = (bytes: Uint8Array): TiffDecodedPage[] => decodeTiffPageList(bytes);

function pngChunk(type: string, data: Uint8Array): Uint8Array {
	const out = new Uint8Array(12 + data.byteLength);
	const v = new DataView(out.buffer);
	v.setUint32(0, data.byteLength >>> 0, false);
	for (let i = 0; i < 4; i++) out[4 + i] = type.charCodeAt(i) & 0xff;
	out.set(data, 8);
	let crc = 0xffffffff;
	for (let i = 4, end = 8 + data.byteLength; i < end; i++) crc = (CRC32_TABLE[(crc ^ (out[i] ?? 0)) & 0xff] ?? 0) ^ (crc >>> 8);
	v.setUint32(8 + data.byteLength, (crc ^ 0xffffffff) >>> 0, false);
	return out;
}

/** Pure TypeScript RGBA8 to PNG encoder (worker/jsdom-safe, no Canvas 2D required). */
export function rgbaToPngBytes(rgba: Uint8Array, width: number, height: number): Uint8Array {
	if (!Number.isInteger(width) || !Number.isInteger(height) || width <= 0 || height <= 0) {
		throw new RangeError(`Invalid PNG dimensions: ${String(width)}x${String(height)}.`);
	}
	const rowBytes = width * 4;
	if (rgba.byteLength < rowBytes * height) {
		throw new RangeError(`RGBA buffer too short: expected ${rowBytes * height}, got ${rgba.byteLength}.`);
	}
	const ihdrData = new Uint8Array(13);
	const iv = new DataView(ihdrData.buffer);
	iv.setUint32(0, width >>> 0, false); iv.setUint32(4, height >>> 0, false);
	ihdrData[8] = 8; ihdrData[9] = 6;

	const stride = rowBytes + 1;
	const raw = new Uint8Array(stride * height);
	for (let y = 0; y < height; y++) raw.set(rgba.subarray(y * rowBytes, (y + 1) * rowBytes), y * stride + 1);

	const parts = [PNG_SIG, pngChunk("IHDR", ihdrData), pngChunk("IDAT", zlibSync(raw, { level: 1 })), pngChunk("IEND", new Uint8Array(0))];
	const png = new Uint8Array(parts.reduce((sum, p) => sum + p.byteLength, 0));
	for (let off = 0, i = 0; i < parts.length; i++) {
		const p = parts[i];
		if (p) { png.set(p, off); off += p.byteLength; }
	}
	return png;
}

/** Decodes the first page of a TIFF buffer and encodes it into PNG bytes. */
export function tiffFirstPageToPng(bytes: Uint8Array): Uint8Array {
	const [first] = decodeTiffPageList(bytes, 1);
	if (!first) throw new CorruptedDocumentError("TIFF file contains no decodable first page.", "tiff");
	return rgbaToPngBytes(first.rgba, first.width, first.height);
}
