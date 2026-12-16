const BMP_MAGIC_B = 0x42;
const BMP_MAGIC_M = 0x4d;
const BITMAP_FILE_HEADER_SIZE = 14;

const BITMAPCOREHEADER_SIZE = 12;
const BITMAPINFOHEADER_SIZE = 40;
const BITMAPV2INFOHEADER_SIZE = 52;
const BITMAPV3INFOHEADER_SIZE = 56;
const OS22XBITMAPHEADER_SIZE = 64;
const BITMAPV4HEADER_SIZE = 108;
const BITMAPV5HEADER_SIZE = 124;

const VALID_DIB_HEADER_SIZES: ReadonlySet<number> = new Set([
	BITMAPCOREHEADER_SIZE,
	BITMAPINFOHEADER_SIZE,
	BITMAPV2INFOHEADER_SIZE,
	BITMAPV3INFOHEADER_SIZE,
	OS22XBITMAPHEADER_SIZE,
	BITMAPV4HEADER_SIZE,
	BITMAPV5HEADER_SIZE,
]);

const VALID_BIT_COUNTS: ReadonlySet<number> = new Set([0, 1, 2, 4, 8, 16, 24, 32]);

const BI_BITFIELDS = 3;
const BI_ALPHABITFIELDS = 6;

export interface DibHeaderInfo {
	headerSize: number;
	width: number;
	height: number;
	planes: number;
	bitCount: number;
	compression: number;
	paletteEntries: number;
	pixelDataOffsetInDib: number;
}

export function isBmpBuffer(bytes: Uint8Array): boolean {
	return (
		bytes.byteLength >= BITMAP_FILE_HEADER_SIZE &&
		bytes[0] === BMP_MAGIC_B &&
		bytes[1] === BMP_MAGIC_M
	);
}

export function parseDibHeader(bytes: Uint8Array): DibHeaderInfo | null {
	if (bytes.byteLength < BITMAPCOREHEADER_SIZE) {
		return null;
	}
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	const headerSize = view.getUint32(0, true);
	if (!VALID_DIB_HEADER_SIZES.has(headerSize) || headerSize > bytes.byteLength) {
		return null;
	}

	if (headerSize === BITMAPCOREHEADER_SIZE) {
		const width = view.getUint16(4, true);
		const height = view.getUint16(6, true);
		const planes = view.getUint16(8, true);
		const bitCount = view.getUint16(10, true);
		if (
			planes !== 1 ||
			width === 0 ||
			height === 0 ||
			!VALID_BIT_COUNTS.has(bitCount) ||
			bitCount === 0
		) {
			return null;
		}
		const paletteEntries = bitCount <= 8 ? 1 << bitCount : 0;
		const paletteBytes = paletteEntries * 3;
		const pixelDataOffsetInDib = Math.min(headerSize + paletteBytes, bytes.byteLength);
		return {
			headerSize,
			width,
			height,
			planes,
			bitCount,
			compression: 0,
			paletteEntries,
			pixelDataOffsetInDib,
		};
	}

	const width = view.getInt32(4, true);
	const rawHeight = view.getInt32(8, true);
	const height = Math.abs(rawHeight);
	const planes = view.getUint16(12, true);
	const bitCount = view.getUint16(14, true);
	const compression = view.getUint32(16, true);
	const clrUsed = view.getUint32(32, true);

	if (
		planes !== 1 ||
		width <= 0 ||
		height <= 0 ||
		width > 100_000 ||
		height > 100_000 ||
		!VALID_BIT_COUNTS.has(bitCount)
	) {
		return null;
	}

	let extraMaskBytes = 0;
	if (headerSize === BITMAPINFOHEADER_SIZE) {
		if (compression === BI_BITFIELDS) {
			extraMaskBytes = 12;
		} else if (compression === BI_ALPHABITFIELDS) {
			extraMaskBytes = 16;
		}
	}

	let paletteEntries = 0;
	if (clrUsed > 0) {
		paletteEntries = clrUsed;
	} else if (bitCount > 0 && bitCount <= 8) {
		paletteEntries = 1 << bitCount;
	}

	const rawOffset = headerSize + extraMaskBytes + paletteEntries * 4;
	const pixelDataOffsetInDib =
		rawOffset <= bytes.byteLength ? rawOffset : headerSize + extraMaskBytes;

	return {
		headerSize,
		width,
		height,
		planes,
		bitCount,
		compression,
		paletteEntries,
		pixelDataOffsetInDib,
	};
}

export function isDibBuffer(bytes: Uint8Array): boolean {
	if (isBmpBuffer(bytes)) {
		return false;
	}
	return parseDibHeader(bytes) !== null;
}

/**
 * Ensures a Windows DIB or BMP buffer has a valid 14-byte `BITMAPFILEHEADER` (`"BM"`).
 * - If `dibOrBmp` already starts with `"BM"`, returns it unchanged.
 * - If `dibOrBmp` is a headerless Windows DIB (`BITMAPINFOHEADER` / `BITMAPCOREHEADER` / V2-V5),
 *   computes the exact pixel data offset from header size, bitmasks, and palette entries, and
 *   prepends a valid 14-byte `BITMAPFILEHEADER`.
 * - Otherwise returns `dibOrBmp` unchanged.
 */
export function ensureBmpHeader(dibOrBmp: Uint8Array): Uint8Array {
	if (isBmpBuffer(dibOrBmp)) {
		return dibOrBmp;
	}

	const header = parseDibHeader(dibOrBmp);
	if (!header) {
		return dibOrBmp;
	}

	const totalFileSize = BITMAP_FILE_HEADER_SIZE + dibOrBmp.byteLength;
	const pixelDataOffset = BITMAP_FILE_HEADER_SIZE + header.pixelDataOffsetInDib;

	const bmp = new Uint8Array(totalFileSize);
	const view = new DataView(bmp.buffer);
	bmp[0] = BMP_MAGIC_B;
	bmp[1] = BMP_MAGIC_M;
	view.setUint32(2, totalFileSize >>> 0, true);
	view.setUint16(6, 0, true);
	view.setUint16(8, 0, true);
	view.setUint32(10, pixelDataOffset >>> 0, true);
	bmp.set(dibOrBmp, BITMAP_FILE_HEADER_SIZE);

	return bmp;
}
