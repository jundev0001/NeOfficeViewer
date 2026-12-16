import type { LegacyDocImage } from "./types";

interface BlipTypeInfo {
	mimeType: string;
	ext: string;
	twoUidInstances: readonly number[];
	isMetafile: boolean;
}

const OFFICE_ART_BLIP_TYPES: Readonly<Record<number, BlipTypeInfo>> = {
	0xf01a: {
		mimeType: "image/emf",
		ext: "emf",
		twoUidInstances: [0x3d5],
		isMetafile: true,
	},
	0xf01b: {
		mimeType: "image/wmf",
		ext: "wmf",
		twoUidInstances: [0x217],
		isMetafile: true,
	},
	0xf01d: {
		mimeType: "image/jpeg",
		ext: "jpg",
		twoUidInstances: [0x46b, 0x6e3],
		isMetafile: false,
	},
	0xf01e: {
		mimeType: "image/png",
		ext: "png",
		twoUidInstances: [0x6e1],
		isMetafile: false,
	},
	0xf01f: {
		mimeType: "image/bmp",
		ext: "bmp",
		twoUidInstances: [0x7a9],
		isMetafile: false,
	},
	0xf029: {
		mimeType: "image/tiff",
		ext: "tif",
		twoUidInstances: [0x6e5],
		isMetafile: false,
	},
	0xf02a: {
		mimeType: "image/jpeg",
		ext: "jpg",
		twoUidInstances: [0x46b, 0x6e3],
		isMetafile: false,
	},
};

const PNG_MAGIC = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a] as const;
const JPEG_MAGIC = [0xff, 0xd8, 0xff] as const;

function matchesBytes(data: Uint8Array, offset: number, sig: readonly number[]): boolean {
	if (offset < 0 || offset + sig.length > data.byteLength) {
		return false;
	}
	for (let i = 0; i < sig.length; i += 1) {
		if (data[offset + i] !== sig[i]) {
			return false;
		}
	}
	return true;
}

function findSequence(data: Uint8Array, sig: readonly number[], startOffset = 0): number {
	const limit = data.byteLength - sig.length;
	for (let i = startOffset; i <= limit; i += 1) {
		if (matchesBytes(data, i, sig)) {
			return i;
		}
	}
	return -1;
}

/**
 * Wraps raw Windows DIB bytes (lacking the 14-byte BITMAPFILEHEADER) into a valid BMP file
 * so browsers can decode it cleanly as `image/bmp`.
 */
function wrapDibAsBmp(dibBytes: Uint8Array): Uint8Array {
	if (dibBytes.byteLength >= 2 && dibBytes[0] === 0x42 && dibBytes[1] === 0x4d) {
		return dibBytes.slice();
	}
	if (dibBytes.byteLength < 16) {
		return dibBytes.slice();
	}

	const dibView = new DataView(dibBytes.buffer, dibBytes.byteOffset, dibBytes.byteLength);
	const headerSize = dibView.getUint32(0, true);
	let colorTableBytes = 0;
	if (headerSize >= 40 && dibBytes.byteLength >= 36) {
		const bitCount = dibView.getUint16(14, true);
		const colorsUsed = dibView.getUint32(32, true);
		if (bitCount <= 8) {
			const paletteEntries = colorsUsed > 0 ? colorsUsed : 1 << bitCount;
			colorTableBytes = paletteEntries * 4;
		}
	}

	const pixelOffset = 14 + headerSize + colorTableBytes;
	const fileSize = 14 + dibBytes.byteLength;
	const bmp = new Uint8Array(fileSize);
	const bmpView = new DataView(bmp.buffer);
	bmp[0] = 0x42; // 'B'
	bmp[1] = 0x4d; // 'M'
	bmpView.setUint32(2, fileSize, true);
	bmpView.setUint32(6, 0, true);
	bmpView.setUint32(10, Math.min(pixelOffset, fileSize), true);
	bmp.set(dibBytes, 14);
	return bmp;
}

interface ExtractedBlip {
	data: Uint8Array;
	mimeType: string;
	ext: string;
	blipType: number;
}

function scanOfficeArtRecords(
	stream: Uint8Array,
	startOffset: number,
	endOffset: number,
	depth = 0
): ExtractedBlip | null {
	if (depth > 8 || startOffset >= endOffset) {
		return null;
	}

	const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
	let pos = startOffset;

	while (pos + 8 <= endOffset) {
		const verInst = view.getUint16(pos, true);
		const recVer = verInst & 0x000f;
		const recInst = (verInst >>> 4) & 0x0fff;
		const recType = view.getUint16(pos + 2, true);
		const recLen = view.getUint32(pos + 4, true);

		const bodyStart = pos + 8;
		const bodyEnd = Math.min(endOffset, bodyStart + recLen);

		// OfficeArt Blip record (PNG/JPEG/DIB/EMF/WMF/TIFF)
		const blipInfo = OFFICE_ART_BLIP_TYPES[recType];
		if (blipInfo && recLen > 0 && bodyEnd > bodyStart) {
			const hasTwoUids = blipInfo.twoUidInstances.includes(recInst);
			const uidBytes = hasTwoUids ? 32 : 16;
			const extraHeaderBytes = blipInfo.isMetafile ? 34 : 1;
			let payloadStart = bodyStart + uidBytes + extraHeaderBytes;

			// Guard against non-standard UID count by checking magic signatures for PNG/JPEG.
			if (recType === 0xf01e && !matchesBytes(stream, payloadStart, PNG_MAGIC)) {
				const found = findSequence(stream, PNG_MAGIC, bodyStart);
				if (found >= bodyStart && found < bodyEnd) {
					payloadStart = found;
				}
			} else if (
				(recType === 0xf01d || recType === 0xf02a) &&
				!matchesBytes(stream, payloadStart, JPEG_MAGIC)
			) {
				const found = findSequence(stream, JPEG_MAGIC, bodyStart);
				if (found >= bodyStart && found < bodyEnd) {
					payloadStart = found;
				}
			}

			if (payloadStart < bodyEnd) {
				const rawSlice = stream.slice(payloadStart, bodyEnd);
				const finalData = recType === 0xf01f ? wrapDibAsBmp(rawSlice) : rawSlice;
				return {
					data: finalData,
					mimeType: blipInfo.mimeType,
					ext: blipInfo.ext,
					blipType: recType,
				};
			}
		}

		// OfficeArt FBSE (Blip Store Entry 0xF007) embeds a 36-byte header + optional name + nested Blip.
		if (recType === 0xf007 && bodyStart + 36 < bodyEnd) {
			const cbName = stream[bodyStart + 33] ?? 0;
			const nestedStart = bodyStart + 36 + cbName;
			if (nestedStart + 8 <= bodyEnd) {
				const nested = scanOfficeArtRecords(stream, nestedStart, bodyEnd, depth + 1);
				if (nested) {
					return nested;
				}
			}
		}

		// OfficeArt container record (recVer === 0x0F, e.g., SpContainer 0xF004, BStoreContainer 0xF001)
		if (recVer === 0x0f && recLen > 0) {
			const nested = scanOfficeArtRecords(stream, bodyStart, bodyEnd, depth + 1);
			if (nested) {
				return nested;
			}
		}

		if (recLen === 0 && recType === 0) {
			break;
		}
		const nextPos = bodyStart + recLen;
		if (nextPos <= pos) {
			break;
		}
		pos = nextPos;
	}

	return null;
}

/**
 * Extracts an embedded legacy Word image from the `Data` stream at `picLocation`
 * (`PICF` structure -> OfficeArt `Blip` record or direct PNG/JPEG fallback).
 */
export function extractLegacyPicture(
	dataStream: Uint8Array,
	picLocation: number,
	imageId: string
): LegacyDocImage | null {
	if (picLocation < 0 || picLocation + 8 > dataStream.byteLength) {
		return null;
	}

	const view = new DataView(
		dataStream.buffer,
		dataStream.byteOffset,
		dataStream.byteLength
	);

	const lcb = view.getUint32(picLocation, true);
	const cbHeader = view.getUint16(picLocation + 4, true);

	if (lcb < 8) {
		return null;
	}
	const recordEnd = Math.min(dataStream.byteLength, picLocation + lcb);

	let widthTwips: number | undefined;
	let heightTwips: number | undefined;
	if (picLocation + 36 <= recordEnd) {
		const dxaGoal = view.getInt16(picLocation + 28, true);
		const dyaGoal = view.getInt16(picLocation + 30, true);
		const mx = view.getUint16(picLocation + 32, true) || 1000;
		const my = view.getUint16(picLocation + 34, true) || 1000;
		if (dxaGoal > 0) {
			widthTwips = Math.round((dxaGoal * mx) / 1000);
		}
		if (dyaGoal > 0) {
			heightTwips = Math.round((dyaGoal * my) / 1000);
		}
	}

	// Standard PICF payload begins at picLocation + cbHeader (typically 0x44 = 68 bytes).
	// Some PICF records include an inline cchPicName byte + filename before OfficeArt records.
	const candidateStarts: number[] = [];
	if (cbHeader >= 8 && picLocation + cbHeader < recordEnd) {
		candidateStarts.push(picLocation + cbHeader);
		const maybeNameLen = dataStream[picLocation + cbHeader] ?? 0;
		if (
			maybeNameLen > 0 &&
			maybeNameLen < 128 &&
			picLocation + cbHeader + 1 + maybeNameLen + 8 <= recordEnd
		) {
			candidateStarts.push(picLocation + cbHeader + 1 + maybeNameLen);
		}
	}
	if (picLocation + 68 < recordEnd && !candidateStarts.includes(picLocation + 68)) {
		candidateStarts.push(picLocation + 68);
	}

	for (const start of candidateStarts) {
		const blip = scanOfficeArtRecords(dataStream, start, recordEnd);
		if (blip) {
			return {
				id: imageId,
				picLocation,
				data: blip.data,
				mimeType: blip.mimeType,
				ext: blip.ext,
				widthTwips,
				heightTwips,
				blipType: blip.blipType,
			};
		}
	}

	// Fallback: direct PNG or JPEG magic scan within the PICF record bounds.
	const searchStart = Math.min(recordEnd, picLocation + Math.min(cbHeader || 68, 68));
	const pngPos = findSequence(dataStream, PNG_MAGIC, searchStart);
	if (pngPos >= searchStart && pngPos < recordEnd) {
		return {
			id: imageId,
			picLocation,
			data: dataStream.slice(pngPos, recordEnd),
			mimeType: "image/png",
			ext: "png",
			widthTwips,
			heightTwips,
			blipType: 0xf01e,
		};
	}

	const jpegPos = findSequence(dataStream, JPEG_MAGIC, searchStart);
	if (jpegPos >= searchStart && jpegPos < recordEnd) {
		return {
			id: imageId,
			picLocation,
			data: dataStream.slice(jpegPos, recordEnd),
			mimeType: "image/jpeg",
			ext: "jpg",
			widthTwips,
			heightTwips,
			blipType: 0xf01d,
		};
	}

	return null;
}
