import type { LegacyDocImage } from "./types";

interface BlipInfo { mimeType: string; ext: string; twoUid: readonly number[]; metafile: boolean; }

const BLIP_TYPES: Readonly<Record<number, BlipInfo>> = {
	0xf01a: { mimeType: "image/emf", ext: "emf", twoUid: [0x3d5], metafile: true },
	0xf01b: { mimeType: "image/wmf", ext: "wmf", twoUid: [0x217], metafile: true },
	0xf01d: { mimeType: "image/jpeg", ext: "jpg", twoUid: [0x46b, 0x6e3], metafile: false },
	0xf01e: { mimeType: "image/png", ext: "png", twoUid: [0x6e1], metafile: false },
	0xf01f: { mimeType: "image/bmp", ext: "bmp", twoUid: [0x7a9], metafile: false },
	0xf029: { mimeType: "image/tiff", ext: "tif", twoUid: [0x6e5], metafile: false },
	0xf02a: { mimeType: "image/jpeg", ext: "jpg", twoUid: [0x46b, 0x6e3], metafile: false },
};
const PNG_MAGIC = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a] as const;
const JPEG_MAGIC = [0xff, 0xd8, 0xff] as const;

function matchesBytes(data: Uint8Array, off: number, sig: readonly number[]): boolean {
	if (off < 0 || off + sig.length > data.byteLength) return false;
	for (let i = 0; i < sig.length; i += 1) if (data[off + i] !== sig[i]) return false;
	return true;
}

function findSequence(data: Uint8Array, sig: readonly number[], start = 0): number {
	const limit = data.byteLength - sig.length;
	for (let i = start; i <= limit; i += 1) if (matchesBytes(data, i, sig)) return i;
	return -1;
}

function wrapDibAsBmp(dib: Uint8Array): Uint8Array {
	if ((dib.byteLength >= 2 && dib[0] === 0x42 && dib[1] === 0x4d) || dib.byteLength < 16) return dib.slice();
	const v = new DataView(dib.buffer, dib.byteOffset, dib.byteLength);
	const hdrSize = v.getUint32(0, true);
	let palBytes = 0;
	if (hdrSize >= 40 && dib.byteLength >= 36) {
		const bits = v.getUint16(14, true), used = v.getUint32(32, true);
		if (bits <= 8) palBytes = (used > 0 ? used : 1 << bits) * 4;
	}
	const fileSize = 14 + dib.byteLength;
	const bmp = new Uint8Array(fileSize);
	const bv = new DataView(bmp.buffer);
	bmp[0] = 0x42; bmp[1] = 0x4d;
	bv.setUint32(2, fileSize, true);
	bv.setUint32(10, Math.min(14 + hdrSize + palBytes, fileSize), true);
	bmp.set(dib, 14);
	return bmp;
}

interface BlipResult { data: Uint8Array; mimeType: string; ext: string; blipType: number; }

function scanOfficeArt(stream: Uint8Array, start: number, end: number, depth = 0): BlipResult | null {
	if (depth > 8 || start >= end) return null;
	const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
	let pos = start;
	while (pos + 8 <= end) {
		const vi = view.getUint16(pos, true), recVer = vi & 0x0f, recInst = (vi >>> 4) & 0x0fff;
		const recType = view.getUint16(pos + 2, true), recLen = view.getUint32(pos + 4, true);
		const bodyStart = pos + 8, bodyEnd = Math.min(end, bodyStart + recLen);

		const info = BLIP_TYPES[recType];
		if (info && recLen > 0 && bodyEnd > bodyStart) {
			let payload = bodyStart + (info.twoUid.includes(recInst) ? 32 : 16) + (info.metafile ? 34 : 1);
			const sig = recType === 0xf01e ? PNG_MAGIC : recType === 0xf01d || recType === 0xf02a ? JPEG_MAGIC : null;
			if (sig && !matchesBytes(stream, payload, sig)) {
				const found = findSequence(stream, sig, bodyStart);
				if (found >= bodyStart && found < bodyEnd) payload = found;
			}
			if (payload < bodyEnd) {
				const raw = stream.slice(payload, bodyEnd);
				return { data: recType === 0xf01f ? wrapDibAsBmp(raw) : raw, mimeType: info.mimeType, ext: info.ext, blipType: recType };
			}
		}
		if (recType === 0xf007 && bodyStart + 36 < bodyEnd) {
			const nestedStart = bodyStart + 36 + (stream[bodyStart + 33] ?? 0);
			if (nestedStart + 8 <= bodyEnd) {
				const nested = scanOfficeArt(stream, nestedStart, bodyEnd, depth + 1);
				if (nested) return nested;
			}
		}
		if (recVer === 0x0f && recLen > 0) {
			const nested = scanOfficeArt(stream, bodyStart, bodyEnd, depth + 1);
			if (nested) return nested;
		}
		if ((recLen === 0 && recType === 0) || bodyStart + recLen <= pos) break;
		pos = bodyStart + recLen;
	}
	return null;
}

export function extractLegacyPicture(dataStream: Uint8Array, picLocation: number, imageId: string): LegacyDocImage | null {
	if (picLocation < 0 || picLocation + 8 > dataStream.byteLength) return null;
	const view = new DataView(dataStream.buffer, dataStream.byteOffset, dataStream.byteLength);
	const lcb = view.getUint32(picLocation, true), cbHeader = view.getUint16(picLocation + 4, true);
	if (lcb < 8) return null;
	const recordEnd = Math.min(dataStream.byteLength, picLocation + lcb);

	let widthTwips: number | undefined, heightTwips: number | undefined;
	if (picLocation + 36 <= recordEnd) {
		const dxa = view.getInt16(picLocation + 28, true), dya = view.getInt16(picLocation + 30, true);
		const mx = view.getUint16(picLocation + 32, true) || 1000, my = view.getUint16(picLocation + 34, true) || 1000;
		if (dxa > 0) widthTwips = Math.round((dxa * mx) / 1000);
		if (dya > 0) heightTwips = Math.round((dya * my) / 1000);
	}

	const starts: number[] = [];
	if (cbHeader >= 8 && picLocation + cbHeader < recordEnd) {
		starts.push(picLocation + cbHeader);
		const nameLen = dataStream[picLocation + cbHeader] ?? 0;
		if (nameLen > 0 && nameLen < 128 && picLocation + cbHeader + 1 + nameLen + 8 <= recordEnd) {
			starts.push(picLocation + cbHeader + 1 + nameLen);
		}
	}
	if (picLocation + 68 < recordEnd && !starts.includes(picLocation + 68)) starts.push(picLocation + 68);

	for (const start of starts) {
		const blip = scanOfficeArt(dataStream, start, recordEnd);
		if (blip) return { id: imageId, picLocation, ...blip, widthTwips, heightTwips };
	}

	const searchStart = Math.min(recordEnd, picLocation + Math.min(cbHeader || 68, 68));
	for (const [sig, mimeType, ext, blipType] of [
		[PNG_MAGIC, "image/png", "png", 0xf01e],
		[JPEG_MAGIC, "image/jpeg", "jpg", 0xf01d],
	] as const) {
		const pos = findSequence(dataStream, sig, searchStart);
		if (pos >= searchStart && pos < recordEnd) {
			return { id: imageId, picLocation, data: dataStream.slice(pos, recordEnd), mimeType, ext, widthTwips, heightTwips, blipType };
		}
	}
	return null;
}
