import * as CFB from "cfb";
import {
	CorruptedDocumentError,
	PasswordRequiredError,
	type OfficeExtension,
	type OfficeFormatFamily,
} from "../../contracts/types";

export const CFB_SIGNATURE: readonly number[] = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

const BLOCK_KEY_VERIFIER_IN = new Uint8Array([0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79]);
const BLOCK_KEY_VERIFIER_VAL = new Uint8Array([0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e]);
const BLOCK_KEY_ENC_KEY = new Uint8Array([0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6]);
const PASSWORD_KEY_URI = "http://schemas.microsoft.com/office/2006/keyEncryptor/password";

const AES_BLOCK = 16;
const AGILE_SEGMENT = 4096;
const STD_SPIN = 50_000;
const MAX_SPIN = 10_000_000;
const ALG_RC4 = 0x6801;
const ALG_AES_128 = 0x660e;
const ALG_AES_192 = 0x660f;
const ALG_AES_256 = 0x6610;
const ALG_SHA1 = 0x8004;
const VALID_KEY_BITS = new Set([128, 192, 256]);
const HASH_MAP: Readonly<Record<string, WebCryptoHash>> = {
	SHA1: "SHA-1", SHA256: "SHA-256", SHA384: "SHA-384", SHA512: "SHA-512",
};

export type EncryptionScheme =
	| "none" | "ooxml-agile" | "ooxml-standard" | "ooxml-extensible" | "ooxml-rc4"
	| "legacy-word-encrypted" | "legacy-excel-encrypted" | "legacy-ppt-encrypted" | "unknown-encrypted";

export interface EncryptionDetectionResult {
	isEncrypted: boolean;
	scheme: EncryptionScheme;
	decryptable: boolean;
	cipherAlgorithm?: string;
	hashAlgorithm?: string;
	keyBits?: number;
	detail?: string;
}

type DocFormat = OfficeFormatFamily | OfficeExtension;
type WebCryptoHash = "SHA-1" | "SHA-256" | "SHA-384" | "SHA-512";

interface AgileKeyData {
	saltSize: number; blockSize: number; keyBits: number; hashSize: number;
	cipherAlgorithm: string; cipherChaining: string; hashAlgorithm: WebCryptoHash; saltValue: Uint8Array;
}
interface AgilePasswordEncryptor extends AgileKeyData {
	spinCount: number;
	encryptedVerifierHashInput: Uint8Array;
	encryptedVerifierHashValue: Uint8Array;
	encryptedKeyValue: Uint8Array;
}
interface StandardDescriptor {
	keyBits: number; salt: Uint8Array; encryptedVerifier: Uint8Array;
	verifierHashSize: number; encryptedVerifierHash: Uint8Array;
}

const NONE_RESULT: EncryptionDetectionResult = { isEncrypted: false, scheme: "none", decryptable: false };
const utf8Decoder = new TextDecoder("utf-8");
let domParser: DOMParser | null = null;

const encRes = (scheme: EncryptionScheme, decryptable: boolean, detail: string, extra?: Partial<EncryptionDetectionResult>): EncryptionDetectionResult =>
	({ isEncrypted: true, scheme, decryptable, detail, ...extra });
const failUnsupported = (format: DocFormat, msg: string): never => { throw new PasswordRequiredError(format, "unsupported-encryption", msg); };

export function isCfbContainer(bytes: Uint8Array): boolean {
	if (bytes.byteLength < CFB_SIGNATURE.length) return false;
	for (let i = 0; i < CFB_SIGNATURE.length; i++) if (bytes[i] !== CFB_SIGNATURE[i]) return false;
	return true;
}
export function isZipContainer(bytes: Uint8Array): boolean {
	if (bytes.byteLength < 4) return false;
	const magic = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).getUint32(0, true);
	return magic === 0x04034b50 || magic === 0x06054b50 || magic === 0x08074b50;
}
const toBuf = (b: Uint8Array): ArrayBuffer =>
	b.byteOffset === 0 && b.byteLength === b.buffer.byteLength && b.buffer instanceof ArrayBuffer ? b.buffer : b.slice().buffer;
const readCfb = (bytes: Uint8Array): CFB.CFB$Container | null => { try { return CFB.read(bytes, { type: "array" }); } catch { return null; } };
const getEncStreams = (c: CFB.CFB$Container): { info: Uint8Array | null; pkg: Uint8Array | null } =>
	({ info: findCfbStream(c, "/EncryptionInfo"), pkg: findCfbStream(c, "/EncryptedPackage") });

function findCfbStream(container: CFB.CFB$Container, path: string): Uint8Array | null {
	const toU8 = (c: CFB.CFB$Blob): Uint8Array => (c instanceof Uint8Array ? c : Uint8Array.from(c));
	const direct = CFB.find(container, path);
	if (direct?.type === 2) return toU8(direct.content);
	const target = path.replace(/^\/+/, "").toLowerCase();
	for (let i = 0; i < container.FullPaths.length; i++) {
		const norm = (container.FullPaths[i] ?? "").replace(/^Root Entry\//i, "").replace(/^\/+/, "").toLowerCase();
		const entry = container.FileIndex[i];
		if (entry?.type === 2 && (norm === target || entry.name.toLowerCase() === target)) return toU8(entry.content);
	}
	return null;
}

const decodeBase64 = (b64: string): Uint8Array => Uint8Array.from(atob(b64.replace(/\s+/g, "")), (c) => c.charCodeAt(0) & 0xff);
function encodeUtf16Le(text: string): Uint8Array {
	const out = new Uint8Array(text.length * 2);
	for (let i = 0; i < text.length; i++) { const c = text.charCodeAt(i); out[i * 2] = c & 0xff; out[i * 2 + 1] = (c >>> 8) & 0xff; }
	return out;
}
function concatBytes(...arrays: readonly Uint8Array[]): Uint8Array {
	const out = new Uint8Array(arrays.reduce((s, a) => s + a.byteLength, 0));
	for (let off = 0, i = 0; i < arrays.length; i++) { const a = arrays[i]; if (a) { out.set(a, off); off += a.byteLength; } }
	return out;
}
function resizeBytes(src: Uint8Array, len: number, padByte: number): Uint8Array {
	const out = new Uint8Array(len);
	if (src.byteLength >= len) out.set(src.subarray(0, len), 0); else { out.set(src, 0); out.fill(padByte, src.byteLength); }
	return out;
}
function constTimeEq(a: Uint8Array, b: Uint8Array): boolean {
	if (a.byteLength !== b.byteLength) return false;
	let diff = 0;
	for (let i = 0; i < a.byteLength; i++) diff |= (a[i] ?? 0) ^ (b[i] ?? 0);
	return diff === 0;
}

const SHA256_K = new Int32Array([
	0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
	0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
	0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
	0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
	0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
	0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
	0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
	0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2,
]);
const SHA1_W = new Int32Array(80);
const SHA256_W = new Int32Array(64);
const SHA_BLOCK = new Uint8Array(64);

function writeBe32(dst: Uint8Array, off: number, val: number): void {
	dst[off] = (val >>> 24) & 0xff;
	dst[off + 1] = (val >>> 16) & 0xff;
	dst[off + 2] = (val >>> 8) & 0xff;
	dst[off + 3] = val & 0xff;
}

function sha1Into(data: Uint8Array, out: Uint8Array): void {
	let h0 = 0x67452301 | 0;
	let h1 = 0xefcdab89 | 0;
	let h2 = 0x98badcfe | 0;
	let h3 = 0x10325476 | 0;
	let h4 = 0xc3d2e1f0 | 0;
	const w = SHA1_W;

	const compress = (src: Uint8Array, off: number): void => {
		for (let i = 0; i < 16; i++) {
			const j = off + (i << 2);
			w[i] = ((src[j] ?? 0) << 24) | ((src[j + 1] ?? 0) << 16) | ((src[j + 2] ?? 0) << 8) | (src[j + 3] ?? 0);
		}
		for (let i = 16; i < 80; i++) {
			const t = w[i - 3]! ^ w[i - 8]! ^ w[i - 14]! ^ w[i - 16]!;
			w[i] = (t << 1) | (t >>> 31);
		}
		let a = h0, b = h1, c = h2, d = h3, e = h4;
		for (let i = 0; i < 80; i++) {
			let f: number;
			let k: number;
			if (i < 20) { f = (b & c) | (~b & d); k = 0x5a827999; }
			else if (i < 40) { f = b ^ c ^ d; k = 0x6ed9eba1; }
			else if (i < 60) { f = (b & c) | (b & d) | (c & d); k = 0x8f1bbcdc; }
			else { f = b ^ c ^ d; k = 0xca62c1d6; }
			const temp = (((a << 5) | (a >>> 27)) + f + e + k + w[i]!) | 0;
			e = d; d = c; c = (b << 30) | (b >>> 2); b = a; a = temp;
		}
		h0 = (h0 + a) | 0; h1 = (h1 + b) | 0; h2 = (h2 + c) | 0; h3 = (h3 + d) | 0; h4 = (h4 + e) | 0;
	};

	const len = data.byteLength;
	let off = 0;
	for (; off + 64 <= len; off += 64) compress(data, off);
	const rem = len - off;
	SHA_BLOCK.fill(0);
	if (rem > 0) SHA_BLOCK.set(data.subarray(off), 0);
	SHA_BLOCK[rem] = 0x80;
	if (rem >= 56) {
		compress(SHA_BLOCK, 0);
		SHA_BLOCK.fill(0);
	}
	writeBe32(SHA_BLOCK, 56, Math.floor(len / 0x20000000) >>> 0);
	writeBe32(SHA_BLOCK, 60, (len << 3) >>> 0);
	compress(SHA_BLOCK, 0);
	writeBe32(out, 0, h0); writeBe32(out, 4, h1); writeBe32(out, 8, h2); writeBe32(out, 12, h3); writeBe32(out, 16, h4);
}

function sha256Into(data: Uint8Array, out: Uint8Array): void {
	let h0 = 0x6a09e667 | 0;
	let h1 = 0xbb67ae85 | 0;
	let h2 = 0x3c6ef372 | 0;
	let h3 = 0xa54ff53a | 0;
	let h4 = 0x510e527f | 0;
	let h5 = 0x9b05688c | 0;
	let h6 = 0x1f83d9ab | 0;
	let h7 = 0x5be0cd19 | 0;
	const w = SHA256_W;

	const compress = (src: Uint8Array, off: number): void => {
		for (let i = 0; i < 16; i++) {
			const j = off + (i << 2);
			w[i] = ((src[j] ?? 0) << 24) | ((src[j + 1] ?? 0) << 16) | ((src[j + 2] ?? 0) << 8) | (src[j + 3] ?? 0);
		}
		for (let i = 16; i < 64; i++) {
			const w15 = w[i - 15]!;
			const s0 = ((w15 >>> 7) | (w15 << 25)) ^ ((w15 >>> 18) | (w15 << 14)) ^ (w15 >>> 3);
			const w2 = w[i - 2]!;
			const s1 = ((w2 >>> 17) | (w2 << 15)) ^ ((w2 >>> 19) | (w2 << 13)) ^ (w2 >>> 10);
			w[i] = (w[i - 16]! + s0 + w[i - 7]! + s1) | 0;
		}
		let a = h0, b = h1, c = h2, d = h3, e = h4, f = h5, g = h6, h = h7;
		for (let i = 0; i < 64; i++) {
			const S1 = ((e >>> 6) | (e << 26)) ^ ((e >>> 11) | (e << 21)) ^ ((e >>> 25) | (e << 7));
			const ch = (e & f) ^ (~e & g);
			const temp1 = (h + S1 + ch + SHA256_K[i]! + w[i]!) | 0;
			const S0 = ((a >>> 2) | (a << 30)) ^ ((a >>> 13) | (a << 19)) ^ ((a >>> 22) | (a << 10));
			const maj = (a & b) ^ (a & c) ^ (b & c);
			const temp2 = (S0 + maj) | 0;
			h = g; g = f; f = e; e = (d + temp1) | 0;
			d = c; c = b; b = a; a = (temp1 + temp2) | 0;
		}
		h0 = (h0 + a) | 0; h1 = (h1 + b) | 0; h2 = (h2 + c) | 0; h3 = (h3 + d) | 0;
		h4 = (h4 + e) | 0; h5 = (h5 + f) | 0; h6 = (h6 + g) | 0; h7 = (h7 + h) | 0;
	};

	const len = data.byteLength;
	let off = 0;
	for (; off + 64 <= len; off += 64) compress(data, off);
	const rem = len - off;
	SHA_BLOCK.fill(0);
	if (rem > 0) SHA_BLOCK.set(data.subarray(off), 0);
	SHA_BLOCK[rem] = 0x80;
	if (rem >= 56) {
		compress(SHA_BLOCK, 0);
		SHA_BLOCK.fill(0);
	}
	writeBe32(SHA_BLOCK, 56, Math.floor(len / 0x20000000) >>> 0);
	writeBe32(SHA_BLOCK, 60, (len << 3) >>> 0);
	compress(SHA_BLOCK, 0);
	writeBe32(out, 0, h0); writeBe32(out, 4, h1); writeBe32(out, 8, h2); writeBe32(out, 12, h3);
	writeBe32(out, 16, h4); writeBe32(out, 20, h5); writeBe32(out, 24, h6); writeBe32(out, 28, h7);
}

/** Synchronous FIPS 180-4 SHA-1 digest for hot-path OOXML key derivation. */
export function sha1Sync(data: Uint8Array): Uint8Array {
	const out = new Uint8Array(20);
	sha1Into(data, out);
	return out;
}

/** Synchronous FIPS 180-4 SHA-256 digest for hot-path OOXML key derivation. */
export function sha256Sync(data: Uint8Array): Uint8Array {
	const out = new Uint8Array(32);
	sha256Into(data, out);
	return out;
}

const digestBytes = async (subtle: SubtleCrypto, alg: WebCryptoHash, data: Uint8Array): Promise<Uint8Array> =>
	alg === "SHA-1" ? sha1Sync(data) : alg === "SHA-256" ? sha256Sync(data) : new Uint8Array(await subtle.digest(alg, toBuf(data)));

async function importAesKey(subtle: SubtleCrypto, rawKey: Uint8Array, format: DocFormat): Promise<CryptoKey> {
	try {
		return await subtle.importKey("raw", toBuf(rawKey), { name: "AES-CBC" }, false, ["encrypt", "decrypt"]);
	} catch {
		return failUnsupported(format, `AES-${rawKey.byteLength * 8} is not supported by Web Crypto.`);
	}
}

async function aesEncryptBlock(subtle: SubtleCrypto, key: CryptoKey, block16: Uint8Array): Promise<Uint8Array> {
	const enc = new Uint8Array(
		await subtle.encrypt({ name: "AES-CBC", iv: new ArrayBuffer(AES_BLOCK) }, key, toBuf(block16))
	);
	return enc.subarray(0, AES_BLOCK);
}

async function aesCbcDecryptNoPad(
	subtle: SubtleCrypto, key: CryptoKey, iv: Uint8Array, ct: Uint8Array
): Promise<Uint8Array> {
	if (ct.byteLength === 0) return new Uint8Array(0);
	if (ct.byteLength % AES_BLOCK !== 0) throw new Error("AES-CBC ciphertext must be a multiple of 16 bytes.");
	const last = ct.subarray(ct.byteLength - AES_BLOCK);
	const padIn = new Uint8Array(AES_BLOCK);
	for (let i = 0; i < AES_BLOCK; i++) padIn[i] = (last[i] ?? 0) ^ AES_BLOCK;
	const synthPad = await aesEncryptBlock(subtle, key, padIn);
	return new Uint8Array(
		await subtle.decrypt({ name: "AES-CBC", iv: toBuf(iv) }, key, toBuf(concatBytes(ct, synthPad)))
	);
}

async function aesEcbDecryptNoPad(subtle: SubtleCrypto, key: CryptoKey, ct: Uint8Array): Promise<Uint8Array> {
	if (ct.byteLength === 0) return new Uint8Array(0);
	const plain = await aesCbcDecryptNoPad(subtle, key, new Uint8Array(AES_BLOCK), ct);
	for (let i = AES_BLOCK; i < plain.byteLength; i++) plain[i] = (plain[i] ?? 0) ^ (ct[i - AES_BLOCK] ?? 0);
	return plain;
}

async function aesDecryptNoPad(
	subtle: SubtleCrypto, key: CryptoKey, iv: Uint8Array, ct: Uint8Array, chaining: string
): Promise<Uint8Array> {
	if (chaining === "ChainingModeCBC") return aesCbcDecryptNoPad(subtle, key, iv, ct);
	if (chaining !== "ChainingModeCFB") throw new Error(`Unsupported cipher chaining mode: ${chaining}`);
	if (ct.byteLength === 0) return new Uint8Array(0);
	const out = new Uint8Array(ct.byteLength);
	let fb = iv.slice(0, AES_BLOCK);
	for (let off = 0; off < ct.byteLength; off += AES_BLOCK) {
		const ks = await aesEncryptBlock(subtle, key, fb);
		const n = Math.min(AES_BLOCK, ct.byteLength - off);
		const nextFb = new Uint8Array(AES_BLOCK);
		for (let i = 0; i < n; i++) {
			const c = ct[off + i] ?? 0;
			out[off + i] = c ^ (ks[i] ?? 0);
			nextFb[i] = c;
		}
		fb = nextFb;
	}
	return out;
}

function findLocal(root: Document | Element, name: string): Element | null {
	const els = root.getElementsByTagName("*");
	for (let i = 0; i < els.length; i++) if (els[i]?.localName === name) return els[i] ?? null;
	return null;
}

function parseAgileKeyAttrs(el: Element, label: string, format: DocFormat): AgileKeyData {
	const rawHash = el.getAttribute("hashAlgorithm") ?? "";
	const hashAlgorithm = HASH_MAP[rawHash.trim().toUpperCase().replace(/[^A-Z0-9]/g, "")] ?? null;
	const cipherAlgorithm = el.getAttribute("cipherAlgorithm") ?? "";
	const cipherChaining = el.getAttribute("cipherChaining") ?? "";
	if (!hashAlgorithm || cipherAlgorithm !== "AES" || (cipherChaining !== "ChainingModeCBC" && cipherChaining !== "ChainingModeCFB")) {
		failUnsupported(format, `Unsupported Agile ${label} (${cipherAlgorithm}/${cipherChaining}/${rawHash || "unknown"}).`);
	}
	const intA = (n: string): number => Number.parseInt(el.getAttribute(n) ?? "", 10);
	const blockSize = intA("blockSize");
	const keyBits = intA("keyBits");
	if (blockSize !== AES_BLOCK || !VALID_KEY_BITS.has(keyBits)) {
		failUnsupported(format, "Unsupported AES key size or block size in Agile EncryptionInfo.");
	}
	return {
		saltSize: intA("saltSize"), blockSize, keyBits, hashSize: intA("hashSize"),
		cipherAlgorithm, cipherChaining, hashAlgorithm: hashAlgorithm!,
		saltValue: decodeBase64(el.getAttribute("saltValue") ?? ""),
	};
}

function parseAgileXml(encInfo: Uint8Array, format: DocFormat): { keyData: AgileKeyData; pe: AgilePasswordEncryptor } {
	const xml = utf8Decoder.decode(encInfo.subarray(8)).replace(/\0+$/g, "").trim();
	const doc = (domParser ??= new DOMParser()).parseFromString(xml, "application/xml");
	if (doc.getElementsByTagName("parsererror").length > 0) {
		throw new CorruptedDocumentError("Malformed Agile EncryptionInfo XML.", format);
	}
	const keyDataEl = findLocal(doc, "keyData");
	if (!keyDataEl) throw new CorruptedDocumentError("Missing keyData element in Agile EncryptionInfo.", format);
	const keyData = parseAgileKeyAttrs(keyDataEl, "keyData", format);

	let encKeyEl: Element | null = null;
	const all = doc.getElementsByTagName("*");
	for (let i = 0; i < all.length; i++) {
		const el = all[i];
		if (el?.localName === "keyEncryptor" && el.getAttribute("uri") === PASSWORD_KEY_URI) {
			encKeyEl = findLocal(el, "encryptedKey");
			if (encKeyEl) break;
		}
	}
	if (!encKeyEl) failUnsupported(format, "No password keyEncryptor found in Agile EncryptionInfo.");

	const spinCount = Number.parseInt(encKeyEl!.getAttribute("spinCount") ?? "", 10);
	if (!Number.isFinite(spinCount) || spinCount < 0 || spinCount > MAX_SPIN) {
		failUnsupported(format, `Unsupported Agile spinCount (${String(spinCount)}).`);
	}
	const base = parseAgileKeyAttrs(encKeyEl!, "password encryptor", format);
	return {
		keyData,
		pe: {
			...base,
			spinCount,
			encryptedVerifierHashInput: decodeBase64(encKeyEl!.getAttribute("encryptedVerifierHashInput") ?? ""),
			encryptedVerifierHashValue: decodeBase64(encKeyEl!.getAttribute("encryptedVerifierHashValue") ?? ""),
			encryptedKeyValue: decodeBase64(encKeyEl!.getAttribute("encryptedKeyValue") ?? ""),
		},
	};
}

function parseStandardInfo(encInfo: Uint8Array, format: DocFormat): StandardDescriptor {
	if (encInfo.byteLength < 44) throw new CorruptedDocumentError("Truncated Standard EncryptionInfo stream.", format);
	const v = new DataView(encInfo.buffer, encInfo.byteOffset, encInfo.byteLength);
	const flags = v.getUint32(4, true);
	const hdrSize = v.getUint32(8, true);
	const vOff = 12 + hdrSize;
	if (hdrSize < 32 || vOff + 72 > encInfo.byteLength) {
		throw new CorruptedDocumentError("Invalid header or verifier size in Standard EncryptionInfo.", format);
	}
	const algId = v.getUint32(20, true);
	const algHash = v.getUint32(24, true);
	if (algId === ALG_RC4 || (algId === 0 && (flags & 0x20) === 0)) {
		failUnsupported(format, "Legacy RC4 CryptoAPI OOXML encryption is not supported.");
	}
	const keyBits = v.getUint32(28, true) || (algId === ALG_AES_192 ? 192 : algId === ALG_AES_256 ? 256 : 128);
	const isAes = algId === 0 || algId === ALG_AES_128 || algId === ALG_AES_192 || algId === ALG_AES_256;
	if (!isAes || !VALID_KEY_BITS.has(keyBits)) {
		failUnsupported(format, `Unsupported Standard cipher (algId=0x${algId.toString(16)}, keyBits=${keyBits}).`);
	}
	if (algHash !== 0 && algHash !== ALG_SHA1) {
		failUnsupported(format, `Unsupported Standard hash algorithm (algIdHash=0x${algHash.toString(16)}).`);
	}
	const saltSize = v.getUint32(vOff, true);
	if (saltSize !== 16) throw new CorruptedDocumentError(`Unexpected Standard salt size (${saltSize}).`, format);
	return {
		keyBits,
		salt: encInfo.slice(vOff + 4, vOff + 20),
		encryptedVerifier: encInfo.slice(vOff + 20, vOff + 36),
		verifierHashSize: v.getUint32(vOff + 36, true),
		encryptedVerifierHash: encInfo.slice(vOff + 40, vOff + 72),
	};
}

function inspectLegacy(container: CFB.CFB$Container): EncryptionDetectionResult | null {
	const word = findCfbStream(container, "/WordDocument");
	if (word && word.byteLength >= 12) {
		const flags = new DataView(word.buffer, word.byteOffset, word.byteLength).getUint16(0x0a, true);
		if ((flags & 0x0100) !== 0) {
			const xor = (flags & 0x8000) !== 0;
			return encRes("legacy-word-encrypted", false, xor ? "Legacy Word XOR obfuscation." : "Legacy Word RC4/CryptoAPI encryption.", {
				cipherAlgorithm: xor ? "XOR" : "RC4/CryptoAPI",
			});
		}
	}
	const wb = findCfbStream(container, "/Workbook") ?? findCfbStream(container, "/Book");
	if (wb && wb.byteLength >= 4) {
		const v = new DataView(wb.buffer, wb.byteOffset, wb.byteLength);
		for (let off = 0; off + 4 <= wb.byteLength; ) {
			const id = v.getUint16(off, true);
			const len = v.getUint16(off + 2, true);
			off += 4;
			if (off + len > wb.byteLength || id === 0x000a) break;
			if (id === 0x002f) {
				const xor = (len >= 2 ? v.getUint16(off, true) : 1) === 0;
				return encRes("legacy-excel-encrypted", false, xor ? "Legacy Excel XOR (FILEPASS)." : "Legacy Excel RC4/CryptoAPI (FILEPASS).", {
					cipherAlgorithm: xor ? "XOR" : "RC4/CryptoAPI",
				});
			}
			off += len;
		}
	}
	const ppt = findCfbStream(container, "/Current User");
	if (ppt && ppt.byteLength >= 16 && new DataView(ppt.buffer, ppt.byteOffset, ppt.byteLength).getUint32(12, true) === 0xf3d1c4df) {
		return encRes("legacy-ppt-encrypted", false, "Legacy PowerPoint binary encryption detected.", { cipherAlgorithm: "RC4/CryptoAPI" });
	}
	return null;
}

export function detectOfficeEncryption(bytes: Uint8Array): EncryptionDetectionResult {
	if (!isCfbContainer(bytes)) return { ...NONE_RESULT };
	const container = readCfb(bytes);
	if (!container) return { ...NONE_RESULT };
	const { info: encInfo, pkg: encPkg } = getEncStreams(container);
	if (encInfo && encPkg) {
		if (encInfo.byteLength < 8) return encRes("unknown-encrypted", false, "Truncated EncryptionInfo stream.");
		const v = new DataView(encInfo.buffer, encInfo.byteOffset, encInfo.byteLength);
		const [major, minor, flags] = [v.getUint16(0, true), v.getUint16(2, true), v.getUint32(4, true)];
		if (major === 4 && minor === 4) {
			const res = encRes("ooxml-agile", true, "ECMA-376 Agile Encryption detected.");
			try {
				const { keyData: kd } = parseAgileXml(encInfo, "docx");
				Object.assign(res, { cipherAlgorithm: kd.cipherAlgorithm, hashAlgorithm: kd.hashAlgorithm, keyBits: kd.keyBits });
			} catch { res.decryptable = false; }
			return res;
		}
		if ((major === 2 || major === 3 || major === 4) && minor === 2) {
			if (encInfo.byteLength < 32) return encRes("ooxml-standard", false, "Truncated Standard EncryptionInfo header.");
			const algId = v.getUint32(20, true), keyBits = v.getUint32(28, true) || 128;
			const isRc4 = algId === ALG_RC4 || (algId === 0 && (flags & 0x20) === 0);
			return isRc4
				? encRes("ooxml-rc4", false, "OOXML RC4 CryptoAPI encryption detected.", { cipherAlgorithm: "RC4", hashAlgorithm: "SHA-1", keyBits })
				: encRes("ooxml-standard", true, "ECMA-376 Standard AES Encryption detected.", { cipherAlgorithm: "AES", hashAlgorithm: "SHA-1", keyBits });
		}
		if ((major === 3 || major === 4) && minor === 3) return encRes("ooxml-extensible", false, "ECMA-376 Extensible Encryption detected.");
		if (major === 1 && minor === 1) return encRes("ooxml-rc4", false, "Legacy Office RC4 encryption detected.", { cipherAlgorithm: "RC4" });
		return encRes("unknown-encrypted", false, `Unknown EncryptionInfo version ${major}.${minor}.`);
	}
	return inspectLegacy(container) ?? { ...NONE_RESULT };
}

export const detectOoxmlEncryption = (bytes: Uint8Array): EncryptionDetectionResult => detectOfficeEncryption(bytes);

export function assertNotEncrypted(bytes: Uint8Array, format: DocFormat = "docx"): void {
	const d = detectOfficeEncryption(bytes);
	if (d.isEncrypted) {
		throw new PasswordRequiredError(format, d.decryptable ? "missing" : "unsupported-encryption", d.detail ?? `Encrypted ${format} document (${d.scheme}).`);
	}
}

async function spinHash(
	subtle: SubtleCrypto, alg: WebCryptoHash, password: string, salt: Uint8Array, spins: number
): Promise<Uint8Array> {
	const init = concatBytes(salt, encodeUtf16Le(password));
	if (alg === "SHA-1" || alg === "SHA-256") {
		const hashInto = alg === "SHA-1" ? sha1Into : sha256Into;
		const hash = new Uint8Array(alg === "SHA-1" ? 20 : 32);
		hashInto(init, hash);
		const iterBuf = new Uint8Array(4 + hash.byteLength);
		const iterView = new DataView(iterBuf.buffer);
		for (let i = 0; i < spins; i++) {
			iterView.setUint32(0, i, true);
			iterBuf.set(hash, 4);
			hashInto(iterBuf, hash);
		}
		return hash;
	}
	let hash = await digestBytes(subtle, alg, init);
	const iterBuf = new Uint8Array(4 + hash.byteLength);
	const iterView = new DataView(iterBuf.buffer);
	for (let i = 0; i < spins; i++) {
		iterView.setUint32(0, i, true);
		iterBuf.set(hash, 4);
		hash = await digestBytes(subtle, alg, iterBuf);
	}
	return hash;
}

function extractPayload(encPkg: Uint8Array, format: DocFormat): { size: number; ct: Uint8Array } {
	if (encPkg.byteLength < 8) throw new CorruptedDocumentError("Truncated EncryptedPackage stream.", format);
	const v = new DataView(encPkg.buffer, encPkg.byteOffset, encPkg.byteLength);
	const size = v.getUint32(4, true) * 0x100000000 + v.getUint32(0, true);
	const ct = encPkg.subarray(8);
	if (size > ct.byteLength) throw new CorruptedDocumentError("EncryptedPackage size exceeds ciphertext length.", format);
	return { size, ct };
}

async function decryptAgile(
	subtle: SubtleCrypto, encInfo: Uint8Array, encPkg: Uint8Array, password: string, format: DocFormat
): Promise<Uint8Array> {
	const { keyData, pe } = parseAgileXml(encInfo, format);
	const pwHash = await spinHash(subtle, pe.hashAlgorithm, password, pe.saltValue, pe.spinCount);
	const derive = async (blk: Uint8Array): Promise<CryptoKey> =>
		importAesKey(subtle, resizeBytes(await digestBytes(subtle, pe.hashAlgorithm, concatBytes(pwHash, blk)), pe.keyBits / 8, 0x36), format);

	const pIv = resizeBytes(pe.saltValue, pe.blockSize, 0x36);
	const [kIn, kVal, kKey] = await Promise.all([derive(BLOCK_KEY_VERIFIER_IN), derive(BLOCK_KEY_VERIFIER_VAL), derive(BLOCK_KEY_ENC_KEY)]);
	const [decIn, decVal] = await Promise.all([
		aesDecryptNoPad(subtle, kIn, pIv, pe.encryptedVerifierHashInput, pe.cipherChaining),
		aesDecryptNoPad(subtle, kVal, pIv, pe.encryptedVerifierHashValue, pe.cipherChaining),
	]);

	const expected = decVal.subarray(0, pe.hashSize);
	const trimmed = decIn.subarray(0, Math.min(pe.saltSize, decIn.byteLength));
	let ok = constTimeEq((await digestBytes(subtle, pe.hashAlgorithm, trimmed)).subarray(0, expected.byteLength), expected);
	if (!ok && trimmed.byteLength !== decIn.byteLength) {
		ok = constTimeEq((await digestBytes(subtle, pe.hashAlgorithm, decIn)).subarray(0, expected.byteLength), expected);
	}
	if (!ok) throw new PasswordRequiredError(format, "incorrect", "Incorrect password for Agile-encrypted OOXML document.");

	const decKey = await aesDecryptNoPad(subtle, kKey, pIv, pe.encryptedKeyValue, pe.cipherChaining);
	const secretKey = await importAesKey(subtle, decKey.subarray(0, keyData.keyBits / 8), format);
	const { size, ct } = extractPayload(encPkg, format);

	const out = new Uint8Array(size);
	const ivIn = new Uint8Array(keyData.saltValue.byteLength + 4);
	ivIn.set(keyData.saltValue, 0);
	const ivView = new DataView(ivIn.buffer);
	for (let off = 0, seg = 0, w = 0; off < ct.byteLength && w < size; off += AGILE_SEGMENT, seg++) {
		const rem = size - w;
		const segLen = rem < AGILE_SEGMENT ? Math.ceil(rem / keyData.blockSize) * keyData.blockSize : AGILE_SEGMENT;
		ivView.setUint32(keyData.saltValue.byteLength, seg, true);
		const segIv = resizeBytes(await digestBytes(subtle, keyData.hashAlgorithm, ivIn), keyData.blockSize, 0x36);
		const plain = await aesDecryptNoPad(subtle, secretKey, segIv, ct.subarray(off, Math.min(off + segLen, ct.byteLength)), keyData.cipherChaining);
		const n = Math.min(plain.byteLength, rem);
		out.set(plain.subarray(0, n), w);
		w += n;
	}
	return out;
}

async function decryptStandard(
	subtle: SubtleCrypto, encInfo: Uint8Array, encPkg: Uint8Array, password: string, format: DocFormat
): Promise<Uint8Array> {
	const d = parseStandardInfo(encInfo, format);
	const hFinal = await digestBytes(subtle, "SHA-1", concatBytes(await spinHash(subtle, "SHA-1", password, d.salt, STD_SPIN), new Uint8Array(4)));
	const xorPad = (fill: number): Uint8Array => {
		const buf = new Uint8Array(64).fill(fill);
		for (let i = 0; i < hFinal.byteLength; i++) buf[i] = (buf[i] ?? 0) ^ (hFinal[i] ?? 0);
		return buf;
	};
	const [x1, x2] = await Promise.all([digestBytes(subtle, "SHA-1", xorPad(0x36)), digestBytes(subtle, "SHA-1", xorPad(0x5c))]);
	const aesKey = await importAesKey(subtle, concatBytes(x1, x2).subarray(0, d.keyBits / 8), format);
	const [decV, decH] = await Promise.all([
		aesEcbDecryptNoPad(subtle, aesKey, d.encryptedVerifier),
		aesEcbDecryptNoPad(subtle, aesKey, d.encryptedVerifierHash),
	]);
	const computed = await digestBytes(subtle, "SHA-1", decV);
	const hLen = Math.min(d.verifierHashSize, decH.byteLength);
	if (!constTimeEq(computed.subarray(0, hLen), decH.subarray(0, hLen))) {
		throw new PasswordRequiredError(format, "incorrect", "Incorrect password for Standard-encrypted OOXML document.");
	}
	const { size, ct } = extractPayload(encPkg, format);
	const aligned = Math.ceil(size / AES_BLOCK) * AES_BLOCK;
	return (await aesEcbDecryptNoPad(subtle, aesKey, ct.subarray(0, Math.min(ct.byteLength, aligned)))).subarray(0, size);
}

/** Decrypts a password-protected ECMA-376 OOXML Agile or Standard package via Web Crypto. */
export async function decryptOoxmlPackage(bytes: Uint8Array, password: string, format: DocFormat = "docx"): Promise<Uint8Array> {
	if (!isCfbContainer(bytes)) {
		if (isZipContainer(bytes)) return bytes;
		throw new CorruptedDocumentError("Document is neither an encrypted CFB container nor a valid OOXML ZIP archive.", format);
	}
	const container = readCfb(bytes);
	if (!container) throw new CorruptedDocumentError("Failed to parse CFB container.", format);
	const { info: encInfo, pkg: encPkg } = getEncStreams(container);
	if (!encInfo || !encPkg) {
		const legacy = inspectLegacy(container);
		if (legacy?.isEncrypted) failUnsupported(format, legacy.detail ?? "Unsupported legacy binary encryption.");
		throw new CorruptedDocumentError("CFB container missing EncryptionInfo/EncryptedPackage streams.", format);
	}
	if (encInfo.byteLength < 8) throw new CorruptedDocumentError("Truncated EncryptionInfo stream.", format);
	const subtle = typeof crypto !== "undefined" ? crypto.subtle : undefined;
	if (!subtle) failUnsupported(format, "Web Crypto SubtleCrypto API is unavailable.");
	const v = new DataView(encInfo.buffer, encInfo.byteOffset, encInfo.byteLength);
	const [major, minor] = [v.getUint16(0, true), v.getUint16(2, true)];
	if (major === 4 && minor === 4) return decryptAgile(subtle!, encInfo, encPkg, password, format);
	if ((major === 2 || major === 3 || major === 4) && minor === 2) return decryptStandard(subtle!, encInfo, encPkg, password, format);
	return failUnsupported(format, `Unsupported OOXML encryption version ${major}.${minor}.`);
}
