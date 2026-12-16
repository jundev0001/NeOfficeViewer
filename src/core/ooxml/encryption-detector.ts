import * as CFB from "cfb";
import {
	CorruptedDocumentError,
	PasswordRequiredError,
	type OfficeExtension,
	type OfficeFormatFamily,
} from "../../contracts/types";

export const CFB_SIGNATURE: readonly number[] = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

const CFB_ENTRY_TYPE_STREAM = 2;

const ZIP_LOCAL_HEADER_MAGIC = 0x04034b50;
const ZIP_EOCD_MAGIC = 0x06054b50;
const ZIP_SPANNED_MAGIC = 0x08074b50;

const BLOCK_KEY_VERIFIER_HASH_INPUT = new Uint8Array([
	0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79,
]);
const BLOCK_KEY_VERIFIER_HASH_VALUE = new Uint8Array([
	0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e,
]);
const BLOCK_KEY_ENCRYPTED_KEY_VALUE = new Uint8Array([
	0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6,
]);

const PASSWORD_KEY_ENCRYPTOR_URI =
	"http://schemas.microsoft.com/office/2006/keyEncryptor/password";

const AES_BLOCK_SIZE = 16;
const AGILE_SEGMENT_SIZE = 4096;
const STANDARD_SPIN_COUNT = 50_000;
const MAX_SAFE_SPIN_COUNT = 10_000_000;

const ALG_ID_RC4 = 0x00006801;
const ALG_ID_AES_128 = 0x0000660e;
const ALG_ID_AES_192 = 0x0000660f;
const ALG_ID_AES_256 = 0x00006610;
const ALG_ID_SHA1 = 0x00008004;

const STANDARD_FLAG_AES = 0x00000020;

const PPT_ENCRYPTED_HEADER_TOKEN = 0xf3d1c4df;
const BIFF_RECORD_EOF = 0x000a;
const BIFF_RECORD_FILEPASS = 0x002f;

export type EncryptionScheme =
	| "none"
	| "ooxml-agile"
	| "ooxml-standard"
	| "ooxml-extensible"
	| "ooxml-rc4"
	| "legacy-word-encrypted"
	| "legacy-excel-encrypted"
	| "legacy-ppt-encrypted"
	| "unknown-encrypted";

export interface EncryptionDetectionResult {
	isEncrypted: boolean;
	scheme: EncryptionScheme;
	decryptable: boolean;
	cipherAlgorithm?: string;
	hashAlgorithm?: string;
	keyBits?: number;
	detail?: string;
}

type SupportedWebCryptoHash = "SHA-1" | "SHA-256" | "SHA-384" | "SHA-512";

interface AgileKeyData {
	saltSize: number;
	blockSize: number;
	keyBits: number;
	hashSize: number;
	cipherAlgorithm: string;
	cipherChaining: string;
	hashAlgorithm: SupportedWebCryptoHash;
	saltValue: Uint8Array;
}

interface AgilePasswordKeyEncryptor {
	spinCount: number;
	saltSize: number;
	blockSize: number;
	keyBits: number;
	hashSize: number;
	cipherAlgorithm: string;
	cipherChaining: string;
	hashAlgorithm: SupportedWebCryptoHash;
	saltValue: Uint8Array;
	encryptedVerifierHashInput: Uint8Array;
	encryptedVerifierHashValue: Uint8Array;
	encryptedKeyValue: Uint8Array;
}

interface StandardEncryptionDescriptor {
	keyBits: number;
	salt: Uint8Array;
	encryptedVerifier: Uint8Array;
	verifierHashSize: number;
	encryptedVerifierHash: Uint8Array;
}

export function isCfbContainer(bytes: Uint8Array): boolean {
	if (bytes.byteLength < CFB_SIGNATURE.length) {
		return false;
	}
	for (let i = 0; i < CFB_SIGNATURE.length; i++) {
		if (bytes[i] !== CFB_SIGNATURE[i]) {
			return false;
		}
	}
	return true;
}

export function isZipContainer(bytes: Uint8Array): boolean {
	if (bytes.byteLength < 4) {
		return false;
	}
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	const magic = view.getUint32(0, true);
	return (
		magic === ZIP_LOCAL_HEADER_MAGIC ||
		magic === ZIP_EOCD_MAGIC ||
		magic === ZIP_SPANNED_MAGIC
	);
}

function toArrayBuffer(bytes: Uint8Array): ArrayBuffer {
	const copy = new ArrayBuffer(bytes.byteLength);
	new Uint8Array(copy).set(bytes);
	return copy;
}

function cfbContentToUint8Array(content: CFB.CFB$Blob): Uint8Array {
	return content instanceof Uint8Array ? content : Uint8Array.from(content);
}

function findCfbStream(container: CFB.CFB$Container, path: string): Uint8Array | null {
	const direct = CFB.find(container, path);
	if (direct && direct.type === CFB_ENTRY_TYPE_STREAM) {
		return cfbContentToUint8Array(direct.content);
	}
	const targetLower = path.replace(/^\/+/, "").toLowerCase();
	for (let i = 0; i < container.FullPaths.length; i++) {
		const fullPath = container.FullPaths[i] ?? "";
		const normalized = fullPath.replace(/^Root Entry\//i, "").replace(/^\/+/, "").toLowerCase();
		const entry = container.FileIndex[i];
		if (
			entry &&
			entry.type === CFB_ENTRY_TYPE_STREAM &&
			(normalized === targetLower || entry.name.toLowerCase() === targetLower)
		) {
			return cfbContentToUint8Array(entry.content);
		}
	}
	return null;
}

function decodeBase64(base64: string): Uint8Array {
	const cleaned = base64.replace(/\s+/g, "");
	const binary = atob(cleaned);
	const bytes = new Uint8Array(binary.length);
	for (let i = 0; i < binary.length; i++) {
		bytes[i] = binary.charCodeAt(i) & 0xff;
	}
	return bytes;
}

function encodeUtf16Le(text: string): Uint8Array {
	const bytes = new Uint8Array(text.length * 2);
	for (let i = 0; i < text.length; i++) {
		const code = text.charCodeAt(i);
		bytes[i * 2] = code & 0xff;
		bytes[i * 2 + 1] = (code >>> 8) & 0xff;
	}
	return bytes;
}

function uint32LeBytes(value: number): Uint8Array {
	const out = new Uint8Array(4);
	new DataView(out.buffer).setUint32(0, value >>> 0, true);
	return out;
}

function concatBytes(...arrays: readonly Uint8Array[]): Uint8Array {
	let total = 0;
	for (const arr of arrays) {
		total += arr.byteLength;
	}
	const out = new Uint8Array(total);
	let offset = 0;
	for (const arr of arrays) {
		out.set(arr, offset);
		offset += arr.byteLength;
	}
	return out;
}

function resizeBytes(source: Uint8Array, length: number, padByte: number): Uint8Array {
	const out = new Uint8Array(length);
	if (source.byteLength >= length) {
		out.set(source.subarray(0, length), 0);
	} else {
		out.set(source, 0);
		out.fill(padByte, source.byteLength);
	}
	return out;
}

function constantTimeEquals(a: Uint8Array, b: Uint8Array): boolean {
	if (a.byteLength !== b.byteLength) {
		return false;
	}
	let diff = 0;
	for (let i = 0; i < a.byteLength; i++) {
		diff |= (a[i] ?? 0) ^ (b[i] ?? 0);
	}
	return diff === 0;
}

function mapHashAlgorithm(name: string): SupportedWebCryptoHash | null {
	const normalized = name.trim().toUpperCase().replace(/[^A-Z0-9]/g, "");
	switch (normalized) {
		case "SHA1":
			return "SHA-1";
		case "SHA256":
			return "SHA-256";
		case "SHA384":
			return "SHA-384";
		case "SHA512":
			return "SHA-512";
		default:
			return null;
	}
}

function getSubtleCrypto(format: OfficeFormatFamily | OfficeExtension): SubtleCrypto {
	const subtle = typeof crypto !== "undefined" ? crypto.subtle : undefined;
	if (!subtle) {
		throw new PasswordRequiredError(
			format,
			"unsupported-encryption",
			"Web Crypto SubtleCrypto API is unavailable in this environment."
		);
	}
	return subtle;
}

async function digestBytes(
	subtle: SubtleCrypto,
	algorithm: SupportedWebCryptoHash,
	data: Uint8Array
): Promise<Uint8Array> {
	const digest = await subtle.digest(algorithm, toArrayBuffer(data));
	return new Uint8Array(digest);
}

async function importAesKey(
	subtle: SubtleCrypto,
	rawKey: Uint8Array,
	format: OfficeFormatFamily | OfficeExtension
): Promise<CryptoKey> {
	try {
		return await subtle.importKey(
			"raw",
			toArrayBuffer(rawKey),
			{ name: "AES-CBC" },
			false,
			["encrypt", "decrypt"]
		);
	} catch {
		throw new PasswordRequiredError(
			format,
			"unsupported-encryption",
			`AES-${rawKey.byteLength * 8} is not supported by Web Crypto in this environment.`
		);
	}
}

async function aesEncryptSingleBlock(
	subtle: SubtleCrypto,
	key: CryptoKey,
	block16: Uint8Array
): Promise<Uint8Array> {
	const encrypted = new Uint8Array(
		await subtle.encrypt(
			{ name: "AES-CBC", iv: new ArrayBuffer(AES_BLOCK_SIZE) },
			key,
			toArrayBuffer(block16)
		)
	);
	return encrypted.subarray(0, AES_BLOCK_SIZE);
}

/**
 * Decrypts block-aligned AES-CBC ciphertext without PKCS#7 padding using standard Web Crypto.
 * Appends one synthetic block that decrypts to 16 bytes of 0x10 so Web Crypto strips exactly that block.
 */
async function aesCbcDecryptNoPad(
	subtle: SubtleCrypto,
	key: CryptoKey,
	iv: Uint8Array,
	ciphertext: Uint8Array
): Promise<Uint8Array> {
	if (ciphertext.byteLength === 0) {
		return new Uint8Array(0);
	}
	if (ciphertext.byteLength % AES_BLOCK_SIZE !== 0) {
		throw new Error("AES-CBC ciphertext length must be a multiple of 16 bytes.");
	}
	const lastCipherBlock = ciphertext.subarray(ciphertext.byteLength - AES_BLOCK_SIZE);
	const padInput = new Uint8Array(AES_BLOCK_SIZE);
	for (let i = 0; i < AES_BLOCK_SIZE; i++) {
		padInput[i] = (lastCipherBlock[i] ?? 0) ^ AES_BLOCK_SIZE;
	}
	const syntheticPadBlock = await aesEncryptSingleBlock(subtle, key, padInput);
	const extended = concatBytes(ciphertext, syntheticPadBlock);
	const decrypted = await subtle.decrypt(
		{ name: "AES-CBC", iv: toArrayBuffer(iv) },
		key,
		toArrayBuffer(extended)
	);
	return new Uint8Array(decrypted);
}

/**
 * Decrypts block-aligned AES-ECB ciphertext in a single Web Crypto AES-CBC pass.
 * Since CBC decrypt produces Y_i = D_K(C_i) XOR C_{i-1} (with C_{-1} = 0), XORing Y_i with C_{i-1} yields D_K(C_i).
 */
async function aesEcbDecryptNoPad(
	subtle: SubtleCrypto,
	key: CryptoKey,
	ciphertext: Uint8Array
): Promise<Uint8Array> {
	if (ciphertext.byteLength === 0) {
		return new Uint8Array(0);
	}
	const zeroIv = new Uint8Array(AES_BLOCK_SIZE);
	const cbcPlain = await aesCbcDecryptNoPad(subtle, key, zeroIv, ciphertext);
	for (let offset = AES_BLOCK_SIZE; offset < cbcPlain.byteLength; offset++) {
		cbcPlain[offset] = (cbcPlain[offset] ?? 0) ^ (ciphertext[offset - AES_BLOCK_SIZE] ?? 0);
	}
	return cbcPlain;
}

/**
 * Decrypts block-aligned AES-CFB-128 ciphertext using Web Crypto single-block AES encryption.
 */
async function aesCfbDecryptNoPad(
	subtle: SubtleCrypto,
	key: CryptoKey,
	iv: Uint8Array,
	ciphertext: Uint8Array
): Promise<Uint8Array> {
	if (ciphertext.byteLength === 0) {
		return new Uint8Array(0);
	}
	const output = new Uint8Array(ciphertext.byteLength);
	let feedback = iv.slice(0, AES_BLOCK_SIZE);
	for (let offset = 0; offset < ciphertext.byteLength; offset += AES_BLOCK_SIZE) {
		const keystream = await aesEncryptSingleBlock(subtle, key, feedback);
		const blockLen = Math.min(AES_BLOCK_SIZE, ciphertext.byteLength - offset);
		const nextFeedback = new Uint8Array(AES_BLOCK_SIZE);
		for (let i = 0; i < blockLen; i++) {
			const c = ciphertext[offset + i] ?? 0;
			output[offset + i] = c ^ (keystream[i] ?? 0);
			nextFeedback[i] = c;
		}
		feedback = nextFeedback;
	}
	return output;
}

async function aesDecryptNoPad(
	subtle: SubtleCrypto,
	key: CryptoKey,
	iv: Uint8Array,
	ciphertext: Uint8Array,
	chainingMode: string
): Promise<Uint8Array> {
	if (chainingMode === "ChainingModeCBC") {
		return aesCbcDecryptNoPad(subtle, key, iv, ciphertext);
	}
	if (chainingMode === "ChainingModeCFB") {
		return aesCfbDecryptNoPad(subtle, key, iv, ciphertext);
	}
	throw new Error(`Unsupported cipher chaining mode: ${chainingMode}`);
}

function readUint64LeAsSafeNumber(bytes: Uint8Array, offset: number): number {
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	const low = view.getUint32(offset, true);
	const high = view.getUint32(offset + 4, true);
	return high * 0x100000000 + low;
}

function parseIntAttr(el: Element, attrName: string): number {
	const raw = el.getAttribute(attrName);
	if (raw === null) {
		return Number.NaN;
	}
	return Number.parseInt(raw, 10);
}

function findFirstElementByLocalName(root: Document | Element, localName: string): Element | null {
	const elements = root.getElementsByTagName("*");
	for (let i = 0; i < elements.length; i++) {
		const el = elements[i];
		if (el && el.localName === localName) {
			return el;
		}
	}
	return null;
}

function parseAgileEncryptionXml(
	encryptionInfo: Uint8Array,
	format: OfficeFormatFamily | OfficeExtension
): { keyData: AgileKeyData; passwordEncryptor: AgilePasswordKeyEncryptor } {
	const xmlBytes = encryptionInfo.subarray(8);
	const rawXml = new TextDecoder("utf-8").decode(xmlBytes).replace(/\0+$/g, "").trim();
	const doc = new DOMParser().parseFromString(rawXml, "application/xml");
	if (doc.getElementsByTagName("parsererror").length > 0) {
		throw new CorruptedDocumentError("Malformed Agile EncryptionInfo XML.", format);
	}

	const keyDataEl = findFirstElementByLocalName(doc, "keyData");
	if (!keyDataEl) {
		throw new CorruptedDocumentError("Missing keyData element in Agile EncryptionInfo.", format);
	}

	const keyDataHash = mapHashAlgorithm(keyDataEl.getAttribute("hashAlgorithm") ?? "");
	const keyDataCipher = keyDataEl.getAttribute("cipherAlgorithm") ?? "";
	const keyDataChaining = keyDataEl.getAttribute("cipherChaining") ?? "";
	const keyDataSaltB64 = keyDataEl.getAttribute("saltValue") ?? "";
	if (!keyDataHash || keyDataCipher !== "AES") {
		throw new PasswordRequiredError(
			format,
			"unsupported-encryption",
			`Unsupported Agile keyData algorithm (${keyDataCipher}/${keyDataEl.getAttribute("hashAlgorithm") ?? "unknown"}).`
		);
	}
	if (keyDataChaining !== "ChainingModeCBC" && keyDataChaining !== "ChainingModeCFB") {
		throw new PasswordRequiredError(
			format,
			"unsupported-encryption",
			`Unsupported Agile cipher chaining mode (${keyDataChaining}).`
		);
	}

	const keyData: AgileKeyData = {
		saltSize: parseIntAttr(keyDataEl, "saltSize"),
		blockSize: parseIntAttr(keyDataEl, "blockSize"),
		keyBits: parseIntAttr(keyDataEl, "keyBits"),
		hashSize: parseIntAttr(keyDataEl, "hashSize"),
		cipherAlgorithm: keyDataCipher,
		cipherChaining: keyDataChaining,
		hashAlgorithm: keyDataHash,
		saltValue: decodeBase64(keyDataSaltB64),
	};

	const allElements = doc.getElementsByTagName("*");
	let encryptedKeyEl: Element | null = null;
	for (let i = 0; i < allElements.length; i++) {
		const el = allElements[i];
		if (!el || el.localName !== "keyEncryptor") {
			continue;
		}
		const uri = el.getAttribute("uri") ?? "";
		if (uri === PASSWORD_KEY_ENCRYPTOR_URI) {
			encryptedKeyEl = findFirstElementByLocalName(el, "encryptedKey");
			if (encryptedKeyEl) {
				break;
			}
		}
	}

	if (!encryptedKeyEl) {
		throw new PasswordRequiredError(
			format,
			"unsupported-encryption",
			"No password keyEncryptor found in Agile EncryptionInfo."
		);
	}

	const encHash = mapHashAlgorithm(encryptedKeyEl.getAttribute("hashAlgorithm") ?? "");
	const encCipher = encryptedKeyEl.getAttribute("cipherAlgorithm") ?? "";
	const encChaining = encryptedKeyEl.getAttribute("cipherChaining") ?? "";
	const spinCount = parseIntAttr(encryptedKeyEl, "spinCount");

	if (
		!encHash ||
		encCipher !== "AES" ||
		(encChaining !== "ChainingModeCBC" && encChaining !== "ChainingModeCFB")
	) {
		throw new PasswordRequiredError(
			format,
			"unsupported-encryption",
			`Unsupported Agile password encryptor (${encCipher}/${encryptedKeyEl.getAttribute("hashAlgorithm") ?? "unknown"}).`
		);
	}
	if (!Number.isFinite(spinCount) || spinCount < 0 || spinCount > MAX_SAFE_SPIN_COUNT) {
		throw new PasswordRequiredError(
			format,
			"unsupported-encryption",
			`Unsupported Agile spinCount (${String(spinCount)}).`
		);
	}

	const passwordEncryptor: AgilePasswordKeyEncryptor = {
		spinCount,
		saltSize: parseIntAttr(encryptedKeyEl, "saltSize"),
		blockSize: parseIntAttr(encryptedKeyEl, "blockSize"),
		keyBits: parseIntAttr(encryptedKeyEl, "keyBits"),
		hashSize: parseIntAttr(encryptedKeyEl, "hashSize"),
		cipherAlgorithm: encCipher,
		cipherChaining: encChaining,
		hashAlgorithm: encHash,
		saltValue: decodeBase64(encryptedKeyEl.getAttribute("saltValue") ?? ""),
		encryptedVerifierHashInput: decodeBase64(
			encryptedKeyEl.getAttribute("encryptedVerifierHashInput") ?? ""
		),
		encryptedVerifierHashValue: decodeBase64(
			encryptedKeyEl.getAttribute("encryptedVerifierHashValue") ?? ""
		),
		encryptedKeyValue: decodeBase64(encryptedKeyEl.getAttribute("encryptedKeyValue") ?? ""),
	};

	if (
		keyData.blockSize !== AES_BLOCK_SIZE ||
		passwordEncryptor.blockSize !== AES_BLOCK_SIZE ||
		(keyData.keyBits !== 128 && keyData.keyBits !== 192 && keyData.keyBits !== 256) ||
		(passwordEncryptor.keyBits !== 128 &&
			passwordEncryptor.keyBits !== 192 &&
			passwordEncryptor.keyBits !== 256)
	) {
		throw new PasswordRequiredError(
			format,
			"unsupported-encryption",
			"Unsupported AES key size or block size in Agile EncryptionInfo."
		);
	}

	return { keyData, passwordEncryptor };
}

function parseStandardEncryptionInfo(
	encryptionInfo: Uint8Array,
	format: OfficeFormatFamily | OfficeExtension
): StandardEncryptionDescriptor {
	if (encryptionInfo.byteLength < 12 + 32) {
		throw new CorruptedDocumentError("Truncated Standard EncryptionInfo stream.", format);
	}
	const view = new DataView(
		encryptionInfo.buffer,
		encryptionInfo.byteOffset,
		encryptionInfo.byteLength
	);
	const flags = view.getUint32(4, true);
	const headerSize = view.getUint32(8, true);
	const headerStart = 12;
	const verifierStart = headerStart + headerSize;

	if (headerSize < 32 || verifierStart + 40 + 32 > encryptionInfo.byteLength) {
		throw new CorruptedDocumentError(
			"Invalid header or verifier size in Standard EncryptionInfo.",
			format
		);
	}

	const algId = view.getUint32(headerStart + 8, true);
	const algIdHash = view.getUint32(headerStart + 12, true);
	const rawKeySize = view.getUint32(headerStart + 16, true);

	const isRc4 =
		algId === ALG_ID_RC4 || (algId === 0 && (flags & STANDARD_FLAG_AES) === 0);
	if (isRc4) {
		throw new PasswordRequiredError(
			format,
			"unsupported-encryption",
			"Legacy RC4 CryptoAPI OOXML encryption is not supported."
		);
	}

	let keyBits = rawKeySize;
	if (keyBits === 0) {
		if (algId === ALG_ID_AES_192) {
			keyBits = 192;
		} else if (algId === ALG_ID_AES_256) {
			keyBits = 256;
		} else {
			keyBits = 128;
		}
	}

	const isAesAlg =
		algId === 0 ||
		algId === ALG_ID_AES_128 ||
		algId === ALG_ID_AES_192 ||
		algId === ALG_ID_AES_256;
	if (!isAesAlg || (keyBits !== 128 && keyBits !== 192 && keyBits !== 256)) {
		throw new PasswordRequiredError(
			format,
			"unsupported-encryption",
			`Unsupported Standard encryption cipher (algId=0x${algId.toString(16)}, keyBits=${keyBits}).`
		);
	}
	if (algIdHash !== 0 && algIdHash !== ALG_ID_SHA1) {
		throw new PasswordRequiredError(
			format,
			"unsupported-encryption",
			`Unsupported Standard encryption hash algorithm (algIdHash=0x${algIdHash.toString(16)}).`
		);
	}

	const saltSize = view.getUint32(verifierStart, true);
	if (saltSize !== 16) {
		throw new CorruptedDocumentError(
			`Unexpected Standard encryption salt size (${saltSize}).`,
			format
		);
	}
	const salt = encryptionInfo.slice(verifierStart + 4, verifierStart + 20);
	const encryptedVerifier = encryptionInfo.slice(verifierStart + 20, verifierStart + 36);
	const verifierHashSize = view.getUint32(verifierStart + 36, true);
	const encryptedVerifierHash = encryptionInfo.slice(verifierStart + 40, verifierStart + 72);

	return {
		keyBits,
		salt,
		encryptedVerifier,
		verifierHashSize,
		encryptedVerifierHash,
	};
}

function inspectLegacyWordEncryption(container: CFB.CFB$Container): EncryptionDetectionResult | null {
	const wordStream = findCfbStream(container, "/WordDocument");
	if (!wordStream || wordStream.byteLength < 12) {
		return null;
	}
	const view = new DataView(wordStream.buffer, wordStream.byteOffset, wordStream.byteLength);
	const flags = view.getUint16(0x0a, true);
	const fEncrypted = (flags & 0x0100) !== 0;
	if (!fEncrypted) {
		return null;
	}
	const fObfuscation = (flags & 0x8000) !== 0;
	return {
		isEncrypted: true,
		scheme: "legacy-word-encrypted",
		decryptable: false,
		cipherAlgorithm: fObfuscation ? "XOR" : "RC4/CryptoAPI",
		detail: fObfuscation
			? "Legacy Word binary XOR obfuscation detected."
			: "Legacy Word binary RC4/CryptoAPI encryption detected.",
	};
}

function inspectLegacyExcelEncryption(
	container: CFB.CFB$Container
): EncryptionDetectionResult | null {
	const workbook =
		findCfbStream(container, "/Workbook") ?? findCfbStream(container, "/Book");
	if (!workbook || workbook.byteLength < 4) {
		return null;
	}
	const view = new DataView(workbook.buffer, workbook.byteOffset, workbook.byteLength);
	let offset = 0;
	while (offset + 4 <= workbook.byteLength) {
		const recId = view.getUint16(offset, true);
		const recLen = view.getUint16(offset + 2, true);
		offset += 4;
		if (offset + recLen > workbook.byteLength) {
			break;
		}
		if (recId === BIFF_RECORD_FILEPASS) {
			const encryptionType = recLen >= 2 ? view.getUint16(offset, true) : 1;
			const isXor = encryptionType === 0;
			return {
				isEncrypted: true,
				scheme: "legacy-excel-encrypted",
				decryptable: false,
				cipherAlgorithm: isXor ? "XOR" : "RC4/CryptoAPI",
				detail: isXor
					? "Legacy Excel BIFF XOR obfuscation (FILEPASS) detected."
					: "Legacy Excel BIFF RC4/CryptoAPI encryption (FILEPASS) detected.",
			};
		}
		if (recId === BIFF_RECORD_EOF) {
			break;
		}
		offset += recLen;
	}
	return null;
}

function inspectLegacyPptEncryption(container: CFB.CFB$Container): EncryptionDetectionResult | null {
	const currentUser = findCfbStream(container, "/Current User");
	if (!currentUser || currentUser.byteLength < 16) {
		return null;
	}
	const view = new DataView(currentUser.buffer, currentUser.byteOffset, currentUser.byteLength);
	// RecordHeader (8 bytes) followed by CurrentUserAtom: size (4 bytes), headerToken (4 bytes)
	const headerToken = view.getUint32(12, true);
	if (headerToken === PPT_ENCRYPTED_HEADER_TOKEN) {
		return {
			isEncrypted: true,
			scheme: "legacy-ppt-encrypted",
			decryptable: false,
			cipherAlgorithm: "RC4/CryptoAPI",
			detail: "Legacy PowerPoint binary encryption detected in Current User stream.",
		};
	}
	return null;
}

export function detectOfficeEncryption(bytes: Uint8Array): EncryptionDetectionResult {
	if (!isCfbContainer(bytes)) {
		return { isEncrypted: false, scheme: "none", decryptable: false };
	}

	let container: CFB.CFB$Container;
	try {
		container = CFB.read(bytes, { type: "array" });
	} catch {
		return { isEncrypted: false, scheme: "none", decryptable: false };
	}

	const encryptionInfo = findCfbStream(container, "/EncryptionInfo");
	const encryptedPackage = findCfbStream(container, "/EncryptedPackage");

	if (encryptionInfo && encryptedPackage) {
		if (encryptionInfo.byteLength < 8) {
			return {
				isEncrypted: true,
				scheme: "unknown-encrypted",
				decryptable: false,
				detail: "Truncated EncryptionInfo stream.",
			};
		}
		const view = new DataView(
			encryptionInfo.buffer,
			encryptionInfo.byteOffset,
			encryptionInfo.byteLength
		);
		const versionMajor = view.getUint16(0, true);
		const versionMinor = view.getUint16(2, true);
		const flags = view.getUint32(4, true);

		if (versionMajor === 4 && versionMinor === 4) {
			const result: EncryptionDetectionResult = {
				isEncrypted: true,
				scheme: "ooxml-agile",
				decryptable: true,
				detail: "ECMA-376 Agile Encryption detected.",
			};
			try {
				const parsed = parseAgileEncryptionXml(encryptionInfo, "docx");
				result.cipherAlgorithm = parsed.keyData.cipherAlgorithm;
				result.hashAlgorithm = parsed.keyData.hashAlgorithm;
				result.keyBits = parsed.keyData.keyBits;
			} catch {
				result.decryptable = false;
			}
			return result;
		}

		if (
			(versionMajor === 2 || versionMajor === 3 || versionMajor === 4) &&
			versionMinor === 2
		) {
			if (encryptionInfo.byteLength >= 32) {
				const algId = view.getUint32(20, true);
				const keyBits = view.getUint32(28, true);
				const isRc4 =
					algId === ALG_ID_RC4 ||
					(algId === 0 && (flags & STANDARD_FLAG_AES) === 0);
				if (isRc4) {
					return {
						isEncrypted: true,
						scheme: "ooxml-rc4",
						decryptable: false,
						cipherAlgorithm: "RC4",
						hashAlgorithm: "SHA-1",
						keyBits: keyBits || 128,
						detail: "OOXML RC4 CryptoAPI encryption detected.",
					};
				}
				return {
					isEncrypted: true,
					scheme: "ooxml-standard",
					decryptable: true,
					cipherAlgorithm: "AES",
					hashAlgorithm: "SHA-1",
					keyBits: keyBits || 128,
					detail: "ECMA-376 Standard AES Encryption detected.",
				};
			}
			return {
				isEncrypted: true,
				scheme: "ooxml-standard",
				decryptable: false,
				detail: "Truncated Standard EncryptionInfo header.",
			};
		}

		if ((versionMajor === 3 || versionMajor === 4) && versionMinor === 3) {
			return {
				isEncrypted: true,
				scheme: "ooxml-extensible",
				decryptable: false,
				detail: "ECMA-376 Extensible Encryption detected.",
			};
		}

		if (versionMajor === 1 && versionMinor === 1) {
			return {
				isEncrypted: true,
				scheme: "ooxml-rc4",
				decryptable: false,
				cipherAlgorithm: "RC4",
				detail: "Legacy Office RC4 encryption detected.",
			};
		}

		return {
			isEncrypted: true,
			scheme: "unknown-encrypted",
			decryptable: false,
			detail: `Unknown EncryptionInfo version ${versionMajor}.${versionMinor}.`,
		};
	}

	const legacyWord = inspectLegacyWordEncryption(container);
	if (legacyWord) {
		return legacyWord;
	}

	const legacyExcel = inspectLegacyExcelEncryption(container);
	if (legacyExcel) {
		return legacyExcel;
	}

	const legacyPpt = inspectLegacyPptEncryption(container);
	if (legacyPpt) {
		return legacyPpt;
	}

	return { isEncrypted: false, scheme: "none", decryptable: false };
}

export function detectOoxmlEncryption(bytes: Uint8Array): EncryptionDetectionResult {
	return detectOfficeEncryption(bytes);
}

export function assertNotEncrypted(
	bytes: Uint8Array,
	format: OfficeFormatFamily | OfficeExtension = "docx"
): void {
	const detection = detectOfficeEncryption(bytes);
	if (!detection.isEncrypted) {
		return;
	}
	const reason = detection.decryptable ? "missing" : "unsupported-encryption";
	throw new PasswordRequiredError(
		format,
		reason,
		detection.detail ?? `Encrypted ${format} document (${detection.scheme}).`
	);
}

async function deriveAgilePasswordHash(
	subtle: SubtleCrypto,
	password: string,
	salt: Uint8Array,
	spinCount: number,
	hashAlgorithm: SupportedWebCryptoHash
): Promise<Uint8Array> {
	const pwBytes = encodeUtf16Le(password);
	let hash = await digestBytes(subtle, hashAlgorithm, concatBytes(salt, pwBytes));
	const iterBuf = new Uint8Array(4 + hash.byteLength);
	const iterView = new DataView(iterBuf.buffer);
	for (let i = 0; i < spinCount; i++) {
		iterView.setUint32(0, i, true);
		iterBuf.set(hash, 4);
		hash = await digestBytes(subtle, hashAlgorithm, iterBuf);
	}
	return hash;
}

async function generateAgileKey(
	subtle: SubtleCrypto,
	passwordHash: Uint8Array,
	blockKey: Uint8Array,
	keyBits: number,
	hashAlgorithm: SupportedWebCryptoHash
): Promise<Uint8Array> {
	const h = await digestBytes(subtle, hashAlgorithm, concatBytes(passwordHash, blockKey));
	return resizeBytes(h, keyBits / 8, 0x36);
}

async function decryptAgilePackage(
	subtle: SubtleCrypto,
	encryptionInfo: Uint8Array,
	encryptedPackage: Uint8Array,
	password: string,
	format: OfficeFormatFamily | OfficeExtension
): Promise<Uint8Array> {
	const { keyData, passwordEncryptor } = parseAgileEncryptionXml(encryptionInfo, format);
	const pwHash = await deriveAgilePasswordHash(
		subtle,
		password,
		passwordEncryptor.saltValue,
		passwordEncryptor.spinCount,
		passwordEncryptor.hashAlgorithm
	);

	const verifierInputKeyBytes = await generateAgileKey(
		subtle,
		pwHash,
		BLOCK_KEY_VERIFIER_HASH_INPUT,
		passwordEncryptor.keyBits,
		passwordEncryptor.hashAlgorithm
	);
	const verifierValueKeyBytes = await generateAgileKey(
		subtle,
		pwHash,
		BLOCK_KEY_VERIFIER_HASH_VALUE,
		passwordEncryptor.keyBits,
		passwordEncryptor.hashAlgorithm
	);
	const encKeyKeyBytes = await generateAgileKey(
		subtle,
		pwHash,
		BLOCK_KEY_ENCRYPTED_KEY_VALUE,
		passwordEncryptor.keyBits,
		passwordEncryptor.hashAlgorithm
	);

	const pIv = resizeBytes(passwordEncryptor.saltValue, passwordEncryptor.blockSize, 0x36);

	const verifierInputKey = await importAesKey(subtle, verifierInputKeyBytes, format);
	const decryptedVerifierInput = await aesDecryptNoPad(
		subtle,
		verifierInputKey,
		pIv,
		passwordEncryptor.encryptedVerifierHashInput,
		passwordEncryptor.cipherChaining
	);

	const verifierValueKey = await importAesKey(subtle, verifierValueKeyBytes, format);
	const decryptedVerifierValue = await aesDecryptNoPad(
		subtle,
		verifierValueKey,
		pIv,
		passwordEncryptor.encryptedVerifierHashValue,
		passwordEncryptor.cipherChaining
	);

	const expectedHash = decryptedVerifierValue.subarray(0, passwordEncryptor.hashSize);
	const trimmedInput = decryptedVerifierInput.subarray(
		0,
		Math.min(passwordEncryptor.saltSize, decryptedVerifierInput.byteLength)
	);
	const computedHash = await digestBytes(subtle, passwordEncryptor.hashAlgorithm, trimmedInput);

	let verified = constantTimeEquals(computedHash.subarray(0, expectedHash.byteLength), expectedHash);
	if (!verified && trimmedInput.byteLength !== decryptedVerifierInput.byteLength) {
		const fullHash = await digestBytes(
			subtle,
			passwordEncryptor.hashAlgorithm,
			decryptedVerifierInput
		);
		verified = constantTimeEquals(fullHash.subarray(0, expectedHash.byteLength), expectedHash);
	}
	if (!verified) {
		throw new PasswordRequiredError(format, "incorrect", "Incorrect password for Agile-encrypted OOXML document.");
	}

	const encKeyKey = await importAesKey(subtle, encKeyKeyBytes, format);
	const decryptedSecretKey = await aesDecryptNoPad(
		subtle,
		encKeyKey,
		pIv,
		passwordEncryptor.encryptedKeyValue,
		passwordEncryptor.cipherChaining
	);
	const secretKeyBytes = decryptedSecretKey.subarray(0, keyData.keyBits / 8);
	const secretKey = await importAesKey(subtle, secretKeyBytes, format);

	if (encryptedPackage.byteLength < 8) {
		throw new CorruptedDocumentError("Truncated EncryptedPackage stream.", format);
	}

	const unencryptedSize = readUint64LeAsSafeNumber(encryptedPackage, 0);
	const cipherPayload = encryptedPackage.subarray(8);
	if (unencryptedSize > cipherPayload.byteLength) {
		throw new CorruptedDocumentError(
			"EncryptedPackage unencrypted size exceeds ciphertext length.",
			format
		);
	}

	const output = new Uint8Array(unencryptedSize);
	const segIvInput = new Uint8Array(keyData.saltValue.byteLength + 4);
	segIvInput.set(keyData.saltValue, 0);
	const segIvView = new DataView(segIvInput.buffer);

	let segmentIndex = 0;
	let written = 0;
	for (let offset = 0; offset < cipherPayload.byteLength && written < unencryptedSize; offset += AGILE_SEGMENT_SIZE) {
		const remainingPlain = unencryptedSize - written;
		const maxSegmentCipher =
			remainingPlain < AGILE_SEGMENT_SIZE
				? Math.ceil(remainingPlain / keyData.blockSize) * keyData.blockSize
				: AGILE_SEGMENT_SIZE;
		const segmentEnd = Math.min(offset + maxSegmentCipher, cipherPayload.byteLength);
		const segment = cipherPayload.subarray(offset, segmentEnd);
		segIvView.setUint32(keyData.saltValue.byteLength, segmentIndex, true);
		const segIvHash = await digestBytes(subtle, keyData.hashAlgorithm, segIvInput);
		const segIv = resizeBytes(segIvHash, keyData.blockSize, 0x36);

		const plainSegment = await aesDecryptNoPad(
			subtle,
			secretKey,
			segIv,
			segment,
			keyData.cipherChaining
		);
		const copyLen = Math.min(plainSegment.byteLength, remainingPlain);
		output.set(plainSegment.subarray(0, copyLen), written);
		written += copyLen;
		segmentIndex++;
	}

	return output;
}

async function deriveStandardAesKey(
	subtle: SubtleCrypto,
	password: string,
	salt: Uint8Array,
	keyBits: number
): Promise<Uint8Array> {
	const pwBytes = encodeUtf16Le(password);
	let hash = await digestBytes(subtle, "SHA-1", concatBytes(salt, pwBytes));

	const iterBuf = new Uint8Array(4 + hash.byteLength);
	const iterView = new DataView(iterBuf.buffer);
	for (let i = 0; i < STANDARD_SPIN_COUNT; i++) {
		iterView.setUint32(0, i, true);
		iterBuf.set(hash, 4);
		hash = await digestBytes(subtle, "SHA-1", iterBuf);
	}

	const hFinal = await digestBytes(subtle, "SHA-1", concatBytes(hash, uint32LeBytes(0)));

	// MS-OFFCRYPTO 2.3.4.7 CryptDeriveKey
	const buf1 = new Uint8Array(64);
	buf1.fill(0x36);
	for (let i = 0; i < hFinal.byteLength; i++) {
		buf1[i] = (buf1[i] ?? 0) ^ (hFinal[i] ?? 0);
	}
	const x1 = await digestBytes(subtle, "SHA-1", buf1);

	const buf2 = new Uint8Array(64);
	buf2.fill(0x5c);
	for (let i = 0; i < hFinal.byteLength; i++) {
		buf2[i] = (buf2[i] ?? 0) ^ (hFinal[i] ?? 0);
	}
	const x2 = await digestBytes(subtle, "SHA-1", buf2);

	const x3 = concatBytes(x1, x2);
	return x3.subarray(0, keyBits / 8);
}

async function decryptStandardPackage(
	subtle: SubtleCrypto,
	encryptionInfo: Uint8Array,
	encryptedPackage: Uint8Array,
	password: string,
	format: OfficeFormatFamily | OfficeExtension
): Promise<Uint8Array> {
	const descriptor = parseStandardEncryptionInfo(encryptionInfo, format);
	const keyBytes = await deriveStandardAesKey(
		subtle,
		password,
		descriptor.salt,
		descriptor.keyBits
	);
	const aesKey = await importAesKey(subtle, keyBytes, format);

	const decryptedVerifier = await aesEcbDecryptNoPad(
		subtle,
		aesKey,
		descriptor.encryptedVerifier
	);
	const decryptedVerifierHash = await aesEcbDecryptNoPad(
		subtle,
		aesKey,
		descriptor.encryptedVerifierHash
	);

	const computedHash = await digestBytes(subtle, "SHA-1", decryptedVerifier);
	const expectedHashLen = Math.min(descriptor.verifierHashSize, decryptedVerifierHash.byteLength);
	if (
		!constantTimeEquals(
			computedHash.subarray(0, expectedHashLen),
			decryptedVerifierHash.subarray(0, expectedHashLen)
		)
	) {
		throw new PasswordRequiredError(
			format,
			"incorrect",
			"Incorrect password for Standard-encrypted OOXML document."
		);
	}

	if (encryptedPackage.byteLength < 8) {
		throw new CorruptedDocumentError("Truncated EncryptedPackage stream.", format);
	}
	const unencryptedSize = readUint64LeAsSafeNumber(encryptedPackage, 0);
	const cipherPayload = encryptedPackage.subarray(8);
	if (unencryptedSize > cipherPayload.byteLength) {
		throw new CorruptedDocumentError(
			"EncryptedPackage unencrypted size exceeds ciphertext length.",
			format
		);
	}

	const alignedCipherLen = Math.ceil(unencryptedSize / AES_BLOCK_SIZE) * AES_BLOCK_SIZE;
	const cipherSlice = cipherPayload.subarray(
		0,
		Math.min(cipherPayload.byteLength, alignedCipherLen)
	);
	const decrypted = await aesEcbDecryptNoPad(subtle, aesKey, cipherSlice);
	return decrypted.subarray(0, unencryptedSize);
}

/**
 * Decrypts a password-protected ECMA-376 OOXML Agile or Standard encrypted package
 * using browser-native Web Crypto APIs (`crypto.subtle`).
 */
export async function decryptOoxmlPackage(
	bytes: Uint8Array,
	password: string,
	format: OfficeFormatFamily | OfficeExtension = "docx"
): Promise<Uint8Array> {
	if (!isCfbContainer(bytes)) {
		if (isZipContainer(bytes)) {
			return bytes;
		}
		throw new CorruptedDocumentError(
			"Document is neither an encrypted CFB container nor a valid OOXML ZIP archive.",
			format
		);
	}

	let container: CFB.CFB$Container;
	try {
		container = CFB.read(bytes, { type: "array" });
	} catch (error) {
		throw new CorruptedDocumentError("Failed to parse CFB container.", format, error);
	}

	const encryptionInfo = findCfbStream(container, "/EncryptionInfo");
	const encryptedPackage = findCfbStream(container, "/EncryptedPackage");

	if (!encryptionInfo || !encryptedPackage) {
		const detection = detectOfficeEncryption(bytes);
		if (detection.isEncrypted) {
			throw new PasswordRequiredError(
				format,
				"unsupported-encryption",
				detection.detail ?? "Unsupported legacy binary encryption."
			);
		}
		throw new CorruptedDocumentError(
			"CFB container does not contain EncryptionInfo and EncryptedPackage streams.",
			format
		);
	}

	if (encryptionInfo.byteLength < 8) {
		throw new CorruptedDocumentError("Truncated EncryptionInfo stream.", format);
	}

	const view = new DataView(
		encryptionInfo.buffer,
		encryptionInfo.byteOffset,
		encryptionInfo.byteLength
	);
	const versionMajor = view.getUint16(0, true);
	const versionMinor = view.getUint16(2, true);
	const subtle = getSubtleCrypto(format);

	if (versionMajor === 4 && versionMinor === 4) {
		return decryptAgilePackage(subtle, encryptionInfo, encryptedPackage, password, format);
	}

	if (
		(versionMajor === 2 || versionMajor === 3 || versionMajor === 4) &&
		versionMinor === 2
	) {
		return decryptStandardPackage(subtle, encryptionInfo, encryptedPackage, password, format);
	}

	throw new PasswordRequiredError(
		format,
		"unsupported-encryption",
		`Unsupported OOXML encryption version ${versionMajor}.${versionMinor}.`
	);
}
