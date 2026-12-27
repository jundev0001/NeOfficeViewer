import { normalizeZipPath, resolveOoxmlTargetPath } from "./sanitizer";

export interface EmbeddedOoxmlFontFace {
	family: string;
	data: Uint8Array<ArrayBuffer>;
	weight: "400" | "700";
	style: "normal" | "italic";
}

export interface EmbeddedFontExtractionLimits {
	maxFaces?: number;
	maxBytesPerFace?: number;
	maxTotalBytes?: number;
}

/**
 * Generous CJK-friendly resource limits for embedded OOXML fonts.
 */
export const WORD_EMBEDDED_FONT_LIMITS: Readonly<Required<EmbeddedFontExtractionLimits>> = Object.freeze({
	maxFaces: 32,
	maxBytesPerFace: 32 * 1024 * 1024,
	maxTotalBytes: 128 * 1024 * 1024,
});

const ODTTF_DASHED_GUID_RE =
	/([0-9a-fA-F]{8})-([0-9a-fA-F]{4})-([0-9a-fA-F]{4})-([0-9a-fA-F]{4})-([0-9a-fA-F]{12})/;
const ODTTF_PLAIN_GUID_RE = /([0-9a-fA-F]{32})/;
const HEX_32_RE = /^[0-9a-fA-F]{32}$/;

const WORD_EMBED_VARIANTS: ReadonlyArray<readonly [string, "400" | "700", "normal" | "italic"]> = [
	["embedRegular", "400", "normal"],
	["embedBold", "700", "normal"],
	["embedItalic", "400", "italic"],
	["embedBoldItalic", "700", "italic"],
];

const RAW_FONT_EXTENSIONS = new Set(["ttf", "otf", "woff", "woff2"]);

const utf8Dec = new TextDecoder("utf-8");
const utf16LeDec = new TextDecoder("utf-16le");
const utf16BeDec = new TextDecoder("utf-16be");
let sharedParser: DOMParser | null = null;

function decodeXmlBytes(data: Uint8Array): string {
	if ((data[0] === 0xff && data[1] === 0xfe) || (data[0] === 0x3c && data[1] === 0x00)) {
		return utf16LeDec.decode(data);
	}
	if ((data[0] === 0xfe && data[1] === 0xff) || (data[0] === 0x00 && data[1] === 0x3c)) {
		return utf16BeDec.decode(data);
	}
	return utf8Dec.decode(data);
}

function parseXml(xml: string): Document | null {
	const doc = (sharedParser ??= new DOMParser()).parseFromString(xml, "application/xml");
	return !doc.documentElement || doc.getElementsByTagName("parsererror").length > 0 ? null : doc;
}

function getLocalName(el: Element): string {
	const raw = el.localName || el.tagName;
	const idx = raw.indexOf(":");
	return idx >= 0 ? raw.slice(idx + 1) : raw;
}

function getAttrByLocalName(el: Element, localName: string): string | null {
	const suffix = `:${localName}`;
	for (let i = 0; i < el.attributes.length; i += 1) {
		const attr = el.attributes[i];
		if (attr && (attr.localName === localName || attr.name === localName || attr.name.endsWith(suffix))) {
			return attr.value;
		}
	}
	return null;
}

function getDirectChildren(parent: Element): Element[] {
	const out: Element[] = [];
	for (let i = 0; i < parent.childNodes.length; i += 1) {
		const node = parent.childNodes[i];
		if (node && node.nodeType === 1) out.push(node as Element);
	}
	return out;
}

function findDirectChild(parent: Element, localName: string): Element | null {
	for (let i = 0; i < parent.childNodes.length; i += 1) {
		const node = parent.childNodes[i];
		if (node && node.nodeType === 1 && getLocalName(node as Element) === localName) {
			return node as Element;
		}
	}
	return null;
}

function decodePathSegment(seg: string): string {
	try {
		return decodeURIComponent(seg);
	} catch {
		return seg;
	}
}

function decodePathSegments(path: string): string {
	return path.split("/").map(decodePathSegment).join("/");
}

function getFileExtension(path: string): string {
	const slash = path.lastIndexOf("/");
	const name = slash >= 0 ? path.slice(slash + 1) : path;
	const dot = name.lastIndexOf(".");
	return dot >= 0 ? name.slice(dot + 1).toLowerCase() : "";
}

function toOwnedUint8Array(bytes: Uint8Array): Uint8Array<ArrayBuffer> {
	const copy = new Uint8Array(new ArrayBuffer(bytes.byteLength));
	copy.set(bytes);
	return copy;
}

function extractGuidBytes(guidOrPath: string): Uint8Array | null {
	const trimmed = guidOrPath.trim();
	if (!trimmed) return null;
	const decoded = decodePathSegments(trimmed.replace(/\\/g, "/"));
	const slash = decoded.lastIndexOf("/");
	const baseName = slash >= 0 ? decoded.slice(slash + 1) : decoded;
	const dot = baseName.lastIndexOf(".");
	const candidates = dot > 0 ? [baseName.slice(0, dot), baseName] : [baseName];

	let hex: string | null = null;
	for (const candidate of candidates) {
		const dashed = ODTTF_DASHED_GUID_RE.exec(candidate);
		if (dashed) {
			hex = `${dashed[1]}${dashed[2]}${dashed[3]}${dashed[4]}${dashed[5]}`;
			break;
		}
		const plain = ODTTF_PLAIN_GUID_RE.exec(candidate);
		if (plain?.[1]) {
			hex = plain[1];
			break;
		}
		const stripped = candidate.replace(/[{}-]/g, "");
		if (HEX_32_RE.test(stripped)) {
			hex = stripped;
			break;
		}
	}
	if (!hex || hex.length !== 32) return null;

	const key = new Uint8Array(16);
	for (let i = 0; i < 16; i += 1) {
		key[i] = Number.parseInt(hex.slice(i * 2, i * 2 + 2), 16);
	}
	return key;
}

interface FontRelEntry {
	target: string;
	resolvedPath: string;
}

function parseFontTableRels(relsXml: string, relsPath: string): Map<string, FontRelEntry> {
	const map = new Map<string, FontRelEntry>();
	if (!relsXml.includes("Relationship")) return map;
	const doc = parseXml(relsXml);
	if (!doc) return map;
	const all = doc.getElementsByTagName("*");
	for (let i = 0; i < all.length; i += 1) {
		const el = all[i];
		if (!el || getLocalName(el) !== "Relationship") continue;
		const id = (el.getAttribute("Id") ?? "").trim();
		const target = (el.getAttribute("Target") ?? "").trim();
		if (!id || !target) continue;
		if ((el.getAttribute("TargetMode") ?? "").trim().toLowerCase() === "external") continue;
		map.set(id, { target, resolvedPath: resolveOoxmlTargetPath(relsPath, target) });
	}
	return map;
}

/**
 * Validates OpenType / TrueType / WOFF container magic headers:
 * TrueType (`00 01 00 00`), OpenType CFF (`OTTO`), Apple TrueType (`true`),
 * TrueType Collection (`ttcf`), WOFF (`wOFF`), and WOFF2 (`wOF2`).
 */
export function hasValidSfntMagic(bytes: Uint8Array): boolean {
	if (bytes.byteLength < 12) return false;
	const b0 = bytes[0];
	const b1 = bytes[1];
	const b2 = bytes[2];
	const b3 = bytes[3];
	return (
		(b0 === 0x00 && b1 === 0x01 && b2 === 0x00 && b3 === 0x00) ||
		(b0 === 0x4f && b1 === 0x54 && b2 === 0x54 && b3 === 0x4f) ||
		(b0 === 0x74 && b1 === 0x72 && b2 === 0x75 && b3 === 0x65) ||
		(b0 === 0x74 && b1 === 0x74 && b2 === 0x63 && b3 === 0x66) ||
		(b0 === 0x77 && b1 === 0x4f && b2 === 0x46 && b3 === 0x46) ||
		(b0 === 0x77 && b1 === 0x4f && b2 === 0x46 && b3 === 0x32)
	);
}

/**
 * De-obfuscates an ECMA-376 Part 2 §14.2.9 `.odttf` embedded font payload using the 16-byte GUID
 * from `w:fontKey` or the target filename. Tries reversed byte order per spec first, then falls
 * back to forward byte order. Returns `null` if `< 32` bytes, no GUID, or invalid font header.
 */
export function deobfuscateOdttfFontBytes(
	raw: Uint8Array,
	guidOrPath: string
): Uint8Array<ArrayBuffer> | null {
	if (raw.byteLength < 32) return null;
	const key = extractGuidBytes(guidOrPath);
	if (!key) return null;

	const out = toOwnedUint8Array(raw);
	for (let i = 0; i < 32; i += 1) {
		out[i] = (raw[i] ?? 0) ^ (key[15 - (i & 15)] ?? 0);
	}
	if (hasValidSfntMagic(out)) return out;

	for (let i = 0; i < 32; i += 1) {
		out[i] = (raw[i] ?? 0) ^ (key[i & 15] ?? 0);
	}
	return hasValidSfntMagic(out) ? out : null;
}

/**
 * Extracts and validates embedded Word fonts declared in `word/fontTable.xml` and
 * `word/_rels/fontTable.xml.rels`, including ECMA-376 `.odttf` XOR de-obfuscation.
 */
export function extractWordEmbeddedFontFaces(
	files: ReadonlyMap<string, Uint8Array>,
	lowerToPath: ReadonlyMap<string, string>,
	limits?: EmbeddedFontExtractionLimits
): EmbeddedOoxmlFontFace[] {
	const maxFaces = limits?.maxFaces ?? WORD_EMBEDDED_FONT_LIMITS.maxFaces;
	const maxBytesPerFace = limits?.maxBytesPerFace ?? WORD_EMBEDDED_FONT_LIMITS.maxBytesPerFace;
	const maxTotalBytes = limits?.maxTotalBytes ?? WORD_EMBEDDED_FONT_LIMITS.maxTotalBytes;
	if (maxFaces <= 0 || maxBytesPerFace <= 0 || maxTotalBytes <= 0) return [];

	const fontTablePath = lowerToPath.get("word/fonttable.xml");
	const fontTableBytes = fontTablePath ? files.get(fontTablePath) : undefined;
	if (!fontTableBytes) return [];

	const fontTableXml = decodeXmlBytes(fontTableBytes);
	if (!fontTableXml.includes("embed")) return [];

	const relsPath = lowerToPath.get("word/_rels/fonttable.xml.rels");
	const relsBytes = relsPath ? files.get(relsPath) : undefined;
	if (!relsPath || !relsBytes) return [];

	const rels = parseFontTableRels(decodeXmlBytes(relsBytes), relsPath);
	if (rels.size === 0) return [];

	const fontDoc = parseXml(fontTableXml);
	if (!fontDoc?.documentElement) return [];

	const faces: EmbeddedOoxmlFontFace[] = [];
	const seen = new Set<string>();
	let totalBytes = 0;

	for (const fontEl of getDirectChildren(fontDoc.documentElement)) {
		if (getLocalName(fontEl) !== "font") continue;
		const family = (getAttrByLocalName(fontEl, "name") ?? "").trim();
		if (!family) continue;

		for (const [variantTag, weight, style] of WORD_EMBED_VARIANTS) {
			if (faces.length >= maxFaces) return faces;
			const variantEl = findDirectChild(fontEl, variantTag);
			if (!variantEl) continue;

			const relId = (getAttrByLocalName(variantEl, "id") ?? "").trim();
			if (!relId) continue;
			const rel = rels.get(relId);
			if (!rel) continue;

			const dedupKey = `${family.toLowerCase()}|${weight}|${style}`;
			if (seen.has(dedupKey)) continue;

			const normPath = normalizeZipPath(rel.resolvedPath);
			const decodedPath = normalizeZipPath(decodePathSegments(normPath));
			const actualPath =
				lowerToPath.get(normPath.toLowerCase()) ??
				lowerToPath.get(decodedPath.toLowerCase());
			if (!actualPath) continue;

			const ext = getFileExtension(actualPath);
			if (ext !== "odttf" && !RAW_FONT_EXTENSIONS.has(ext)) continue;

			const rawBytes = files.get(actualPath);
			if (
				!rawBytes ||
				rawBytes.byteLength === 0 ||
				rawBytes.byteLength > maxBytesPerFace ||
				totalBytes + rawBytes.byteLength > maxTotalBytes
			) {
				continue;
			}

			let decoded: Uint8Array<ArrayBuffer> | null = null;
			if (ext === "odttf") {
				const fontKey = (getAttrByLocalName(variantEl, "fontKey") ?? "").trim();
				if (fontKey) {
					decoded = deobfuscateOdttfFontBytes(rawBytes, fontKey);
				}
				if (!decoded) {
					decoded = deobfuscateOdttfFontBytes(rawBytes, actualPath);
				}
				if (!decoded && rel.target !== actualPath) {
					decoded = deobfuscateOdttfFontBytes(rawBytes, rel.target);
				}
			} else if (hasValidSfntMagic(rawBytes)) {
				decoded = toOwnedUint8Array(rawBytes);
			}
			if (!decoded) continue;

			seen.add(dedupKey);
			totalBytes += decoded.byteLength;
			faces.push({ family, data: decoded, weight, style });
		}
	}

	return faces;
}
