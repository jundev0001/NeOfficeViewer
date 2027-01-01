import type {
	EmbeddedFontLimits,
	FontFaceConfig,
	MediaResolver,
	ResolvedMedia,
} from "@aiden0z/pptx-renderer";
import {
	decodeMetafileToSvg,
	ensureBmpHeader,
	isBmpBuffer,
	isDibBuffer,
	tiffFirstPageToPng,
} from "../../core/media";
import { normalizeZipPath } from "../../core/ooxml";
import { revokeBlobUrls } from "../../utils/dom";
import {
	findDirectChild,
	findFirstDescendant,
	getAttrByLocalName,
	getDirectChildren,
	getLocalName,
	parseRelsMap,
	parseXmlDoc,
} from "../../utils/ooxml-helpers";

/**
 * Raised embedded-font resource limits for CJK (Korean/Japanese/Chinese) PPTX decks.
 * Default `@aiden0z/pptx-renderer` limits (8 MB input, 16 MB face, 32 MB total, 250 ms)
 * can silently skip full CJK font faces during MTX decompression.
 */
export const PPTX_EMBEDDED_FONT_LIMITS: Readonly<Required<EmbeddedFontLimits>> = Object.freeze({
	maxFaces: 32,
	maxInputBytesPerFace: 32 * 1024 * 1024,
	maxDecompressedBytesPerFace: 48 * 1024 * 1024,
	maxTotalDecompressedBytes: 128 * 1024 * 1024,
	maxProcessingMs: 2000,
});

export const PPTX_FONTS_RE = /^ppt\/fonts\/[^/]+\.fntdata$/i;
export const LAZY_PPTX_MEDIA_EXTS: ReadonlySet<string> = new Set([
	"tif",
	"tiff",
	"emf",
	"emz",
	"wmz",
	"dib",
	"bmp",
]);

const EMBEDDED_FONT_VARIANTS: ReadonlyArray<readonly [string, string, string]> = [
	["regular", "400", "normal"],
	["bold", "700", "normal"],
	["italic", "400", "italic"],
	["boldItalic", "700", "italic"],
];
const ODTTF_DASHED_GUID_RE = /([0-9a-fA-F]{8})-([0-9a-fA-F]{4})-([0-9a-fA-F]{4})-([0-9a-fA-F]{4})-([0-9a-fA-F]{12})/;
const ODTTF_PLAIN_GUID_RE = /([0-9a-fA-F]{32})/;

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

export function setWithDecodedAlias<T>(map: Map<string, T>, path: string, value: T): void {
	map.set(path, value);
	const decoded = decodePathSegments(path);
	if (decoded !== path && !map.has(decoded)) {
		map.set(decoded, value);
	}
}

export function getFileExtension(path: string): string {
	const slash = path.lastIndexOf("/");
	const name = slash >= 0 ? path.slice(slash + 1) : path;
	const dot = name.lastIndexOf(".");
	return dot >= 0 ? name.slice(dot + 1).toLowerCase() : "";
}

function replaceFileExt(path: string, ext: string): string {
	const dot = path.lastIndexOf(".");
	return dot > path.lastIndexOf("/") ? `${path.slice(0, dot)}.${ext}` : `${path}.${ext}`;
}

export type LazyMediaExt = "tif" | "tiff" | "emf" | "emz" | "wmz" | "dib" | "bmp";

interface LazyMediaEntry {
	path: string;
	ext: LazyMediaExt;
	data: Uint8Array;
}

export function isLazyTranscodeMedia(ext: string, bytes: Uint8Array): ext is LazyMediaExt {
	if (ext === "tif" || ext === "tiff" || ext === "emf" || ext === "emz" || ext === "wmz" || ext === "dib") {
		return true;
	}
	return ext === "bmp" && !isBmpBuffer(bytes) && isDibBuffer(bytes);
}

function resolveMediaTargetCandidates(target: string): string[] {
	const stripped = target.split(/[?#]/, 1)[0] ?? "";
	const segs: string[] = [];
	for (const seg of stripped.replace(/\\/g, "/").split("/")) {
		if (!seg || seg === ".") continue;
		if (seg === "..") {
			segs.pop();
			continue;
		}
		segs.push(seg);
	}
	if (segs.length === 0) return [];
	let mediaIdx = -1;
	for (let i = segs.length - 1; i >= 0; i -= 1) {
		if (segs[i]?.toLowerCase() === "media") {
			mediaIdx = i;
			break;
		}
	}
	const relSegs = mediaIdx >= 0 && mediaIdx < segs.length - 1 ? segs.slice(mediaIdx + 1) : segs.slice(-1);
	const rawCandidate = `ppt/media/${relSegs.join("/")}`;
	const decodedCandidate = `ppt/media/${relSegs.map(decodePathSegment).join("/")}`;
	const candidates: string[] = [decodedCandidate];
	if (rawCandidate !== decodedCandidate) candidates.push(rawCandidate);
	const fullNormalized = segs.join("/");
	if (fullNormalized && !candidates.includes(fullNormalized)) candidates.push(fullNormalized);
	const fullDecoded = decodePathSegments(fullNormalized);
	if (fullDecoded && !candidates.includes(fullDecoded)) candidates.push(fullDecoded);
	return candidates;
}

export class LazyTranscodingMediaResolver implements MediaResolver {
	private readonly registeredPaths = new Set<string>();
	private readonly exactEntries = new Map<string, LazyMediaEntry>();
	private readonly lowerEntries = new Map<string, LazyMediaEntry>();
	private readonly cache = new Map<string, ResolvedMedia>();
	private readonly inflight = new Map<string, Promise<ResolvedMedia>>();
	private readonly usedPathsLower: Set<string>;
	private _totalCount = 0;
	private _totalBytes = 0;
	private _loadedBytes = 0;
	private disposed = false;

	constructor(existingLowerPaths?: Iterable<string>) {
		this.usedPathsLower = new Set<string>();
		if (existingLowerPaths) {
			for (const p of existingLowerPaths) this.usedPathsLower.add(p.toLowerCase());
		}
	}

	get totalCount(): number {
		return this._totalCount;
	}

	get loadedCount(): number {
		return this.cache.size;
	}

	get totalBytes(): number {
		return this._totalBytes;
	}

	get loadedBytes(): number {
		return this._loadedBytes;
	}

	register(path: string, ext: LazyMediaExt, data: Uint8Array): void {
		if (this.disposed || this.registeredPaths.has(path)) return;
		this.registeredPaths.add(path);
		const entry: LazyMediaEntry = { path, ext, data };
		this._totalCount += 1;
		this._totalBytes += data.byteLength;
		this.usedPathsLower.add(path.toLowerCase());

		const decoded = decodePathSegments(path);
		this.exactEntries.set(path, entry);
		if (decoded !== path && !this.exactEntries.has(decoded)) {
			this.exactEntries.set(decoded, entry);
		}
		const lower = path.toLowerCase();
		if (!this.lowerEntries.has(lower)) this.lowerEntries.set(lower, entry);
		const decodedLower = decoded.toLowerCase();
		if (decodedLower !== lower && !this.lowerEntries.has(decodedLower)) {
			this.lowerEntries.set(decodedLower, entry);
		}
	}

	private findEntry(target: string): LazyMediaEntry | undefined {
		const candidates = resolveMediaTargetCandidates(target);
		for (let i = 0; i < candidates.length; i += 1) {
			const hit = this.exactEntries.get(candidates[i]!);
			if (hit) return hit;
		}
		for (let i = 0; i < candidates.length; i += 1) {
			const hit = this.lowerEntries.get(candidates[i]!.toLowerCase());
			if (hit) return hit;
		}
		return undefined;
	}

	private allocTargetPath(origPath: string, targetExt: string): string {
		const desired = replaceFileExt(origPath, targetExt);
		const desiredLower = desired.toLowerCase();
		if (desiredLower === origPath.toLowerCase() || !this.usedPathsLower.has(desiredLower)) {
			this.usedPathsLower.add(desiredLower);
			return desired;
		}
		const dot = desired.lastIndexOf(".");
		const hasExt = dot > desired.lastIndexOf("/");
		const base = hasExt ? desired.slice(0, dot) : desired;
		const extPart = hasExt ? desired.slice(dot) : "";
		for (let i = 1; i < 10_000; i += 1) {
			const candidate = `${base}_transcoded_${i}${extPart}`;
			const candLower = candidate.toLowerCase();
			if (!this.usedPathsLower.has(candLower)) {
				this.usedPathsLower.add(candLower);
				return candidate;
			}
		}
		return desired;
	}

	private transcodeEntry(entry: LazyMediaEntry): ResolvedMedia {
		const { path, ext, data } = entry;
		if (ext === "tif" || ext === "tiff") {
			try {
				const pngBytes = tiffFirstPageToPng(data);
				return { mediaPath: this.allocTargetPath(path, "png"), data: pngBytes };
			} catch {
				return { mediaPath: path, data };
			}
		}
		if (ext === "emf" || ext === "emz" || ext === "wmz") {
			try {
				const dec = decodeMetafileToSvg(data, ext);
				if (dec.rasterBytes && dec.rasterExt) {
					return { mediaPath: this.allocTargetPath(path, dec.rasterExt), data: dec.rasterBytes };
				}
				return { mediaPath: this.allocTargetPath(path, "svg"), data: dec.svgBytes };
			} catch {
				return { mediaPath: path, data };
			}
		}
		const bmpBytes = ensureBmpHeader(data);
		return { mediaPath: this.allocTargetPath(path, "bmp"), data: bmpBytes };
	}

	async resolve(target: string): Promise<ResolvedMedia | undefined> {
		if (this.disposed) return undefined;
		const entry = this.findEntry(target);
		if (!entry) return undefined;
		const cached = this.cache.get(entry.path);
		if (cached) return cached;
		let pending = this.inflight.get(entry.path);
		if (!pending) {
			pending = Promise.resolve()
				.then(() => this.transcodeEntry(entry))
				.then((resolved) => {
					if (!this.disposed && !this.cache.has(entry.path)) {
						this.cache.set(entry.path, resolved);
						this._loadedBytes += resolved.data.byteLength;
					}
					return resolved;
				})
				.finally(() => {
					this.inflight.delete(entry.path);
				});
			this.inflight.set(entry.path, pending);
		}
		return pending;
	}

	clear(): void {
		this.disposed = true;
		this.registeredPaths.clear();
		this.exactEntries.clear();
		this.lowerEntries.clear();
		this.cache.clear();
		this.inflight.clear();
		this.usedPathsLower.clear();
		this._loadedBytes = 0;
	}
}

export interface PptxMediaResources {
	readonly lazyMediaResolver: LazyTranscodingMediaResolver;
	readonly mediaUrlCache: Map<string, string>;
	registerMediaEntry(path: string, bytes: Uint8Array, mediaMap: Map<string, Uint8Array>): void;
	registerFontDataEntry(path: string, bytes: Uint8Array, fontsMap: Map<string, Uint8Array>): void;
	dispose(): void;
}

export function createPptxMediaResources(existingLowerPaths?: Iterable<string>): PptxMediaResources {
	const lazyMediaResolver = new LazyTranscodingMediaResolver(existingLowerPaths);
	const mediaUrlCache = new Map<string, string>();
	return {
		lazyMediaResolver,
		mediaUrlCache,
		registerMediaEntry(path, bytes, mediaMap) {
			const ext = getFileExtension(path);
			if (isLazyTranscodeMedia(ext, bytes)) {
				lazyMediaResolver.register(path, ext, bytes);
			} else {
				setWithDecodedAlias(mediaMap, path, bytes);
			}
		},
		registerFontDataEntry(path, bytes, fontsMap) {
			setWithDecodedAlias(fontsMap, path, bytes);
		},
		dispose() {
			lazyMediaResolver.clear();
			revokeBlobUrls(mediaUrlCache.values());
			mediaUrlCache.clear();
		},
	};
}

function toOwnedUint8Array(bytes: Uint8Array): Uint8Array<ArrayBuffer> {
	const copy = new Uint8Array(new ArrayBuffer(bytes.byteLength));
	copy.set(bytes);
	return copy;
}

function hasValidOpenTypeMagic(data: Uint8Array): boolean {
	if (data.byteLength < 12) return false;
	const b0 = data[0];
	const b1 = data[1];
	const b2 = data[2];
	const b3 = data[3];
	return (
		(b0 === 0x00 && b1 === 0x01 && b2 === 0x00 && b3 === 0x00) ||
		(b0 === 0x4f && b1 === 0x54 && b2 === 0x54 && b3 === 0x4f) ||
		(b0 === 0x74 && b1 === 0x72 && b2 === 0x75 && b3 === 0x65) ||
		(b0 === 0x74 && b1 === 0x74 && b2 === 0x63 && b3 === 0x66)
	);
}

function extractOdttfGuidBytes(filePath: string): Uint8Array | null {
	const decoded = decodePathSegments(filePath);
	const slash = decoded.lastIndexOf("/");
	const baseName = slash >= 0 ? decoded.slice(slash + 1) : decoded;
	const dot = baseName.lastIndexOf(".");
	const stem = dot >= 0 ? baseName.slice(0, dot) : baseName;
	const dashed = ODTTF_DASHED_GUID_RE.exec(stem);
	const hex = dashed
		? `${dashed[1]}${dashed[2]}${dashed[3]}${dashed[4]}${dashed[5]}`
		: (ODTTF_PLAIN_GUID_RE.exec(stem)?.[1] ?? null);
	if (!hex || hex.length !== 32) return null;
	const key = new Uint8Array(16);
	for (let i = 0; i < 16; i += 1) {
		key[i] = Number.parseInt(hex.slice(i * 2, i * 2 + 2), 16);
	}
	return key;
}

/**
 * De-obfuscates an ECMA-376 Part 2 §14.2.9 `.odttf` embedded OpenType font using the
 * 16-byte GUID encoded in its filename (reversed byte order per spec, with forward-order fallback).
 * Returns `null` if the payload is malformed or does not decode to a valid OpenType/TrueType header.
 */
export function deobfuscateOdttfFont(bytes: Uint8Array, filePath: string): Uint8Array<ArrayBuffer> | null {
	if (bytes.byteLength < 32) return null;
	const guidKey = extractOdttfGuidBytes(filePath);
	if (!guidKey) return null;

	const out = toOwnedUint8Array(bytes);
	for (let i = 0; i < 32; i += 1) {
		out[i] = (bytes[i] ?? 0) ^ (guidKey[15 - (i & 15)] ?? 0);
	}
	if (hasValidOpenTypeMagic(out)) return out;

	for (let i = 0; i < 32; i += 1) {
		out[i] = (bytes[i] ?? 0) ^ (guidKey[i & 15] ?? 0);
	}
	return hasValidOpenTypeMagic(out) ? out : null;
}

export function extractEmbeddedExtraFontFaces(
	presentationXml: string,
	presentationRelsXml: string,
	files: ReadonlyMap<string, Uint8Array>,
	lowerToPath: ReadonlyMap<string, string>
): FontFaceConfig[] {
	if (!presentationXml || !presentationRelsXml || !presentationXml.includes("embeddedFontLst")) {
		return [];
	}
	const presDoc = parseXmlDoc(presentationXml);
	if (!presDoc?.documentElement) return [];
	const fontLstEl = findFirstDescendant(presDoc.documentElement, "embeddedFontLst");
	if (!fontLstEl) return [];

	const rels = parseRelsMap(presentationRelsXml, "ppt/_rels/presentation.xml.rels", true);
	if (rels.size === 0) return [];

	const faces: FontFaceConfig[] = [];
	const seen = new Set<string>();

	for (const entryEl of getDirectChildren(fontLstEl)) {
		if (getLocalName(entryEl) !== "embeddedFont") continue;
		const fontEl = findDirectChild(entryEl, "font");
		const family = (fontEl?.getAttribute("typeface") ?? "").trim();
		if (!family) continue;

		for (const [variantTag, weight, style] of EMBEDDED_FONT_VARIANTS) {
			if (faces.length >= PPTX_EMBEDDED_FONT_LIMITS.maxFaces) return faces;
			const variantEl = findDirectChild(entryEl, variantTag);
			if (!variantEl) continue;
			const relId = getAttrByLocalName(variantEl, "id");
			if (!relId) continue;
			const rel = rels.get(relId);
			if (!rel) continue;

			const normPath = normalizeZipPath(rel.resolvedPath);
			const actualPath =
				lowerToPath.get(normPath.toLowerCase()) ??
				lowerToPath.get(decodePathSegments(normPath).toLowerCase());
			if (!actualPath) continue;

			const ext = getFileExtension(actualPath);
			if (ext !== "odttf" && ext !== "ttf" && ext !== "otf") continue;

			const rawBytes = files.get(actualPath);
			if (!rawBytes || rawBytes.byteLength === 0 || rawBytes.byteLength > PPTX_EMBEDDED_FONT_LIMITS.maxInputBytesPerFace) {
				continue;
			}

			const decoded =
				ext === "odttf"
					? (deobfuscateOdttfFont(rawBytes, actualPath) ?? deobfuscateOdttfFont(rawBytes, rel.target))
					: hasValidOpenTypeMagic(rawBytes)
						? toOwnedUint8Array(rawBytes)
						: null;
			if (!decoded) continue;

			const dedupKey = `${family.toLowerCase()}|${weight}|${style}`;
			if (seen.has(dedupKey)) continue;
			seen.add(dedupKey);
			faces.push({
				family,
				source: decoded,
				descriptors: { weight, style },
			});
		}
	}

	return faces;
}
