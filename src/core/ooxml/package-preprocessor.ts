import { unzipSync, zipSync, type Zippable } from "fflate";
import {
	CorruptedDocumentError, createEmptySanitizationReport, PasswordRequiredError,
	type OfficeExtension, type OfficeFormatFamily, type SanitizationReport,
} from "../../contracts/types";
import { ensureBmpHeader, isBmpBuffer, isDibBuffer } from "../media/dib-bmp";
import { decodeMetafileToSvg } from "../media/metafile-decoder";
import { tiffFirstPageToPng } from "../media/tiff-decoder";
import { decryptOoxmlPackage, detectOfficeEncryption, isZipContainer } from "./encryption-detector";
import { resolveMceXmlWithStats, type MceResolverOptions } from "./mce-resolver";
import {
	isActiveXPath, isVbaExecutablePath, normalizeZipPath, sanitizeContentTypesXml,
	sanitizeRelationshipsXml, sanitizeSvgWithReport, upgradeSvgBlipsInXml,
} from "./sanitizer";
import { normalizeSymbolFontsInXml } from "./symbol-font-unicode";

const MCE_TARGET_RE =
	/^(?:word\/[^/]+|ppt\/(?:slides|slideLayouts|slideMasters|notesSlides)\/[^/]+|xl\/drawings\/[^/]+|(?:word|ppt|xl)\/charts\/[^/]+)\.xml$/i;
const MEDIA_PATH_RE = /(?:^|\/)media\/[^/]+$/i;
const RELS_VBA_HINT_RE = /vba|activex|\/control|toolbar/i;

const utf8Dec = new TextDecoder("utf-8");
const utf16LeDec = new TextDecoder("utf-16le");
const utf16BeDec = new TextDecoder("utf-16be");
const xmlEnc = new TextEncoder();

export interface PreprocessOoxmlOptions {
	format?: OfficeFormatFamily | OfficeExtension; password?: string;
	resolveMce?: boolean; mceOptions?: MceResolverOptions;
	upgradeSvgBlips?: boolean; normalizeSymbolFonts?: boolean;
	transcodeUnsupportedMedia?: boolean; skipTranscodeExtensions?: ReadonlySet<string>;
	skipRepack?: boolean;
}
export interface TranscodedMediaEntry {
	originalPath: string; newPath: string;
	sourceFormat: "tiff" | "emf" | "wmf" | "emz" | "wmz" | "dib";
	targetFormat: "png" | "jpeg" | "gif" | "webp" | "svg" | "bmp";
}
export interface PreprocessOoxmlResult {
	data: Uint8Array; arrayBuffer: ArrayBuffer; sanitizationReport: SanitizationReport;
	transcodedMedia: TranscodedMediaEntry[]; mceResolvedCount: number;
	svgBlipsUpgradedCount: number; symbolFontsNormalizedCount: number; wasDecrypted: boolean;
	entries?: Map<string, Uint8Array>; lowerToPath?: Map<string, string>;
}

const toExactBuf = (b: Uint8Array): ArrayBuffer =>
	b.byteOffset === 0 && b.byteLength === b.buffer.byteLength && b.buffer instanceof ArrayBuffer ? b.buffer : b.slice().buffer;

const replaceExt = (path: string, ext: string): string => {
	const dot = path.lastIndexOf(".");
	return dot > path.lastIndexOf("/") ? `${path.slice(0, dot)}.${ext}` : `${path}.${ext}`;
};

function allocPath(desired: string, existingLower: ReadonlyMap<string, string>): string {
	if (!existingLower.has(desired.toLowerCase())) return desired;
	const dot = desired.lastIndexOf("."), hasExt = dot > desired.lastIndexOf("/");
	const base = hasExt ? desired.slice(0, dot) : desired, ext = hasExt ? desired.slice(dot) : "";
	for (let i = 1; i < 10_000; i++) if (!existingLower.has(`${base}_transcoded_${i}${ext}`.toLowerCase())) return `${base}_transcoded_${i}${ext}`;
	return `${base}_transcoded${ext}`;
}

function ownerFromRels(relsPath: string): string | null {
	const norm = normalizeZipPath(relsPath), lower = norm.toLowerCase();
	if (!lower.endsWith(".rels")) return null;
	const idx = lower.lastIndexOf("/_rels/");
	if (idx >= 0) { const name = norm.slice(idx + 7, -5); return name ? `${norm.slice(0, idx)}/${name}` : null; }
	return lower.startsWith("_rels/") ? norm.slice(6, -5) || null : null;
}

const companionRels = (partPath: string): string => {
	const norm = normalizeZipPath(partPath), slash = norm.lastIndexOf("/");
	return slash >= 0 ? `${norm.slice(0, slash)}/_rels/${norm.slice(slash + 1)}.rels` : `_rels/${norm}.rels`;
};

const decodeXml = (d: Uint8Array): string =>
	(d[0] === 0xff && d[1] === 0xfe) || (d[0] === 0x3c && d[1] === 0) ? utf16LeDec.decode(d)
	: (d[0] === 0xfe && d[1] === 0xff) || (d[0] === 0 && d[1] === 0x3c) ? utf16BeDec.decode(d)
	: utf8Dec.decode(d);

const encodeXml = (xml: string): Uint8Array =>
	xmlEnc.encode(xml.replace(/^<\?xml\s[^?]*\?>/, (d) => d.replace(/(\bencoding\s*=\s*)(["'])[^"']*\2/, "$1$2UTF-8$2")));

/** Full OOXML preprocessing pipeline: decrypt, strip macros/ActiveX, block trackers, sanitize SVGs, transcode media, resolve MCE. */
export async function preprocessOoxmlPackage(
	input: ArrayBuffer | Uint8Array,
	options?: PreprocessOoxmlOptions
): Promise<PreprocessOoxmlResult> {
	const format: OfficeFormatFamily | OfficeExtension = options?.format ?? "docx";
	let working = input instanceof Uint8Array ? input : new Uint8Array(input);
	let wasDecrypted = false;

	const enc = detectOfficeEncryption(working);
	if (enc.isEncrypted) {
		if (options?.password === undefined) {
			throw new PasswordRequiredError(format, enc.decryptable ? "missing" : "unsupported-encryption", enc.detail);
		}
		working = await decryptOoxmlPackage(working, options.password, format);
		wasDecrypted = true;
	}
	if (!isZipContainer(working)) {
		throw new CorruptedDocumentError("OOXML package does not have a valid ZIP signature.", format);
	}

	let rawEntries: Record<string, Uint8Array>;
	try { rawEntries = unzipSync(working); } catch (error) {
		throw new CorruptedDocumentError("Failed to decompress OOXML ZIP archive.", format, error);
	}

	const files = new Map<string, Uint8Array>();
	const lowerToPath = new Map<string, string>();
	const relsPaths: string[] = [], svgPaths: string[] = [], mediaPaths: string[] = [], mcePaths: string[] = [];

	for (const [raw, content] of Object.entries(rawEntries)) {
		const norm = normalizeZipPath(raw);
		if (!norm || raw.endsWith("/")) continue;
		files.set(norm, content);
		const lower = norm.toLowerCase();
		lowerToPath.set(lower, norm);
		if (lower.endsWith(".rels")) relsPaths.push(norm);
		else if (lower.endsWith(".svg")) svgPaths.push(norm);
		else if (MEDIA_PATH_RE.test(norm)) mediaPaths.push(norm);
		if (MCE_TARGET_RE.test(norm)) mcePaths.push(norm);
	}

	const report = createEmptySanitizationReport();
	const removedLower = new Set<string>();
	const renamedLower = new Map<string, string>();
	const addedExts = new Set<string>();
	const transcodedMedia: TranscodedMediaEntry[] = [];
	const decodedRels = new Map<string, string>();

	const removePart = (target: string): void => {
		const lower = normalizeZipPath(target).toLowerCase();
		removedLower.add(lower);
		const actual = lowerToPath.get(lower);
		if (actual) { files.delete(actual); lowerToPath.delete(lower); }
		const compLower = companionRels(target).toLowerCase();
		const compActual = lowerToPath.get(compLower);
		if (compActual) {
			files.delete(compActual); lowerToPath.delete(compLower);
			decodedRels.delete(compActual); removedLower.add(compLower);
		}
	};

	// Pass 1: Identify & strip VBA/ActiveX targets in *.rels and direct executable paths.
	for (const path of relsPaths) {
		const data = files.get(path);
		if (!data) continue;
		const xml = decodeXml(data);
		decodedRels.set(path, xml);
		if (!RELS_VBA_HINT_RE.test(xml) && !xml.includes("&")) continue;
		const preview = sanitizeRelationshipsXml(xml, path);
		if (preview.macrosStripped) { report.macrosStripped = true; preview.removedVbaTargets.forEach(removePart); }
		if (preview.activeXStripped) { report.activeXStripped = true; preview.removedActiveXTargets.forEach(removePart); }
	}
	for (const path of Array.from(files.keys())) {
		if (isVbaExecutablePath(path)) { report.macrosStripped = true; removePart(path); }
		else if (isActiveXPath(path)) { report.activeXStripped = true; removePart(path); }
	}

	// Pass 2: Sanitize original embedded SVG parts.
	for (const path of svgPaths) {
		const data = files.get(path);
		if (!data) continue;
		const san = sanitizeSvgWithReport(decodeXml(data));
		files.set(path, encodeXml(san.svg));
		report.svgsSanitized++;
		report.externalTrackingBlocked += san.externalRefsBlocked;
	}

	// Pass 3: Transcode browser-unsupported media inside */media/*.
	if (options?.transcodeUnsupportedMedia ?? true) {
		const replaceMedia = (
			orig: string,
			sourceFormat: TranscodedMediaEntry["sourceFormat"],
			targetFormat: TranscodedMediaEntry["targetFormat"],
			bytes: Uint8Array
		): void => {
			const origLower = orig.toLowerCase();
			const newPath = allocPath(replaceExt(orig, targetFormat), lowerToPath);
			files.delete(orig); lowerToPath.delete(origLower);
			files.set(newPath, bytes); lowerToPath.set(newPath.toLowerCase(), newPath);
			renamedLower.set(origLower, newPath);
			addedExts.add(targetFormat);
			transcodedMedia.push({ originalPath: orig, newPath, sourceFormat, targetFormat });
		};
		const skipExts = options?.skipTranscodeExtensions;
		for (const path of mediaPaths) {
			const data = files.get(path);
			if (!data) continue;
			const name = path.slice(path.lastIndexOf("/") + 1);
			const dot = name.lastIndexOf(".");
			const ext = dot >= 0 ? name.slice(dot + 1).toLowerCase() : "";
			if (skipExts?.has(ext)) continue;
			if (ext === "tif" || ext === "tiff") {
				try { replaceMedia(path, "tiff", "png", tiffFirstPageToPng(data)); } catch { /* preserve malformed TIFF */ }
			} else if (ext === "emf" || ext === "wmf" || ext === "emz" || ext === "wmz") {
				const dec = decodeMetafileToSvg(data, ext);
				if (dec.rasterBytes && dec.rasterExt) replaceMedia(path, ext, dec.rasterExt, dec.rasterBytes);
				else replaceMedia(path, ext, "svg", dec.svgBytes);
			} else if (ext === "dib") {
				replaceMedia(path, "dib", "bmp", ensureBmpHeader(data));
			} else if (ext === "bmp" && !isBmpBuffer(data) && isDibBuffer(data)) {
				files.set(path, ensureBmpHeader(data));
			}
		}
	}

	// Pass 4: Sanitize *.rels, block external tracking, rewrite transcoded targets, collect SVG relIds.
	const svgRelIdsByOwner = new Map<string, Set<string>>();
	for (const path of relsPaths) {
		const xml = decodedRels.get(path);
		if (xml === undefined || !files.has(path)) continue;
		const san = sanitizeRelationshipsXml(xml, path, { removedPartPathsLower: removedLower, renamedPartsLower: renamedLower });
		if (san.macrosStripped) report.macrosStripped = true;
		if (san.activeXStripped) report.activeXStripped = true;
		report.externalTrackingBlocked += san.externalTrackingBlocked;
		if (san.changed) files.set(path, encodeXml(san.xml));
		const owner = ownerFromRels(path);
		if (owner && san.svgRelIds.size > 0) svgRelIdsByOwner.set(owner.toLowerCase(), san.svgRelIds);
	}

	// Pass 5: Resolve mc:AlternateContent, upgrade <asvg:svgBlip>, and normalize legacy symbol fonts in target XML parts.
	const doMce = options?.resolveMce ?? true;
	const doBlips = options?.upgradeSvgBlips ?? true;
	const doSymbolFonts = options?.normalizeSymbolFonts ?? true;
	let mceResolvedCount = 0;
	let svgBlipsUpgradedCount = 0;
	let symbolFontsNormalizedCount = 0;
	for (const path of mcePaths) {
		const data = files.get(path);
		if (!data) continue;
		let xml = decodeXml(data);
		let changed = false;
		if (doMce) {
			const mce = resolveMceXmlWithStats(xml, options?.mceOptions);
			if (mce.resolvedCount > 0) { xml = mce.xml; mceResolvedCount += mce.resolvedCount; changed = true; }
		}
		if (doBlips) {
			const validIds = svgRelIdsByOwner.get(path.toLowerCase());
			if (validIds?.size) {
				const blip = upgradeSvgBlipsInXml(xml, validIds);
				if (blip.upgradedCount > 0) { xml = blip.xml; svgBlipsUpgradedCount += blip.upgradedCount; changed = true; }
			}
		}
		if (doSymbolFonts) {
			const sym = normalizeSymbolFontsInXml(xml);
			if (sym.convertedCount > 0) { xml = sym.xml; symbolFontsNormalizedCount += sym.convertedCount; changed = true; }
		}
		if (changed) files.set(path, encodeXml(xml));
	}

	// Pass 6: Synchronize [Content_Types].xml.
	const ctPath = lowerToPath.get("[content_types].xml");
	const ctData = ctPath ? files.get(ctPath) : undefined;
	if (ctPath && ctData) {
		files.set(ctPath, encodeXml(sanitizeContentTypesXml(decodeXml(ctData), {
			removedPartPathsLower: removedLower, renamedPartsLower: renamedLower, addedExtensions: addedExts,
			stripMacroMainTypes: true, strippedVba: report.macrosStripped, strippedActiveX: report.activeXStripped,
		})));
	}

	if (options?.skipRepack) {
		return {
			data: new Uint8Array(0), arrayBuffer: new ArrayBuffer(0), sanitizationReport: report,
			transcodedMedia, mceResolvedCount, svgBlipsUpgradedCount, symbolFontsNormalizedCount, wasDecrypted,
			entries: files, lowerToPath,
		};
	}

	// Pass 7: Re-pack in-memory ZIP using STORE (level 0) to skip re-deflating already-compressed media.
	const zippable: Zippable = {};
	for (const [path, content] of files) zippable[path] = content;
	const outputZip = zipSync(zippable, { level: 0 });
	return {
		data: outputZip, arrayBuffer: toExactBuf(outputZip), sanitizationReport: report,
		transcodedMedia, mceResolvedCount, svgBlipsUpgradedCount, symbolFontsNormalizedCount, wasDecrypted,
		entries: files, lowerToPath,
	};
}
