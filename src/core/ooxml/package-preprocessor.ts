import { unzipSync, zipSync, type Zippable } from "fflate";
import {
	CorruptedDocumentError,
	createEmptySanitizationReport,
	PasswordRequiredError,
	type OfficeExtension,
	type OfficeFormatFamily,
	type SanitizationReport,
} from "../../contracts/types";
import { ensureBmpHeader, isBmpBuffer, isDibBuffer } from "../media/dib-bmp";
import { decodeMetafileToSvg } from "../media/metafile-decoder";
import { tiffFirstPageToPng } from "../media/tiff-decoder";
import {
	decryptOoxmlPackage,
	detectOfficeEncryption,
	isZipContainer,
} from "./encryption-detector";
import { resolveMceXmlWithStats, type MceResolverOptions } from "./mce-resolver";
import {
	isActiveXPath,
	isVbaExecutablePath,
	normalizeZipPath,
	sanitizeContentTypesXml,
	sanitizeRelationshipsXml,
	sanitizeSvgWithReport,
	upgradeSvgBlipsInXml,
} from "./sanitizer";

const XML_ENCODING_PATTERN = /^(<\?xml\s+[^?]*?\bencoding\s*=\s*["'])([A-Za-z][A-Za-z0-9._-]*)(["'])/i;

function normalizeXmlEncoding(data: Uint8Array, encoder: TextEncoder): Uint8Array {
	let encoding: string | undefined;
	if ((data[0] === 0xff && data[1] === 0xfe) || (data[0] === 0x3c && data[1] === 0)) {
		encoding = "utf-16le";
	} else if ((data[0] === 0xfe && data[1] === 0xff) || (data[0] === 0 && data[1] === 0x3c)) {
		encoding = "utf-16be";
	} else if (data[0] === 0x3c && data[1] === 0x3f) {
		const end = data.indexOf(0x3e);
		if (end !== -1) {
			const declaration = new TextDecoder().decode(data.subarray(0, end + 1));
			encoding = XML_ENCODING_PATTERN.exec(declaration)?.[2];
		}
	}
	if (!encoding || /^utf-?8$/i.test(encoding)) {
		return data;
	}

	const xml = new TextDecoder(encoding).decode(data);
	return encoder.encode(xml.replace(XML_ENCODING_PATTERN, "$1UTF-8$3"));
}

const MCE_TARGET_PATTERNS: readonly RegExp[] = [
	/^word\/[^/]+\.xml$/i,
	/^ppt\/slides\/[^/]+\.xml$/i,
	/^ppt\/slideLayouts\/[^/]+\.xml$/i,
	/^ppt\/slideMasters\/[^/]+\.xml$/i,
	/^ppt\/notesSlides\/[^/]+\.xml$/i,
	/^xl\/drawings\/[^/]+\.xml$/i,
	/^(?:word|ppt|xl)\/charts\/[^/]+\.xml$/i,
];

const MEDIA_PATH_PATTERN = /(?:^|\/)media\/[^/]+$/i;

export interface PreprocessOoxmlOptions {
	/** Optional extension or format hint for error metadata. */
	format?: OfficeFormatFamily | OfficeExtension;
	/** Optional password used to decrypt ECMA-376 Agile/Standard encrypted packages. */
	password?: string;
	/** Resolve ISO/IEC 29500-3 `mc:AlternateContent` blocks (default: true). */
	resolveMce?: boolean;
	/** Custom MCE resolver allowlists. */
	mceOptions?: MceResolverOptions;
	/** Upgrade `<a:blip>` to `<asvg:svgBlip>` vector target when available (default: true). */
	upgradeSvgBlips?: boolean;
	/** Transcode TIFF/EMF/WMF/EMZ/WMZ/DIB embedded media into PNG/SVG/BMP (default: true). */
	transcodeUnsupportedMedia?: boolean;
}

export interface TranscodedMediaEntry {
	originalPath: string;
	newPath: string;
	sourceFormat: "tiff" | "emf" | "wmf" | "emz" | "wmz" | "dib";
	targetFormat: "png" | "svg" | "bmp";
}

export interface PreprocessOoxmlResult {
	data: Uint8Array;
	arrayBuffer: ArrayBuffer;
	sanitizationReport: SanitizationReport;
	transcodedMedia: TranscodedMediaEntry[];
	mceResolvedCount: number;
	svgBlipsUpgradedCount: number;
	wasDecrypted: boolean;
}

function toExactArrayBuffer(bytes: Uint8Array): ArrayBuffer {
	const copy = new ArrayBuffer(bytes.byteLength);
	new Uint8Array(copy).set(bytes);
	return copy;
}

function getExtensionLower(path: string): string {
	const lastSlash = path.lastIndexOf("/");
	const fileName = lastSlash >= 0 ? path.slice(lastSlash + 1) : path;
	const lastDot = fileName.lastIndexOf(".");
	return lastDot >= 0 ? fileName.slice(lastDot + 1).toLowerCase() : "";
}

function replaceExtension(path: string, newExt: string): string {
	const lastSlash = path.lastIndexOf("/");
	const lastDot = path.lastIndexOf(".");
	if (lastDot > lastSlash) {
		return `${path.slice(0, lastDot)}.${newExt}`;
	}
	return `${path}.${newExt}`;
}

function allocateUniquePath(
	desiredPath: string,
	existingLowerPaths: { has(key: string): boolean }
): string {
	if (!existingLowerPaths.has(desiredPath.toLowerCase())) {
		return desiredPath;
	}
	const lastSlash = desiredPath.lastIndexOf("/");
	const lastDot = desiredPath.lastIndexOf(".");
	const base = lastDot > lastSlash ? desiredPath.slice(0, lastDot) : desiredPath;
	const ext = lastDot > lastSlash ? desiredPath.slice(lastDot) : "";

	let counter = 1;
	while (counter < 10_000) {
		const candidate = `${base}_transcoded_${counter}${ext}`;
		if (!existingLowerPaths.has(candidate.toLowerCase())) {
			return candidate;
		}
		counter++;
	}
	return `${base}_transcoded${ext}`;
}

function getOwnerPartPathFromRels(relsPath: string): string | null {
	const normalized = normalizeZipPath(relsPath);
	const lower = normalized.toLowerCase();
	if (!lower.endsWith(".rels")) {
		return null;
	}
	const relsSegmentIdx = lower.lastIndexOf("/_rels/");
	if (relsSegmentIdx >= 0) {
		const dir = normalized.slice(0, relsSegmentIdx);
		const fileName = normalized.slice(relsSegmentIdx + "/_rels/".length, -".rels".length);
		return fileName ? `${dir}/${fileName}` : null;
	}
	if (lower.startsWith("_rels/")) {
		const fileName = normalized.slice("_rels/".length, -".rels".length);
		return fileName || null;
	}
	return null;
}

function getCompanionRelsPath(partPath: string): string {
	const normalized = normalizeZipPath(partPath);
	const lastSlash = normalized.lastIndexOf("/");
	if (lastSlash >= 0) {
		const dir = normalized.slice(0, lastSlash);
		const name = normalized.slice(lastSlash + 1);
		return `${dir}/_rels/${name}.rels`;
	}
	return `_rels/${normalized}.rels`;
}

function shouldRunMceResolution(zipPath: string): boolean {
	for (const pattern of MCE_TARGET_PATTERNS) {
		if (pattern.test(zipPath)) {
			return true;
		}
	}
	return false;
}

/**
 * Full OOXML preprocessing pipeline for `.docx`, `.docm`, `.dotx`, `.dotm`, `.pptx`, `.pptm`,
 * `.ppsx`, `.potx`, `.potm`, `.xlsx`, `.xlsm`, `.xltx`, and `.xltm`:
 * 1. Detects encryption and decrypts ECMA-376 Agile/Standard containers when `password` is supplied.
 * 2. Strips VBA macro payloads (`vbaProject.bin`, `vbaData.xml`, VBA-linked `.bin`) and ActiveX controls.
 * 3. Blocks covert external relationships (tracking pixels, remote templates/OLE/frames) while keeping normal hyperlinks.
 * 4. Sanitizes embedded `.svg` files with DOMPurify and strips external SVG network URLs.
 * 5. Transcodes browser-unsupported media (`.tif`, `.tiff`, `.emf`, `.wmf`, `.emz`, `.wmz`, `.dib`) to `.png`/`.svg`/`.bmp`.
 * 6. Resolves ISO/IEC 29500-3 `mc:AlternateContent` elements inside-out and upgrades `<asvg:svgBlip>` references.
 */
export async function preprocessOoxmlPackage(
	input: ArrayBuffer | Uint8Array,
	options?: PreprocessOoxmlOptions
): Promise<PreprocessOoxmlResult> {
	const format: OfficeFormatFamily | OfficeExtension = options?.format ?? "docx";
	const resolveMce = options?.resolveMce ?? true;
	const upgradeSvgBlips = options?.upgradeSvgBlips ?? true;
	const transcodeUnsupportedMedia = options?.transcodeUnsupportedMedia ?? true;

	let workingBytes = input instanceof Uint8Array ? input : new Uint8Array(input);
	let wasDecrypted = false;

	const encryption = detectOfficeEncryption(workingBytes);
	if (encryption.isEncrypted) {
		if (options?.password === undefined) {
			throw new PasswordRequiredError(
				format,
				encryption.decryptable ? "missing" : "unsupported-encryption",
				encryption.detail
			);
		}
		workingBytes = await decryptOoxmlPackage(workingBytes, options.password, format);
		wasDecrypted = true;
	}

	if (!isZipContainer(workingBytes)) {
		throw new CorruptedDocumentError(
			"OOXML package does not have a valid ZIP signature.",
			format
		);
	}

	let rawEntries: Record<string, Uint8Array>;
	try {
		rawEntries = unzipSync(workingBytes);
	} catch (error) {
		throw new CorruptedDocumentError("Failed to decompress OOXML ZIP archive.", format, error);
	}

	const decoder = new TextDecoder("utf-8");
	const encoder = new TextEncoder();

	const files = new Map<string, Uint8Array>();
	const lowerToPath = new Map<string, string>();

	for (const [rawPath, content] of Object.entries(rawEntries)) {
		const normalized = normalizeZipPath(rawPath);
		if (!normalized || rawPath.endsWith("/")) {
			continue;
		}
		// Normalize XML before any pass reads or rewrites the entry as UTF-8.
		const isXml = /\.(?:xml|rels|svg)$/i.test(normalized);
		files.set(normalized, isXml ? normalizeXmlEncoding(content, encoder) : content);
		lowerToPath.set(normalized.toLowerCase(), normalized);
	}

	const report = createEmptySanitizationReport();
	const removedPartPathsLower = new Set<string>();
	const renamedPartsLower = new Map<string, string>();
	const addedExtensions = new Set<string>();
	const transcodedMedia: TranscodedMediaEntry[] = [];

	const removePartAndCompanionRels = (targetPath: string): void => {
		const targetLower = normalizeZipPath(targetPath).toLowerCase();
		removedPartPathsLower.add(targetLower);
		const actual = lowerToPath.get(targetLower);
		if (actual) {
			files.delete(actual);
			lowerToPath.delete(targetLower);
		}
		const companionLower = getCompanionRelsPath(targetPath).toLowerCase();
		const companionActual = lowerToPath.get(companionLower);
		if (companionActual) {
			files.delete(companionActual);
			lowerToPath.delete(companionLower);
			removedPartPathsLower.add(companionLower);
		}
	};

	// Pass 1: Identify VBA & ActiveX targets referenced in *.rels, plus direct executable paths.
	for (const [path, data] of Array.from(files.entries())) {
		if (!path.toLowerCase().endsWith(".rels")) {
			continue;
		}
		const relsXml = decoder.decode(data);
		const preview = sanitizeRelationshipsXml(relsXml, path);
		if (preview.macrosStripped) {
			report.macrosStripped = true;
			for (const vbaTarget of preview.removedVbaTargets) {
				removePartAndCompanionRels(vbaTarget);
			}
		}
		if (preview.activeXStripped) {
			report.activeXStripped = true;
			for (const activeXTarget of preview.removedActiveXTargets) {
				removePartAndCompanionRels(activeXTarget);
			}
		}
	}

	for (const path of Array.from(files.keys())) {
		if (isVbaExecutablePath(path)) {
			report.macrosStripped = true;
			removePartAndCompanionRels(path);
		} else if (isActiveXPath(path)) {
			report.activeXStripped = true;
			removePartAndCompanionRels(path);
		}
	}

	// Pass 2: Sanitize all embedded SVG parts (e.g. Pandoc word/media/*.svg).
	for (const [path, data] of Array.from(files.entries())) {
		if (!path.toLowerCase().endsWith(".svg")) {
			continue;
		}
		const svgText = decoder.decode(data);
		const sanitized = sanitizeSvgWithReport(svgText);
		files.set(path, encoder.encode(sanitized.svg));
		report.svgsSanitized++;
		report.externalTrackingBlocked += sanitized.externalRefsBlocked;
	}

	// Pass 3: Transcode browser-unsupported media inside */media/*.
	if (transcodeUnsupportedMedia) {
		for (const [path, data] of Array.from(files.entries())) {
			if (!MEDIA_PATH_PATTERN.test(path)) {
				continue;
			}
			const ext = getExtensionLower(path);
			const pathLower = path.toLowerCase();

			if (ext === "tif" || ext === "tiff") {
				try {
					const pngBytes = tiffFirstPageToPng(data);
					const newPath = allocateUniquePath(
						replaceExtension(path, "png"),
						lowerToPath
					);
					files.delete(path);
					lowerToPath.delete(pathLower);
					files.set(newPath, pngBytes);
					lowerToPath.set(newPath.toLowerCase(), newPath);
					renamedPartsLower.set(pathLower, newPath);
					addedExtensions.add("png");
					transcodedMedia.push({
						originalPath: path,
						newPath,
						sourceFormat: "tiff",
						targetFormat: "png",
					});
				} catch {
					// Preserve original bytes if TIFF decoding fails on a malformed image.
				}
				continue;
			}

			if (ext === "emf" || ext === "wmf" || ext === "emz" || ext === "wmz") {
				const decoded = decodeMetafileToSvg(data, ext);
				const newPath = allocateUniquePath(
					replaceExtension(path, "svg"),
					lowerToPath
				);
				files.delete(path);
				lowerToPath.delete(pathLower);
				files.set(newPath, decoded.svgBytes);
				lowerToPath.set(newPath.toLowerCase(), newPath);
				renamedPartsLower.set(pathLower, newPath);
				addedExtensions.add("svg");
				transcodedMedia.push({
					originalPath: path,
					newPath,
					sourceFormat: ext,
					targetFormat: "svg",
				});
				continue;
			}

			if (ext === "dib") {
				const bmpBytes = ensureBmpHeader(data);
				const newPath = allocateUniquePath(
					replaceExtension(path, "bmp"),
					lowerToPath
				);
				files.delete(path);
				lowerToPath.delete(pathLower);
				files.set(newPath, bmpBytes);
				lowerToPath.set(newPath.toLowerCase(), newPath);
				renamedPartsLower.set(pathLower, newPath);
				addedExtensions.add("bmp");
				transcodedMedia.push({
					originalPath: path,
					newPath,
					sourceFormat: "dib",
					targetFormat: "bmp",
				});
				continue;
			}

			if (ext === "bmp" && !isBmpBuffer(data) && isDibBuffer(data)) {
				files.set(path, ensureBmpHeader(data));
			}
		}
	}

	// Pass 4: Sanitize all *.rels files, block external tracking, and update transcoded targets.
	const svgRelIdsByOwnerPart = new Map<string, Set<string>>();
	for (const [path, data] of Array.from(files.entries())) {
		if (!path.toLowerCase().endsWith(".rels")) {
			continue;
		}
		const relsXml = decoder.decode(data);
		const sanitized = sanitizeRelationshipsXml(relsXml, path, {
			removedPartPathsLower,
			renamedPartsLower,
		});

		if (sanitized.macrosStripped) {
			report.macrosStripped = true;
		}
		if (sanitized.activeXStripped) {
			report.activeXStripped = true;
		}
		report.externalTrackingBlocked += sanitized.externalTrackingBlocked;

		if (sanitized.changed) {
			files.set(path, encoder.encode(sanitized.xml));
		}

		const ownerPart = getOwnerPartPathFromRels(path);
		if (ownerPart && sanitized.svgRelIds.size > 0) {
			svgRelIdsByOwnerPart.set(ownerPart.toLowerCase(), sanitized.svgRelIds);
		}
	}

	// Pass 5: Resolve mc:AlternateContent & upgrade <asvg:svgBlip> in target XML parts.
	let mceResolvedCount = 0;
	let svgBlipsUpgradedCount = 0;

	for (const [path, data] of Array.from(files.entries())) {
		if (!shouldRunMceResolution(path)) {
			continue;
		}
		let xml = decoder.decode(data);
		let xmlChanged = false;

		if (resolveMce) {
			const mceResult = resolveMceXmlWithStats(xml, options?.mceOptions);
			if (mceResult.resolvedCount > 0) {
				xml = mceResult.xml;
				mceResolvedCount += mceResult.resolvedCount;
				xmlChanged = true;
			}
		}

		if (upgradeSvgBlips) {
			const validSvgRelIds = svgRelIdsByOwnerPart.get(path.toLowerCase());
			if (validSvgRelIds && validSvgRelIds.size > 0) {
				const blipResult = upgradeSvgBlipsInXml(xml, validSvgRelIds);
				if (blipResult.upgradedCount > 0) {
					xml = blipResult.xml;
					svgBlipsUpgradedCount += blipResult.upgradedCount;
					xmlChanged = true;
				}
			}
		}

		if (xmlChanged) {
			files.set(path, encoder.encode(xml));
		}
	}

	// Pass 6: Clean and synchronize [Content_Types].xml.
	const contentTypesPath = lowerToPath.get("[content_types].xml");
	if (contentTypesPath) {
		const ctData = files.get(contentTypesPath);
		if (ctData) {
			const updatedCtXml = sanitizeContentTypesXml(decoder.decode(ctData), {
				removedPartPathsLower,
				renamedPartsLower,
				addedExtensions,
				stripMacroMainTypes: true,
				strippedVba: report.macrosStripped,
				strippedActiveX: report.activeXStripped,
			});
			files.set(contentTypesPath, encoder.encode(updatedCtXml));
		}
	}

	// Pass 7: Re-pack sanitized OOXML ZIP archive.
	const zippable: Zippable = {};
	for (const [path, content] of files.entries()) {
		zippable[path] = content;
	}
	const outputZip = zipSync(zippable, { level: 6 });

	return {
		data: outputZip,
		arrayBuffer: toExactArrayBuffer(outputZip),
		sanitizationReport: report,
		transcodedMedia,
		mceResolvedCount,
		svgBlipsUpgradedCount,
		wasDecrypted,
	};
}
