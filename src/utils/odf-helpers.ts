import { unzipSync } from "fflate";
import {
	CorruptedDocumentError,
	createEmptySanitizationReport,
	PasswordRequiredError,
	type OfficeExtension,
	type SanitizationReport,
} from "../contracts/types";
import { normalizeZipPath, sanitizeSvgWithReport } from "../core/ooxml";
import { toUint8Array, utf8Decoder, utf8Encoder } from "./dom";
import {
	getAttrByLocalName,
	getLocalName,
	getZipText,
	indexZipEntries,
	parseXmlDoc,
	transcodeOfficeImage,
} from "./ooxml-helpers";

export interface OpenedOdfPackage {
	readonly files: ReadonlyMap<string, Uint8Array>;
	readonly lowerToPath: ReadonlyMap<string, string>;
	readonly contentDoc: Document;
	readonly stylesDoc: Document | null;
	readonly sanitizationReport: SanitizationReport;
	getText(path: string): string | null;
	getBytes(path: string): Uint8Array | null;
	resolveInternalHref(rawHref: string | null | undefined): string | null;
}

const EXTERNAL_URI_RE = /^(?:[a-z][a-z0-9+.-]*:|\/\/)/i;

function safeDecodeUriPath(raw: string): string {
	try {
		return decodeURIComponent(raw);
	} catch {
		return raw
			.split("/")
			.map((segment) => {
				try {
					return decodeURIComponent(segment);
				} catch {
					return segment.replace(/(?:%[0-9a-fA-F]{2})+/g, (seq) => {
						try {
							return decodeURIComponent(seq);
						} catch {
							return seq;
						}
					});
				}
			})
			.join("/");
	}
}

function escapesZipRoot(rawPath: string): boolean {
	let depth = 0;
	for (const seg of rawPath.replace(/\\/g, "/").replace(/^\/+/, "").split("/")) {
		if (!seg || seg === ".") continue;
		if (seg === "..") {
			depth -= 1;
			if (depth < 0) return true;
		} else {
			depth += 1;
		}
	}
	return false;
}

const ODF_MIME_BY_EXT: Readonly<Record<string, string>> = {
	png: "image/png",
	jpg: "image/jpeg",
	jpeg: "image/jpeg",
	gif: "image/gif",
	webp: "image/webp",
	svg: "image/svg+xml",
	bmp: "image/bmp",
	tif: "image/tiff",
	tiff: "image/tiff",
	emf: "image/x-emf",
	wmf: "image/x-wmf",
};

export function guessOdfMediaMimeType(path: string): string {
	const ext = path.split(".").pop()?.toLowerCase() ?? "";
	return ODF_MIME_BY_EXT[ext] ?? "application/octet-stream";
}

export function normalizeOdfColor(raw: string | null | undefined): string | undefined {
	if (!raw) return undefined;
	const trimmed = raw.trim();
	if (!trimmed || trimmed.toLowerCase() === "transparent" || trimmed.toLowerCase() === "none") {
		return undefined;
	}
	if (/^#[0-9a-fA-F]{6}$/.test(trimmed)) return trimmed.toUpperCase();
	if (/^#[0-9a-fA-F]{3}$/.test(trimmed)) {
		const r = trimmed[1]!;
		const g = trimmed[2]!;
		const b = trimmed[3]!;
		return `#${r}${r}${g}${g}${b}${b}`.toUpperCase();
	}
	return undefined;
}

export function parseOdfLengthToPx(value: string | null | undefined): number | undefined {
	if (!value) return undefined;
	const match = /^\s*(-?\d+(?:\.\d+)?)\s*(cm|mm|in|pt|pc|px)?\s*$/i.exec(value);
	if (!match) return undefined;
	const num = Number.parseFloat(match[1] ?? "");
	if (!Number.isFinite(num)) return undefined;
	const unit = (match[2] ?? "px").toLowerCase();
	switch (unit) {
		case "in":
			return num * 96;
		case "cm":
			return (num * 96) / 2.54;
		case "mm":
			return (num * 96) / 25.4;
		case "pt":
			return (num * 96) / 72;
		case "pc":
			return num * 16;
		default:
			return num;
	}
}

export function parseOdfLengthToPt(value: string | null | undefined): number | undefined {
	const px = parseOdfLengthToPx(value);
	return px === undefined ? undefined : (px * 72) / 96;
}

export function sanitizeOdfImageAsset(
	path: string,
	rawBytes: Uint8Array,
	report: SanitizationReport
): { bytes: Uint8Array; mimeType: string; ext: string } {
	const ext = path.split(".").pop()?.toLowerCase() ?? "png";
	if (ext === "svg") {
		const sanitized = sanitizeSvgWithReport(utf8Decoder.decode(rawBytes));
		report.svgsSanitized += 1;
		report.externalTrackingBlocked += sanitized.externalRefsBlocked;
		return {
			bytes: utf8Encoder.encode(sanitized.svg),
			mimeType: "image/svg+xml",
			ext: "svg",
		};
	}
	const fallbackMime = guessOdfMediaMimeType(path);
	const transcoded = transcodeOfficeImage(rawBytes, ext, fallbackMime);
	const outExt =
		transcoded.mimeType === "image/svg+xml"
			? "svg"
			: transcoded.mimeType === "image/png"
				? "png"
				: ext;
	return {
		bytes: transcoded.bytes,
		mimeType: transcoded.mimeType,
		ext: outExt,
	};
}

function collectOdfNodeText(node: Node, out: string[]): void {
	if (node.nodeType === 3) {
		if (node.nodeValue) out.push(node.nodeValue);
		return;
	}
	if (node.nodeType !== 1) return;
	const el = node as Element;
	const local = getLocalName(el);
	if (local === "s") {
		const countRaw = getAttrByLocalName(el, "c");
		const count = Math.min(Math.max(Number.parseInt(countRaw ?? "1", 10) || 1, 1), 256);
		out.push(" ".repeat(count));
		return;
	}
	if (local === "tab") {
		out.push("\t");
		return;
	}
	if (local === "line-break") {
		out.push("\n");
		return;
	}
	if (local === "annotation" || local === "note-body") {
		return;
	}
	for (let i = 0; i < el.childNodes.length; i += 1) {
		const child = el.childNodes[i];
		if (child) collectOdfNodeText(child, out);
	}
}

export function extractOdfInlineText(element: Element): string {
	const out: string[] = [];
	for (let i = 0; i < element.childNodes.length; i += 1) {
		const child = element.childNodes[i];
		if (child) collectOdfNodeText(child, out);
	}
	return out.join("");
}

export function openOdfPackage(input: ArrayBuffer | Uint8Array, extension: OfficeExtension): OpenedOdfPackage {
	const rawBytes = toUint8Array(input);
	let unzipped: Record<string, Uint8Array>;
	try {
		unzipped = unzipSync(rawBytes);
	} catch (error) {
		throw new CorruptedDocumentError(
			`Failed to open .${extension} OpenDocument archive.`,
			extension,
			error
		);
	}

	const { files, lowerToPath } = indexZipEntries(unzipped);
	const sanitizationReport = createEmptySanitizationReport();

	for (const path of files.keys()) {
		const lower = path.toLowerCase();
		if (lower.startsWith("scripts/") || lower.startsWith("basic/") || lower.endsWith(".xba")) {
			sanitizationReport.macrosStripped = true;
		}
	}

	const manifestXml = getZipText(files, lowerToPath, "META-INF/manifest.xml");
	if (manifestXml) {
		const manifestDoc = parseXmlDoc(manifestXml);
		if (manifestDoc) {
			const nodes = manifestDoc.getElementsByTagName("*");
			for (let i = 0; i < nodes.length; i += 1) {
				const node = nodes[i];
				if (node && getLocalName(node) === "encryption-data") {
					throw new PasswordRequiredError(
						extension,
						"unsupported-encryption",
						`Encrypted .${extension} OpenDocument files are not supported yet.`
					);
				}
			}
		} else if (manifestXml.includes("encryption-data")) {
			throw new PasswordRequiredError(
				extension,
				"unsupported-encryption",
				`Encrypted .${extension} OpenDocument files are not supported yet.`
			);
		}
	}

	const contentXml = getZipText(files, lowerToPath, "content.xml");
	if (!contentXml) {
		throw new CorruptedDocumentError(
			`Missing content.xml in .${extension} OpenDocument package.`,
			extension
		);
	}
	const contentDoc = parseXmlDoc(contentXml);
	if (!contentDoc) {
		throw new CorruptedDocumentError(
			`Malformed content.xml in .${extension} OpenDocument package.`,
			extension
		);
	}

	const stylesXml = getZipText(files, lowerToPath, "styles.xml");
	const stylesDoc = stylesXml ? parseXmlDoc(stylesXml) : null;

	const getText = (targetPath: string): string | null => getZipText(files, lowerToPath, targetPath);
	const getBytes = (targetPath: string): Uint8Array | null => {
		const actual = lowerToPath.get(normalizeZipPath(targetPath).toLowerCase());
		return actual ? (files.get(actual) ?? null) : null;
	};
	const resolveInternalHref = (rawHref: string | null | undefined): string | null => {
		if (!rawHref) return null;
		const trimmed = rawHref.trim();
		if (!trimmed) return null;
		if (EXTERNAL_URI_RE.test(trimmed)) {
			sanitizationReport.externalTrackingBlocked += 1;
			return null;
		}
		const base = trimmed.split(/[?#]/, 1)[0]?.trim() ?? "";
		if (!base) return null;
		if (escapesZipRoot(base)) {
			return null;
		}
		const rawNorm = normalizeZipPath(base.replace(/^\.\/+/, "").replace(/^\/+/, ""));
		const decoded = safeDecodeUriPath(base);
		if (EXTERNAL_URI_RE.test(decoded.trim())) {
			sanitizationReport.externalTrackingBlocked += 1;
			return null;
		}
		if (escapesZipRoot(decoded)) {
			return null;
		}
		const decodedNorm = normalizeZipPath(decoded.replace(/^\.\/+/, "").replace(/^\/+/, ""));
		if (decodedNorm) {
			const matchedDecoded = lowerToPath.get(decodedNorm.toLowerCase());
			if (matchedDecoded) return matchedDecoded;
		}
		if (rawNorm) {
			const matchedRaw = lowerToPath.get(rawNorm.toLowerCase());
			if (matchedRaw) return matchedRaw;
		}
		return decodedNorm || rawNorm || null;
	};

	return {
		files,
		lowerToPath,
		contentDoc,
		stylesDoc,
		sanitizationReport,
		getText,
		getBytes,
		resolveInternalHref,
	};
}
