import { PasswordRequiredError, type OfficeExtension } from "../contracts/types";
import {
	decodeMetafileToSvg,
	ensureBmpHeader,
	isDibBuffer,
	isEmfBuffer,
	isTiffBuffer,
	isWmfBuffer,
	tiffFirstPageToPng,
} from "../core/media";
import {
	decryptOoxmlPackage,
	detectOfficeEncryption,
	normalizeZipPath,
	resolveOoxmlTargetPath,
	sanitizeSvg,
} from "../core/ooxml";
import { utf8Decoder } from "./dom";

export interface OoxmlRelEntry {
	id: string;
	type: string;
	target: string;
	resolvedPath: string;
}

export interface OfficeDecryptOptions {
	extension: OfficeExtension;
	password?: string;
	requestPassword?: (reason?: string) => Promise<string | null>;
}

let sharedParser: DOMParser | null = null;
let sharedSerializer: XMLSerializer | null = null;

export const getDomParser = (): DOMParser => (sharedParser ??= new DOMParser());
export const getXmlSerializer = (): XMLSerializer => (sharedSerializer ??= new XMLSerializer());

export function parseXmlDoc(xml: string): Document | null {
	const doc = getDomParser().parseFromString(xml, "application/xml");
	return !doc.documentElement || doc.getElementsByTagName("parsererror").length > 0 ? null : doc;
}

export const serializeXml = (node: Node): string => getXmlSerializer().serializeToString(node);

export function parseSvgNode(svgMarkup: string, targetDoc: Document): SVGSVGElement | null {
	const parsed = getDomParser().parseFromString(svgMarkup, "image/svg+xml");
	const root = parsed.documentElement;
	if (!root || parsed.getElementsByTagName("parsererror").length > 0 || root.localName.toLowerCase() !== "svg") return null;
	return targetDoc.importNode(root, true) as unknown as SVGSVGElement;
}

export function getLocalName(el: Element): string {
	const raw = el.localName || el.tagName;
	const idx = raw.indexOf(":");
	return idx >= 0 ? raw.slice(idx + 1) : raw;
}

export function getAttrByLocalName(el: Element, localName: string): string | null {
	const suffix = `:${localName}`;
	for (let i = 0; i < el.attributes.length; i += 1) {
		const a = el.attributes[i];
		if (a && (a.localName === localName || a.name === localName || a.name.endsWith(suffix))) return a.value;
	}
	return null;
}

export function getDirectChildren(parent: Element): Element[] {
	const out: Element[] = [];
	for (let i = 0; i < parent.childNodes.length; i += 1) {
		const n = parent.childNodes[i];
		if (n && n.nodeType === 1) out.push(n as Element);
	}
	return out;
}

export function findDirectChild(parent: Element, localName: string): Element | null {
	for (let i = 0; i < parent.childNodes.length; i += 1) {
		const n = parent.childNodes[i];
		if (n && n.nodeType === 1 && getLocalName(n as Element) === localName) return n as Element;
	}
	return null;
}

export function findFirstDescendant(root: Element, localName: string): Element | null {
	const all = root.getElementsByTagName("*");
	for (let i = 0; i < all.length; i += 1) {
		const el = all[i];
		if (el && getLocalName(el) === localName) return el;
	}
	return null;
}

export function getCompanionRelsPath(partPath: string): string {
	const norm = normalizeZipPath(partPath);
	const slash = norm.lastIndexOf("/");
	return slash >= 0 ? `${norm.slice(0, slash)}/_rels/${norm.slice(slash + 1)}.rels` : `_rels/${norm}.rels`;
}

export function indexZipEntries(raw: Record<string, Uint8Array>): {
	files: Map<string, Uint8Array>;
	lowerToPath: Map<string, string>;
} {
	const files = new Map<string, Uint8Array>();
	const lowerToPath = new Map<string, string>();
	for (const [rawPath, bytes] of Object.entries(raw)) {
		const norm = normalizeZipPath(rawPath);
		if (!norm || rawPath.endsWith("/")) continue;
		files.set(norm, bytes);
		lowerToPath.set(norm.toLowerCase(), norm);
	}
	return { files, lowerToPath };
}

export function getZipText(
	files: ReadonlyMap<string, Uint8Array>,
	lowerToPath: ReadonlyMap<string, string>,
	targetPath: string
): string | null {
	const actual = lowerToPath.get(normalizeZipPath(targetPath).toLowerCase());
	const bytes = actual ? files.get(actual) : undefined;
	return bytes ? utf8Decoder.decode(bytes) : null;
}

export function parseRelsMap(
	relsXml: string | null | undefined,
	relsPath: string,
	skipExternal = false
): Map<string, OoxmlRelEntry> {
	const map = new Map<string, OoxmlRelEntry>();
	if (!relsXml || !relsXml.includes("Relationship")) return map;
	const doc = parseXmlDoc(relsXml);
	if (!doc) return map;
	const all = doc.getElementsByTagName("*");
	for (let i = 0; i < all.length; i += 1) {
		const el = all[i];
		if (!el || getLocalName(el) !== "Relationship") continue;
		const id = el.getAttribute("Id") ?? "";
		const type = el.getAttribute("Type") ?? "";
		const target = el.getAttribute("Target") ?? "";
		if (!id || !target) continue;
		if (skipExternal && (el.getAttribute("TargetMode") ?? "").toLowerCase() === "external") continue;
		map.set(id, { id, type, target, resolvedPath: resolveOoxmlTargetPath(relsPath, target) });
	}
	return map;
}

export async function decryptOfficeBytesIfNeeded(rawBytes: Uint8Array, options: OfficeDecryptOptions): Promise<Uint8Array> {
	const enc = detectOfficeEncryption(rawBytes);
	if (!enc.isEncrypted) return rawBytes;
	if (!enc.decryptable) throw new PasswordRequiredError(options.extension, "unsupported-encryption", enc.detail);
	let password = options.password;
	if (password === undefined && options.requestPassword) {
		const prompted = await options.requestPassword("missing");
		if (prompted !== null) password = prompted;
	}
	if (password === undefined) {
		throw new PasswordRequiredError(options.extension, options.password ? "incorrect" : "missing", enc.detail);
	}
	return decryptOoxmlPackage(rawBytes, password, options.extension);
}

export function transcodeOfficeImage(
	raw: Uint8Array,
	rawExt: string,
	fallbackMime: string
): { bytes: Uint8Array; mimeType: string } {
	const ext = rawExt.toLowerCase();
	if (ext === "tif" || ext === "tiff" || isTiffBuffer(raw)) {
		try {
			return { bytes: tiffFirstPageToPng(raw), mimeType: "image/png" };
		} catch {
			return { bytes: raw, mimeType: fallbackMime };
		}
	}
	if (ext === "emf" || ext === "emz" || isEmfBuffer(raw)) {
		return { bytes: decodeMetafileToSvg(raw, ext === "emz" ? "emz" : "emf").svgBytes, mimeType: "image/svg+xml" };
	}
	if (ext === "wmf" || ext === "wmz" || isWmfBuffer(raw)) {
		return { bytes: decodeMetafileToSvg(raw, ext === "wmz" ? "wmz" : "wmf").svgBytes, mimeType: "image/svg+xml" };
	}
	if (ext === "dib" || isDibBuffer(raw)) return { bytes: ensureBmpHeader(raw), mimeType: "image/bmp" };
	return { bytes: raw, mimeType: fallbackMime };
}

export function sanitizeDomSvgsAndImages(
	root: HTMLElement,
	doc: Document,
	options?: { skipSvgClasses?: readonly string[]; onlyIfSuspicious?: boolean; markBlockedRemote?: boolean }
): void {
	const skipClasses = options?.skipSvgClasses ?? [];
	for (const svg of Array.from(root.querySelectorAll("svg"))) {
		if (skipClasses.some((c) => svg.classList.contains(c))) continue;
		const serialized = serializeXml(svg);
		if (options?.onlyIfSuspicious && !/<script|on\w+\s*=|javascript:/i.test(serialized)) continue;
		const imported = parseSvgNode(sanitizeSvg(serialized), doc);
		if (imported) {
			if (!options?.onlyIfSuspicious) imported.classList.add("ne-preserve-color");
			svg.parentNode?.replaceChild(imported, svg);
		}
	}
	for (const img of Array.from(root.querySelectorAll("img"))) {
		img.classList.add("ne-preserve-color");
		if (/^https?:\/\//i.test((img.getAttribute("src") ?? "").trim())) {
			img.removeAttribute("src");
			if (options?.markBlockedRemote) img.setAttribute("data-ne-blocked-remote", "true");
		}
	}
}
