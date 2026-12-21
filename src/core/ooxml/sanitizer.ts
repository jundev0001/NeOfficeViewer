import DOMPurify from "dompurify";

const XMLNS_NAMESPACE = "http://www.w3.org/2000/xmlns/";
const SVG_NAMESPACE = "http://www.w3.org/2000/svg";
const XLINK_NAMESPACE = "http://www.w3.org/1999/xlink";
const REL_OFFICE_NAMESPACE =
	"http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const DRAWINGML_NAMESPACE = "http://schemas.openxmlformats.org/drawingml/2006/main";
const ASVG_NAMESPACE = "http://schemas.microsoft.com/office/drawing/2016/SVG/main";
const CONTENT_TYPES_NAMESPACE =
	"http://schemas.openxmlformats.org/package/2006/content-types";

const XML_DECLARATION_PATTERN = /^(\s*<\?xml[^?]*\?>)(\r?\n)?/;
const EXTERNAL_URL_PATTERN =
	/^(?:https?:|ftp:|file:|smb:|\/\/|\\\\)/i;
const CSS_EXTERNAL_URL_PATTERN =
	/url\(\s*(['"]?)\s*(?:https?:|ftp:|file:|smb:|\/\/|\\\\)[^)]*\1\s*\)/gi;
const CSS_IMPORT_PATTERN = /@import\s+[^;]+;?/gi;

const ALLOWED_EXTERNAL_HYPERLINK_TYPES: ReadonlySet<string> = new Set([
	"http://schemas.openxmlformats.org/officedocument/2006/relationships/hyperlink",
	"http://purl.oclc.org/ooxml/officedocument/relationships/hyperlink",
]);

const MACRO_MAIN_CONTENT_TYPE_MAP: Readonly<Record<string, string>> = {
	"application/vnd.ms-word.document.macroenabled.main+xml":
		"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
	"application/vnd.ms-word.template.macroenabledtemplate.main+xml":
		"application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml",
	"application/vnd.ms-powerpoint.presentation.macroenabled.main+xml":
		"application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
	"application/vnd.ms-powerpoint.template.macroenabled.main+xml":
		"application/vnd.openxmlformats-officedocument.presentationml.template.main+xml",
	"application/vnd.ms-powerpoint.slideshow.macroenabled.main+xml":
		"application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml",
	"application/vnd.ms-excel.sheet.macroenabled.main+xml":
		"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
	"application/vnd.ms-excel.template.macroenabled.main+xml":
		"application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml",
};

const EXTENSION_CONTENT_TYPES: Readonly<Record<string, string>> = {
	png: "image/png",
	svg: "image/svg+xml",
	bmp: "image/bmp",
	jpg: "image/jpeg",
	jpeg: "image/jpeg",
	gif: "image/gif",
	webp: "image/webp",
};

export interface SvgSanitizationResult {
	svg: string;
	externalRefsBlocked: number;
}

export interface RelationshipsSanitizationOptions {
	removedPartPathsLower?: ReadonlySet<string>;
	renamedPartsLower?: ReadonlyMap<string, string>;
}

export interface RelationshipsSanitizationResult {
	xml: string;
	changed: boolean;
	macrosStripped: boolean;
	activeXStripped: boolean;
	externalTrackingBlocked: number;
	removedVbaTargets: string[];
	removedActiveXTargets: string[];
	svgRelIds: Set<string>;
}

export interface ContentTypesUpdateOptions {
	removedPartPathsLower: ReadonlySet<string>;
	renamedPartsLower: ReadonlyMap<string, string>;
	addedExtensions: ReadonlySet<string>;
	stripMacroMainTypes: boolean;
	strippedVba: boolean;
	strippedActiveX: boolean;
}

export interface SvgBlipUpgradeResult {
	xml: string;
	upgradedCount: number;
}

export function normalizeZipPath(rawPath: string): string {
	const cleaned = rawPath.replace(/\\/g, "/").replace(/^\/+/, "");
	const segments = cleaned.split("/");
	const resolved: string[] = [];
	for (const seg of segments) {
		if (!seg || seg === ".") {
			continue;
		}
		if (seg === "..") {
			resolved.pop();
		} else {
			resolved.push(seg);
		}
	}
	return resolved.join("/");
}

export function getRelsBaseDir(relsPath: string): string {
	const normalized = normalizeZipPath(relsPath);
	const relsIdx = normalized.toLowerCase().lastIndexOf("/_rels/");
	if (relsIdx >= 0) {
		return normalized.slice(0, relsIdx + 1);
	}
	if (normalized.toLowerCase().startsWith("_rels/")) {
		return "";
	}
	const lastSlash = normalized.lastIndexOf("/");
	return lastSlash >= 0 ? normalized.slice(0, lastSlash + 1) : "";
}

export function resolveOoxmlTargetPath(relsPath: string, target: string): string {
	const cleanedTarget = target.trim().replace(/\\/g, "/");
	if (cleanedTarget.startsWith("/")) {
		return normalizeZipPath(cleanedTarget);
	}
	const baseDir = getRelsBaseDir(relsPath);
	return normalizeZipPath(`${baseDir}${cleanedTarget}`);
}

export function formatRelativeOoxmlTarget(
	relsPath: string,
	originalTarget: string,
	newResolvedPath: string
): string {
	const trimmed = originalTarget.trim();
	const normalizedNew = normalizeZipPath(newResolvedPath);
	if (trimmed.startsWith("/")) {
		return `/${normalizedNew}`;
	}

	const baseDir = getRelsBaseDir(relsPath);
	const fromParts = baseDir ? baseDir.replace(/\/+$/, "").split("/") : [];
	const toParts = normalizedNew.split("/");

	let common = 0;
	while (
		common < fromParts.length &&
		common < toParts.length - 1 &&
		(fromParts[common] ?? "").toLowerCase() === (toParts[common] ?? "").toLowerCase()
	) {
		common++;
	}

	const upCount = fromParts.length - common;
	const relSegments: string[] = [];
	for (let i = 0; i < upCount; i++) {
		relSegments.push("..");
	}
	for (let i = common; i < toParts.length; i++) {
		const part = toParts[i];
		if (part !== undefined) {
			relSegments.push(part);
		}
	}
	return relSegments.join("/");
}

export function isVbaExecutablePath(zipPath: string): boolean {
	const lower = normalizeZipPath(zipPath).toLowerCase();
	const fileName = lower.slice(lower.lastIndexOf("/") + 1);
	return (
		fileName === "vbaproject.bin" ||
		fileName === "vbadata.xml" ||
		fileName === "wordvbadata.xml" ||
		fileName === "vbaprojectsignature.bin"
	);
}

export function isActiveXPath(zipPath: string): boolean {
	const lower = normalizeZipPath(zipPath).toLowerCase();
	return lower.includes("/activex/") || lower.startsWith("activex/");
}

export function isVbaRelationshipType(typeUri: string): boolean {
	const lower = typeUri.trim().toLowerCase();
	return (
		lower.endsWith("/vbaproject") ||
		lower.endsWith("/vbadata") ||
		lower.endsWith("/wordvbadata") ||
		lower.endsWith("/vbaprojectsignature") ||
		lower.endsWith("/attachedtoolbars")
	);
}

export function isActiveXRelationshipType(typeUri: string): boolean {
	const lower = typeUri.trim().toLowerCase();
	return (
		lower.endsWith("/control") ||
		lower.endsWith("/activex") ||
		lower.includes("/relationships/activex")
	);
}

export function isAllowedExternalHyperlinkType(typeUri: string): boolean {
	return ALLOWED_EXTERNAL_HYPERLINK_TYPES.has(typeUri.trim().toLowerCase());
}

export function isExternalNetworkUrl(value: string): boolean {
	return EXTERNAL_URL_PATTERN.test(value.trim());
}

function preserveXmlDeclaration(originalXml: string, serializedXml: string): string {
	const declMatch = XML_DECLARATION_PATTERN.exec(originalXml);
	if (declMatch && !serializedXml.trimStart().startsWith("<?xml")) {
		const decl = declMatch[1] ?? "";
		const newline = declMatch[2] ?? "";
		return `${decl}${newline}${serializedXml}`;
	}
	return serializedXml;
}

function stripExternalCssReferences(css: string): { css: string; blockedCount: number } {
	let blockedCount = 0;
	let sanitized = css.replace(CSS_EXTERNAL_URL_PATTERN, () => {
		blockedCount++;
		return "none";
	});
	sanitized = sanitized.replace(CSS_IMPORT_PATTERN, () => {
		blockedCount++;
		return "";
	});
	return { css: sanitized, blockedCount };
}

const SVG_URL_PRESENTATION_ATTRIBUTES = new Set([
	"clip-path", "color-profile", "cursor", "fill", "filter", "marker", "marker-end",
	"marker-mid", "marker-start", "mask", "stroke",
]);

function sanitizeSvgElementTree(svgEl: Element): number {
	let externalRefsBlocked = 0;
	const elements: Element[] = [svgEl];
	const descendants = svgEl.getElementsByTagName("*");
	for (let i = 0; i < descendants.length; i++) {
		const el = descendants[i];
		if (el) {
			elements.push(el);
		}
	}

	for (const el of elements) {
		const localLower = el.localName.toLowerCase();

		// Strip external network URLs on <image>, <use>, <feImage>, and any non-anchor element.
		if (localLower !== "a") {
			const attrsToRemove: Array<{ name: string; ns: string | null }> = [];
			for (let i = 0; i < el.attributes.length; i++) {
				const attr = el.attributes[i];
				if (!attr) {
					continue;
				}
				const attrNameLower = attr.name.toLowerCase();
				const isHrefAttr =
					attrNameLower === "href" ||
					attrNameLower === "xlink:href" ||
					(attr.localName.toLowerCase() === "href" &&
						(attr.namespaceURI === XLINK_NAMESPACE || attr.namespaceURI === null));
				if (isHrefAttr && isExternalNetworkUrl(attr.value)) {
					attrsToRemove.push({ name: attr.name, ns: attr.namespaceURI });
					externalRefsBlocked++;
				} else if (attrNameLower.startsWith("on")) {
					attrsToRemove.push({ name: attr.name, ns: attr.namespaceURI });
				}
			}
			for (const attr of attrsToRemove) {
				if (attr.ns) {
					el.removeAttributeNS(attr.ns, attr.name.includes(":") ? attr.name.split(":")[1] ?? attr.name : attr.name);
				}
				el.removeAttribute(attr.name);
			}
		}

		for (const attr of Array.from(el.attributes)) {
			if (!SVG_URL_PRESENTATION_ATTRIBUTES.has(attr.localName.toLowerCase())) {
				continue;
			}
			const { css, blockedCount } = stripExternalCssReferences(attr.value);
			if (blockedCount > 0) {
				externalRefsBlocked += blockedCount;
				attr.value = css;
			}
		}

		// Strip external url(...) references inside inline style attributes.
		const inlineStyle = el.getAttribute("style");
		if (inlineStyle) {
			const { css, blockedCount } = stripExternalCssReferences(inlineStyle);
			if (blockedCount > 0) {
				externalRefsBlocked += blockedCount;
				el.setAttribute("style", css);
			}
		}

		// Strip external url(...) and @import inside <style> elements.
		if (localLower === "style" && el.textContent) {
			const { css, blockedCount } = stripExternalCssReferences(el.textContent);
			if (blockedCount > 0) {
				externalRefsBlocked += blockedCount;
				el.textContent = css;
			}
		}
	}

	return externalRefsBlocked;
}

/**
 * Sanitizes an SVG document string with DOMPurify (forbidding executable tags and event
 * handlers) and additionally strips external network URLs from `<image>`, `<use>`,
 * `<feImage>`, and CSS `url(...)` rules.
 */
export function sanitizeSvgWithReport(svgText: string): SvgSanitizationResult {
	const fragment = DOMPurify.sanitize(svgText, {
		USE_PROFILES: { svg: true, svgFilters: true },
		FORBID_TAGS: ["script", "foreignObject", "iframe", "object", "embed"],
		FORBID_ATTR: ["onload", "onerror", "onclick", "onmouseover"],
		RETURN_DOM_FRAGMENT: true,
	});

	if (!fragment) {
		return {
			svg: `<svg xmlns="${SVG_NAMESPACE}"></svg>`,
			externalRefsBlocked: 0,
		};
	}

	let svgRoot: Element | null = null;
	for (let child = fragment.firstElementChild; child; child = child.nextElementSibling) {
		if (child.localName.toLowerCase() === "svg") {
			svgRoot = child;
			break;
		}
	}
	if (!svgRoot) {
		svgRoot = fragment.querySelector("svg");
	}
	if (!svgRoot) {
		return {
			svg: `<svg xmlns="${SVG_NAMESPACE}"></svg>`,
			externalRefsBlocked: 0,
		};
	}

	const externalRefsBlocked = sanitizeSvgElementTree(svgRoot);
	const serialized = new XMLSerializer().serializeToString(svgRoot);
	return { svg: serialized, externalRefsBlocked };
}

export function sanitizeSvg(svgText: string): string {
	return sanitizeSvgWithReport(svgText).svg;
}

/**
 * Sanitizes an OOXML `*.rels` XML document:
 * - Strips VBA macro relationships and records their targets for package removal.
 * - Strips ActiveX control relationships and records their targets for package removal.
 * - Blocks covert external relationships (`TargetMode="External"` or network URLs)
 *   except legitimate user-clickable hyperlinks (`.../relationships/hyperlink`).
 * - Removes dangling relationships to deleted parts and rewrites targets for transcoded media.
 */
export function sanitizeRelationshipsXml(
	relsXml: string,
	relsPath: string,
	options?: RelationshipsSanitizationOptions
): RelationshipsSanitizationResult {
	const removedPartPathsLower = options?.removedPartPathsLower ?? new Set<string>();
	const renamedPartsLower = options?.renamedPartsLower ?? new Map<string, string>();

	const result: RelationshipsSanitizationResult = {
		xml: relsXml,
		changed: false,
		macrosStripped: false,
		activeXStripped: false,
		externalTrackingBlocked: 0,
		removedVbaTargets: [],
		removedActiveXTargets: [],
		svgRelIds: new Set<string>(),
	};

	const parser = new DOMParser();
	const doc = parser.parseFromString(relsXml, "application/xml");
	if (doc.getElementsByTagName("parsererror").length > 0) {
		return result;
	}

	const relationships: Element[] = [];
	const allElements = doc.getElementsByTagName("*");
	for (let i = 0; i < allElements.length; i++) {
		const el = allElements[i];
		if (el && el.localName === "Relationship") {
			relationships.push(el);
		}
	}

	for (const relEl of relationships) {
		const id = relEl.getAttribute("Id") ?? "";
		const type = relEl.getAttribute("Type") ?? "";
		const target = relEl.getAttribute("Target") ?? "";
		const targetMode = (relEl.getAttribute("TargetMode") ?? "").trim().toLowerCase();
		const isExternal = targetMode === "external" || isExternalNetworkUrl(target);

		if (isVbaRelationshipType(type)) {
			if (!isExternal && target) {
				result.removedVbaTargets.push(resolveOoxmlTargetPath(relsPath, target));
			}
			relEl.parentNode?.removeChild(relEl);
			result.macrosStripped = true;
			result.changed = true;
			continue;
		}

		if (isActiveXRelationshipType(type)) {
			if (!isExternal && target) {
				result.removedActiveXTargets.push(resolveOoxmlTargetPath(relsPath, target));
			}
			relEl.parentNode?.removeChild(relEl);
			result.activeXStripped = true;
			result.changed = true;
			continue;
		}

		if (isExternal) {
			if (!isAllowedExternalHyperlinkType(type)) {
				relEl.parentNode?.removeChild(relEl);
				result.externalTrackingBlocked++;
				result.changed = true;
			}
			continue;
		}

		if (!target) {
			continue;
		}

		const resolvedTarget = resolveOoxmlTargetPath(relsPath, target);
		const resolvedLower = resolvedTarget.toLowerCase();

		if (isVbaExecutablePath(resolvedTarget)) {
			result.removedVbaTargets.push(resolvedTarget);
			relEl.parentNode?.removeChild(relEl);
			result.macrosStripped = true;
			result.changed = true;
			continue;
		}

		if (isActiveXPath(resolvedTarget)) {
			result.removedActiveXTargets.push(resolvedTarget);
			relEl.parentNode?.removeChild(relEl);
			result.activeXStripped = true;
			result.changed = true;
			continue;
		}

		if (removedPartPathsLower.has(resolvedLower)) {
			relEl.parentNode?.removeChild(relEl);
			result.changed = true;
			continue;
		}

		const renamed = renamedPartsLower.get(resolvedLower);
		if (renamed) {
			const updatedTarget = formatRelativeOoxmlTarget(relsPath, target, renamed);
			if (updatedTarget !== target) {
				relEl.setAttribute("Target", updatedTarget);
				result.changed = true;
			}
			if (renamed.toLowerCase().endsWith(".svg") && id) {
				result.svgRelIds.add(id);
			}
			continue;
		}

		if (resolvedLower.endsWith(".svg") && id) {
			result.svgRelIds.add(id);
		}
	}

	if (result.changed) {
		const serialized = new XMLSerializer().serializeToString(doc);
		result.xml = preserveXmlDeclaration(relsXml, serialized);
	}

	return result;
}

/**
 * Cleans `[Content_Types].xml` entries for stripped VBA/ActiveX parts, updates macro-enabled
 * main document content types, rewrites renamed media `<Override>` entries, and ensures
 * `<Default>` entries exist for transcoded media extensions (`.png`, `.svg`, `.bmp`).
 */
export function sanitizeContentTypesXml(
	contentTypesXml: string,
	options: ContentTypesUpdateOptions
): string {
	const parser = new DOMParser();
	const doc = parser.parseFromString(contentTypesXml, "application/xml");
	if (doc.getElementsByTagName("parsererror").length > 0) {
		return contentTypesXml;
	}

	const root = doc.documentElement;
	if (!root) {
		return contentTypesXml;
	}

	const existingDefaultExtensions = new Set<string>();
	const children: Element[] = [];
	for (let child = root.firstElementChild; child; child = child.nextElementSibling) {
		children.push(child);
	}

	let changed = false;

	for (const el of children) {
		const local = el.localName;
		if (local === "Default") {
			const ext = (el.getAttribute("Extension") ?? "").trim().toLowerCase();
			const contentType = (el.getAttribute("ContentType") ?? "").trim().toLowerCase();
			if (
				(options.strippedVba && contentType.includes("vbaproject")) ||
				(options.strippedActiveX && contentType.includes("activex"))
			) {
				root.removeChild(el);
				changed = true;
				continue;
			}
			if (ext) {
				existingDefaultExtensions.add(ext);
			}
			continue;
		}

		if (local === "Override") {
			const partName = el.getAttribute("PartName") ?? "";
			const normalizedPart = normalizeZipPath(partName).toLowerCase();
			const contentType = el.getAttribute("ContentType") ?? "";
			const contentTypeLower = contentType.trim().toLowerCase();

			if (
				options.removedPartPathsLower.has(normalizedPart) ||
				isVbaExecutablePath(normalizedPart) ||
				isActiveXPath(normalizedPart) ||
				contentTypeLower.includes("vbaproject") ||
				contentTypeLower.includes("vbadata") ||
				contentTypeLower.includes("activex")
			) {
				root.removeChild(el);
				changed = true;
				continue;
			}

			const renamed = options.renamedPartsLower.get(normalizedPart);
			if (renamed) {
				el.setAttribute("PartName", `/${normalizeZipPath(renamed)}`);
				const dotIdx = renamed.lastIndexOf(".");
				const newExt = dotIdx >= 0 ? renamed.slice(dotIdx + 1).toLowerCase() : "";
				const mappedContentType = EXTENSION_CONTENT_TYPES[newExt];
				if (mappedContentType) {
					el.setAttribute("ContentType", mappedContentType);
				}
				changed = true;
				continue;
			}

			if (options.stripMacroMainTypes) {
				const upgradedType = MACRO_MAIN_CONTENT_TYPE_MAP[contentTypeLower];
				if (upgradedType) {
					el.setAttribute("ContentType", upgradedType);
					changed = true;
				}
			}
		}
	}

	const rootNs = root.namespaceURI ?? CONTENT_TYPES_NAMESPACE;
	for (const rawExt of options.addedExtensions) {
		const ext = rawExt.trim().toLowerCase();
		if (!ext || existingDefaultExtensions.has(ext)) {
			continue;
		}
		const contentType = EXTENSION_CONTENT_TYPES[ext];
		if (!contentType) {
			continue;
		}
		const defaultEl = doc.createElementNS(rootNs, "Default");
		defaultEl.setAttribute("Extension", ext);
		defaultEl.setAttribute("ContentType", contentType);
		root.insertBefore(defaultEl, root.firstChild);
		existingDefaultExtensions.add(ext);
		changed = true;
	}

	if (!changed) {
		return contentTypesXml;
	}

	const serialized = new XMLSerializer().serializeToString(doc);
	return preserveXmlDeclaration(contentTypesXml, serialized);
}

function getRelEmbedId(el: Element): string {
	const nsVal = el.getAttributeNS(REL_OFFICE_NAMESPACE, "embed");
	if (nsVal) {
		return nsVal;
	}
	return el.getAttribute("r:embed") ?? "";
}

function setRelEmbedId(el: Element, relId: string): void {
	if (el.hasAttributeNS(REL_OFFICE_NAMESPACE, "embed")) {
		el.setAttributeNS(REL_OFFICE_NAMESPACE, "r:embed", relId);
		return;
	}
	if (el.hasAttribute("r:embed")) {
		el.setAttribute("r:embed", relId);
		return;
	}
	el.setAttributeNS(REL_OFFICE_NAMESPACE, "r:embed", relId);
	if (!el.ownerDocument.documentElement?.hasAttribute("xmlns:r")) {
		el.setAttributeNS(XMLNS_NAMESPACE, "xmlns:r", REL_OFFICE_NAMESPACE);
	}
}

/**
 * Upgrades `<a:blip r:embed="rIdPng">` elements that contain a crisp `<asvg:svgBlip r:embed="rIdSvg"/>`
 * extension so downstream renderers display the sanitized vector SVG directly.
 */
export function upgradeSvgBlipsInXml(
	xml: string,
	validSvgRelIds?: ReadonlySet<string>
): SvgBlipUpgradeResult {
	if (!xml.includes("svgBlip")) {
		return { xml, upgradedCount: 0 };
	}

	const parser = new DOMParser();
	const doc = parser.parseFromString(xml, "application/xml");
	if (doc.getElementsByTagName("parsererror").length > 0) {
		return { xml, upgradedCount: 0 };
	}

	const allElements = doc.getElementsByTagName("*");
	let upgradedCount = 0;

	for (let i = 0; i < allElements.length; i++) {
		const el = allElements[i];
		if (!el) {
			continue;
		}
		const isBlip =
			el.localName === "blip" &&
			(el.namespaceURI === DRAWINGML_NAMESPACE || el.tagName === "a:blip");
		if (!isBlip) {
			continue;
		}

		let svgRelId = "";
		const descendants = el.getElementsByTagName("*");
		for (let j = 0; j < descendants.length; j++) {
			const child = descendants[j];
			if (!child) {
				continue;
			}
			const isSvgBlip =
				child.localName === "svgBlip" &&
				(child.namespaceURI === ASVG_NAMESPACE || child.tagName === "asvg:svgBlip");
			if (isSvgBlip) {
				svgRelId = getRelEmbedId(child).trim();
				if (svgRelId) {
					break;
				}
			}
		}

		if (!svgRelId) {
			continue;
		}
		if (validSvgRelIds && !validSvgRelIds.has(svgRelId)) {
			continue;
		}

		const currentEmbed = getRelEmbedId(el).trim();
		if (currentEmbed !== svgRelId) {
			setRelEmbedId(el, svgRelId);
			upgradedCount++;
		}
	}

	if (upgradedCount === 0) {
		return { xml, upgradedCount: 0 };
	}

	const serialized = new XMLSerializer().serializeToString(doc);
	return {
		xml: preserveXmlDeclaration(xml, serialized),
		upgradedCount,
	};
}
