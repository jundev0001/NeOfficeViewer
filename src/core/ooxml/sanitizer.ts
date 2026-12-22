import DOMPurify from "dompurify";

const XMLNS_NS = "http://www.w3.org/2000/xmlns/";
const SVG_NS = "http://www.w3.org/2000/svg";
const XLINK_NS = "http://www.w3.org/1999/xlink";
const REL_OFFICE_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const DRAWINGML_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
const ASVG_NS = "http://schemas.microsoft.com/office/drawing/2016/SVG/main";
const CONTENT_TYPES_NS = "http://schemas.openxmlformats.org/package/2006/content-types";

const XML_DECL_RE = /^(\s*<\?xml[^?]*\?>)(\r?\n)?/;
const EXTERNAL_URL_RE = /^(?:https?:|ftp:|file:|smb:|\/\/|\\\\)/i;
const CSS_IMPORT_RE = /@import(?![a-z0-9_-])[^;\r\n}]*;?/gi;
const CSS_URL_CALL_G_RE = /url\s*\(/gi;
const UNSAFE_VAL_RE = /(?:javascript:|vbscript:|data:|expression\(|https?:|ftp:|file:|smb:|\/\/|\\\\)/i;
const UNSAFE_HREF_DATA_RE = /^(?:javascript:|vbscript:|data:(?!image\/(?:png|jpeg|jpg|gif|webp|bmp);base64,))/i;
const UNSAFE_LINK_HREF_RE = /^(?:javascript:|vbscript:|data:)/i;
const CSS_URL_CALL_RE = /url\s*\(/i;
const SAFE_DATA_IMG_RE = /^data:image\/(?:png|jpeg|gif|webp);base64,[A-Za-z0-9+/=]+$/;
const SAFE_LOCAL_URL_RE = /^url\(#[\w-]+\)$/;
const SAFE_FRAG_RE = /^#[\w-]+$/;
const SAFE_STYLE_ATTR_RE = /^[A-Za-z0-9#%,.\s:;+-]+$/;
const SAFE_STYLE_TAG_RE = /^[A-Za-z0-9#%,.\s:;{}*_+>~.-]+$/;
const UNSAFE_CSS_KW_RE = /javascript|vbscript|behavior|binding|import|expression/i;
const BARE_AMP_RE = /&(?!(?:amp|lt|gt|quot|apos);)/;
const REL_TAG_RE = /<(?:\w+:)?Relationship\b((?:"[^"]*"|'[^']*'|[^>"'])*)\/?>/g;
const ATTR_PAIR_RE = /([A-Za-z_][\w.:-]*)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;

const ALLOWED_HYPERLINK_TYPES = new Set([
	"http://schemas.openxmlformats.org/officedocument/2006/relationships/hyperlink",
	"http://purl.oclc.org/ooxml/officedocument/relationships/hyperlink",
]);

const MACRO_MAIN_CT_MAP: Readonly<Record<string, string>> = {
	"application/vnd.ms-word.document.macroenabled.main+xml": "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
	"application/vnd.ms-word.template.macroenabledtemplate.main+xml": "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml",
	"application/vnd.ms-powerpoint.presentation.macroenabled.main+xml": "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
	"application/vnd.ms-powerpoint.template.macroenabled.main+xml": "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml",
	"application/vnd.ms-powerpoint.slideshow.macroenabled.main+xml": "application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml",
	"application/vnd.ms-excel.sheet.macroenabled.main+xml": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
	"application/vnd.ms-excel.template.macroenabled.main+xml": "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml",
};

const EXT_CT_MAP: Readonly<Record<string, string>> = {
	png: "image/png", svg: "image/svg+xml", bmp: "image/bmp",
	jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", webp: "image/webp",
};

const SVG_URL_ATTRS = new Set([
	"clip-path", "color-profile", "cursor", "fill", "filter",
	"marker", "marker-end", "marker-mid", "marker-start", "mask", "stroke",
]);

const SAFE_SVG_TAGS = new Set([
	"svg", "g", "defs", "clipPath", "mask", "pattern", "linearGradient", "radialGradient",
	"stop", "path", "rect", "circle", "ellipse", "line", "polyline", "polygon",
	"text", "tspan", "image", "use", "style", "title", "desc",
]);

const SAFE_SVG_ATTRS = new Set([
	"xmlns", "xmlns:xlink", "viewBox", "width", "height", "x", "y", "x1", "y1", "x2", "y2",
	"cx", "cy", "r", "rx", "ry", "d", "points", "fill", "fill-opacity", "fill-rule",
	"stroke", "stroke-width", "stroke-opacity", "stroke-linecap", "stroke-linejoin",
	"stroke-dasharray", "stroke-dashoffset", "stroke-miterlimit", "opacity", "transform",
	"clip-path", "clip-rule", "id", "class", "style", "font-family", "font-size", "font-weight",
	"font-style", "text-anchor", "dominant-baseline", "text-decoration", "letter-spacing",
	"dx", "dy", "offset", "stop-color", "stop-opacity", "gradientUnits", "gradientTransform",
	"preserveAspectRatio", "role", "aria-label", "aria-hidden", "href", "xlink:href",
	"spreadMethod", "patternUnits", "maskUnits", "clipPathUnits",
]);

const SVG_PURIFY_CONFIG = {
	USE_PROFILES: { svg: true, svgFilters: true },
	FORBID_TAGS: ["script", "foreignObject", "iframe", "object", "embed"],
	FORBID_ATTR: ["onload", "onerror", "onclick", "onmouseover"],
	RETURN_DOM_FRAGMENT: true as const,
};

let sharedParser: DOMParser | null = null;
let sharedSerializer: XMLSerializer | null = null;
const getParser = (): DOMParser => (sharedParser ??= new DOMParser());
const getSerializer = (): XMLSerializer => (sharedSerializer ??= new XMLSerializer());

export interface SvgSanitizationResult { svg: string; externalRefsBlocked: number; }
export interface RelationshipsSanitizationOptions {
	removedPartPathsLower?: ReadonlySet<string>;
	renamedPartsLower?: ReadonlyMap<string, string>;
}
export interface RelationshipsSanitizationResult {
	xml: string; changed: boolean; macrosStripped: boolean; activeXStripped: boolean;
	externalTrackingBlocked: number; removedVbaTargets: string[]; removedActiveXTargets: string[];
	svgRelIds: Set<string>;
}
export interface ContentTypesUpdateOptions {
	removedPartPathsLower: ReadonlySet<string>;
	renamedPartsLower: ReadonlyMap<string, string>;
	addedExtensions: ReadonlySet<string>;
	stripMacroMainTypes: boolean; strippedVba: boolean; strippedActiveX: boolean;
}
export interface SvgBlipUpgradeResult { xml: string; upgradedCount: number; }

export function normalizeZipPath(rawPath: string): string {
	const out: string[] = [];
	for (const seg of rawPath.replace(/\\/g, "/").replace(/^\/+/, "").split("/")) {
		if (!seg || seg === ".") continue;
		if (seg === "..") out.pop(); else out.push(seg);
	}
	return out.join("/");
}

export function getRelsBaseDir(relsPath: string): string {
	const norm = normalizeZipPath(relsPath);
	const lower = norm.toLowerCase();
	const idx = lower.lastIndexOf("/_rels/");
	if (idx >= 0) return norm.slice(0, idx + 1);
	if (lower.startsWith("_rels/")) return "";
	const slash = norm.lastIndexOf("/");
	return slash >= 0 ? norm.slice(0, slash + 1) : "";
}

export function resolveOoxmlTargetPath(relsPath: string, target: string): string {
	const cleaned = target.trim().replace(/\\/g, "/");
	return cleaned.startsWith("/") ? normalizeZipPath(cleaned) : normalizeZipPath(`${getRelsBaseDir(relsPath)}${cleaned}`);
}

export function formatRelativeOoxmlTarget(relsPath: string, origTarget: string, newResolvedPath: string): string {
	const normNew = normalizeZipPath(newResolvedPath);
	if (origTarget.trim().startsWith("/")) return `/${normNew}`;
	const base = getRelsBaseDir(relsPath);
	const from = base ? base.replace(/\/+$/, "").split("/") : [];
	const to = normNew.split("/");
	let common = 0;
	while (common < from.length && common < to.length - 1 && (from[common] ?? "").toLowerCase() === (to[common] ?? "").toLowerCase()) {
		common++;
	}
	return [...Array<string>(from.length - common).fill(".."), ...to.slice(common)].join("/");
}

export function isVbaExecutablePath(zipPath: string): boolean {
	const lower = normalizeZipPath(zipPath).toLowerCase();
	const name = lower.slice(lower.lastIndexOf("/") + 1);
	return name === "vbaproject.bin" || name === "vbadata.xml" || name === "wordvbadata.xml" || name === "vbaprojectsignature.bin";
}

export function isActiveXPath(zipPath: string): boolean {
	const lower = normalizeZipPath(zipPath).toLowerCase();
	return lower.includes("/activex/") || lower.startsWith("activex/");
}

export function isVbaRelationshipType(typeUri: string): boolean {
	const l = typeUri.trim().toLowerCase();
	return l.endsWith("/vbaproject") || l.endsWith("/vbadata") || l.endsWith("/wordvbadata") || l.endsWith("/vbaprojectsignature") || l.endsWith("/attachedtoolbars");
}

export function isActiveXRelationshipType(typeUri: string): boolean {
	const l = typeUri.trim().toLowerCase();
	return l.endsWith("/control") || l.endsWith("/activex") || l.includes("/relationships/activex");
}

export const isAllowedExternalHyperlinkType = (typeUri: string): boolean =>
	ALLOWED_HYPERLINK_TYPES.has(typeUri.trim().toLowerCase());

export const isExternalNetworkUrl = (value: string): boolean => EXTERNAL_URL_RE.test(value.trim());

function preserveXmlDecl(orig: string, serialized: string): string {
	const m = XML_DECL_RE.exec(orig);
	return m && !serialized.trimStart().startsWith("<?xml") ? `${m[1] ?? ""}${m[2] ?? ""}${serialized}` : serialized;
}

const isXmlWs = (c: number): boolean => c === 32 || c === 9 || c === 10 || c === 13;

function hasDisallowedXmlCtrl(s: string): boolean {
	for (let i = 0; i < s.length; i++) {
		const c = s.charCodeAt(i);
		if (c < 32 && !isXmlWs(c)) return true;
	}
	return false;
}

function stripDisallowedXmlCtrl(s: string): string {
	if (!hasDisallowedXmlCtrl(s)) return s;
	let out = "";
	for (let i = 0; i < s.length; i++) {
		const c = s.charCodeAt(i);
		if (c >= 32 || isXmlWs(c)) out += s[i] ?? "";
	}
	return out;
}

function stripExternalCss(css: string): { css: string; blocked: number } {
	let blocked = 0;
	const noImport = css.replace(CSS_IMPORT_RE, () => { blocked++; return ""; });
	if (!CSS_URL_CALL_RE.test(noImport)) return { css: noImport, blocked };
	let out = "";
	let i = 0;
	const len = noImport.length;
	while (i < len) {
		CSS_URL_CALL_G_RE.lastIndex = i;
		const m = CSS_URL_CALL_G_RE.exec(noImport);
		if (!m) { out += noImport.slice(i); break; }
		out += noImport.slice(i, m.index);
		let cur = m.index + m[0].length;
		while (cur < len && noImport.charCodeAt(cur) <= 32) cur++;
		let end = len;
		let inner = "";
		const q = cur < len ? noImport.charCodeAt(cur) : 0;
		if (q === 34 || q === 39) {
			let j = cur + 1;
			while (j < len) {
				const ch = noImport.charCodeAt(j);
				if (ch === 92) { j += 2; continue; }
				if (ch === q) break;
				j++;
			}
			inner = noImport.slice(cur + 1, j);
			const closeP = noImport.indexOf(")", j < len ? j + 1 : j);
			end = closeP >= 0 ? closeP + 1 : len;
		} else {
			let depth = 1;
			let j = cur;
			while (j < len && depth > 0) {
				const ch = noImport.charCodeAt(j);
				if (ch === 40) depth++;
				else if (ch === 41) depth--;
				j++;
			}
			inner = noImport.slice(cur, depth === 0 ? j - 1 : j);
			end = j;
		}
		const cleaned = inner.replace(/\/\*[\s\S]*?\*\//g, "").trim();
		if (SAFE_FRAG_RE.test(cleaned) || SAFE_DATA_IMG_RE.test(cleaned)) {
			out += noImport.slice(m.index, end);
		} else {
			blocked++;
			out += "none";
		}
		i = end;
	}
	return { css: out, blocked };
}

/** Strict structural allowlist verifier: only passes static, balanced, safe SVG with zero untrusted constructs. */
function isStrictSafeSvg(svg: string): boolean {
	if (!svg.startsWith("<svg") || !svg.endsWith("</svg>") || svg.includes("<!") || svg.includes("<?") || svg.includes("&#") || hasDisallowedXmlCtrl(svg)) {
		return false;
	}
	const stack: string[] = [];
	let rootXmlns = false;
	let rootXlink = false;
	for (let pos = 0, len = svg.length; pos < len; ) {
		const lt = svg.indexOf("<", pos);
		if (lt < 0 || (stack.length === 0 && lt > 0)) return false;
		if (lt > pos) {
			const text = svg.slice(pos, lt);
			if (BARE_AMP_RE.test(text) || text.includes("]]>")) return false;
			if (stack[stack.length - 1] === "style" && (!SAFE_STYLE_TAG_RE.test(text) || UNSAFE_CSS_KW_RE.test(text))) {
				return false;
			}
		}
		const gt = svg.indexOf(">", lt + 1);
		if (gt < 0) return false;
		if (svg.charCodeAt(lt + 1) === 47) {
			if (stack.pop() !== svg.slice(lt + 2, gt)) return false;
			pos = gt + 1;
			if (stack.length === 0) return pos === len;
			continue;
		}
		if (stack[stack.length - 1] === "style") return false;
		const selfClose = svg.charCodeAt(gt - 1) === 47;
		const end = selfClose ? gt - 1 : gt;
		let nameEnd = lt + 1;
		while (nameEnd < end && !isXmlWs(svg.charCodeAt(nameEnd))) nameEnd++;
		const tag = svg.slice(lt + 1, nameEnd);
		if (!SAFE_SVG_TAGS.has(tag)) return false;

		let tagHasXlinkDecl = false;
		let tagUsesXlink = false;
		let firstAttr: string | null = null;
		let seenAttrs: Set<string> | null = null;
		for (let cur = nameEnd; cur < end; ) {
			if (!isXmlWs(svg.charCodeAt(cur))) return false;
			while (cur < end && isXmlWs(svg.charCodeAt(cur))) cur++;
			if (cur >= end) break;
			const eq = svg.indexOf("=", cur);
			if (eq < 0 || eq >= end) return false;
			const attr = svg.slice(cur, eq).trim();
			if (!SAFE_SVG_ATTRS.has(attr)) return false;
			if (firstAttr === null) firstAttr = attr;
			else if (seenAttrs) { if (seenAttrs.has(attr)) return false; seenAttrs.add(attr); }
			else { if (firstAttr === attr) return false; seenAttrs = new Set([firstAttr, attr]); }
			let vStart = eq + 1;
			while (vStart < end && isXmlWs(svg.charCodeAt(vStart))) vStart++;
			const q = svg.charCodeAt(vStart);
			if (q !== 34 && q !== 39) return false;
			const vEnd = svg.indexOf(q === 34 ? '"' : "'", vStart + 1);
			if (vEnd < 0 || vEnd >= end) return false;
			const val = svg.slice(vStart + 1, vEnd);
			if (val.includes("<") || BARE_AMP_RE.test(val)) return false;

			if (attr === "xmlns") {
				if (val !== SVG_NS) return false;
				if (stack.length === 0 && tag === "svg") rootXmlns = true;
			} else if (attr === "xmlns:xlink") {
				if (val !== XLINK_NS) return false;
				tagHasXlinkDecl = true;
				if (stack.length === 0 && tag === "svg") rootXlink = true;
			} else if (attr === "href" || attr === "xlink:href") {
				if (attr === "xlink:href") tagUsesXlink = true;
				const ok = (tag === "image" && SAFE_DATA_IMG_RE.test(val)) || (tag === "use" && SAFE_FRAG_RE.test(val));
				if (!ok) return false;
			} else if (attr === "style") {
				if (val.length > 0 && (!SAFE_STYLE_ATTR_RE.test(val) || UNSAFE_CSS_KW_RE.test(val))) return false;
			} else if ((CSS_URL_CALL_RE.test(val) && !SAFE_LOCAL_URL_RE.test(val.trim())) || UNSAFE_VAL_RE.test(val)) {
				return false;
			}
			cur = vEnd + 1;
		}
		if (tagUsesXlink && !rootXlink && !tagHasXlinkDecl) return false;
		if (!selfClose) stack.push(tag);
		else if (stack.length === 0) return gt + 1 === len && rootXmlns;
		pos = gt + 1;
	}
	return stack.length === 0 && rootXmlns;
}

function sanitizeSvgTree(svgEl: Element): number {
	let blocked = 0;
	let usesXlink = false;
	const all = svgEl.getElementsByTagName("*");
	for (let idx = -1; idx < all.length; idx++) {
		const el = idx === -1 ? svgEl : all[idx];
		if (!el) continue;
		const local = el.localName.toLowerCase();
		for (let i = el.attributes.length - 1; i >= 0; i--) {
			const a = el.attributes[i];
			if (!a) continue;
			const nl = a.name.toLowerCase();
			const al = a.localName.toLowerCase();
			const isHref = nl === "href" || nl === "xlink:href" || (al === "href" && (a.namespaceURI === XLINK_NS || a.namespaceURI === null));
			if (nl.startsWith("on")) {
				if (a.namespaceURI) el.removeAttributeNS(a.namespaceURI, a.localName);
				el.removeAttribute(a.name);
				continue;
			}
			if (isHref) {
				const trimmedVal = a.value.trim();
				const extUrl = isExternalNetworkUrl(trimmedVal);
				const unsafeHref = local === "a" ? UNSAFE_LINK_HREF_RE.test(trimmedVal) : extUrl || UNSAFE_HREF_DATA_RE.test(trimmedVal);
				if (unsafeHref) {
					if (local !== "a" && extUrl) blocked++;
					if (a.namespaceURI) el.removeAttributeNS(a.namespaceURI, a.localName);
					el.removeAttribute(a.name);
					continue;
				}
				if (a.namespaceURI === XLINK_NS || nl === "xlink:href") usesXlink = true;
			}
			if (SVG_URL_ATTRS.has(al) || al === "style") {
				const res = stripExternalCss(a.value);
				if (res.blocked > 0) { blocked += res.blocked; a.value = res.css; }
			}
		}
		if (local === "style" && el.textContent) {
			const res = stripExternalCss(el.textContent);
			if (res.blocked > 0) { blocked += res.blocked; el.textContent = res.css; }
		}
	}
	if (usesXlink && !svgEl.hasAttribute("xmlns:xlink")) {
		svgEl.setAttributeNS(XMLNS_NS, "xmlns:xlink", XLINK_NS);
	}
	return blocked;
}

/** Sanitizes SVG via strict allowlist fast path or DOMPurify + external URL stripping. */
export function sanitizeSvgWithReport(svgText: string): SvgSanitizationResult {
	const trimmed = svgText.trim();
	if (isStrictSafeSvg(trimmed)) return { svg: trimmed, externalRefsBlocked: 0 };
	const cleanInput = stripDisallowedXmlCtrl(svgText);
	const frag = DOMPurify.sanitize(cleanInput, SVG_PURIFY_CONFIG);
	let root: Element | null = null;
	if (frag) {
		for (let c = frag.firstElementChild; c; c = c.nextElementSibling) {
			if (c.localName.toLowerCase() === "svg") { root = c; break; }
		}
		root ??= frag.querySelector("svg");
	}
	if (!root) return { svg: `<svg xmlns="${SVG_NS}"></svg>`, externalRefsBlocked: 0 };
	const externalRefsBlocked = sanitizeSvgTree(root);
	return { svg: getSerializer().serializeToString(root), externalRefsBlocked };
}

export const sanitizeSvg = (svgText: string): string => sanitizeSvgWithReport(svgText).svg;

type RelAction =
	| { kind: "keep"; svgId?: string }
	| { kind: "vba" | "activex"; target?: string }
	| { kind: "track" | "removed" }
	| { kind: "rename"; updated: string; svgId?: string };

function classifyRel(
	relsPath: string, id: string, type: string, target: string, mode: string,
	removedLower: ReadonlySet<string>, renamedLower: ReadonlyMap<string, string>
): RelAction {
	const isExt = mode === "external" || isExternalNetworkUrl(target);
	if (isVbaRelationshipType(type)) return { kind: "vba", target: !isExt && target ? resolveOoxmlTargetPath(relsPath, target) : undefined };
	if (isActiveXRelationshipType(type)) return { kind: "activex", target: !isExt && target ? resolveOoxmlTargetPath(relsPath, target) : undefined };
	if (isExt) return isAllowedExternalHyperlinkType(type) ? { kind: "keep" } : { kind: "track" };
	if (!target) return { kind: "keep" };
	const resolved = resolveOoxmlTargetPath(relsPath, target);
	const resLower = resolved.toLowerCase();
	if (isVbaExecutablePath(resolved)) return { kind: "vba", target: resolved };
	if (isActiveXPath(resolved)) return { kind: "activex", target: resolved };
	if (removedLower.has(resLower)) return { kind: "removed" };
	const renamed = renamedLower.get(resLower);
	if (renamed) {
		const updated = formatRelativeOoxmlTarget(relsPath, target, renamed);
		const svgId = renamed.toLowerCase().endsWith(".svg") && id ? id : undefined;
		return updated !== target ? { kind: "rename", updated, svgId } : { kind: "keep", svgId };
	}
	return { kind: "keep", svgId: resLower.endsWith(".svg") && id ? id : undefined };
}

/** Sanitizes an OOXML `*.rels` XML document (VBA/ActiveX removal, external blocking, target rewrites). */
export function sanitizeRelationshipsXml(
	relsXml: string, relsPath: string, options?: RelationshipsSanitizationOptions
): RelationshipsSanitizationResult {
	const removedLower = options?.removedPartPathsLower ?? new Set<string>();
	const renamedLower = options?.renamedPartsLower ?? new Map<string, string>();
	const result: RelationshipsSanitizationResult = {
		xml: relsXml, changed: false, macrosStripped: false, activeXStripped: false,
		externalTrackingBlocked: 0, removedVbaTargets: [], removedActiveXTargets: [], svgRelIds: new Set<string>(),
	};

	if (!relsXml.includes("<!--") && !relsXml.includes("<![CDATA[") && !relsXml.includes("&") && !relsXml.includes(":Relationship")) {
		let needsDom = false;
		const fastSvgIds = new Set<string>();
		REL_TAG_RE.lastIndex = 0;
		let m: RegExpExecArray | null;
		while ((m = REL_TAG_RE.exec(relsXml)) !== null) {
			let id = "", type = "", target = "", mode = "";
			ATTR_PAIR_RE.lastIndex = 0;
			let am: RegExpExecArray | null;
			while ((am = ATTR_PAIR_RE.exec(m[1] ?? "")) !== null) {
				const v = am[2] ?? am[3] ?? "";
				if (am[1] === "Id") id = v; else if (am[1] === "Type") type = v;
				else if (am[1] === "Target") target = v; else if (am[1] === "TargetMode") mode = v.trim().toLowerCase();
			}
			const act = classifyRel(relsPath, id, type, target, mode, removedLower, renamedLower);
			if (act.kind !== "keep") { needsDom = true; break; }
			if (act.svgId) fastSvgIds.add(act.svgId);
		}
		if (!needsDom) { result.svgRelIds = fastSvgIds; return result; }
	}

	const doc = getParser().parseFromString(relsXml, "application/xml");
	if (doc.getElementsByTagName("parsererror").length > 0) return result;
	const rels: Element[] = [];
	const all = doc.getElementsByTagName("*");
	for (let i = 0; i < all.length; i++) if (all[i]?.localName === "Relationship") rels.push(all[i]!);

	for (const rel of rels) {
		const act = classifyRel(
			relsPath, rel.getAttribute("Id") ?? "", rel.getAttribute("Type") ?? "",
			rel.getAttribute("Target") ?? "", (rel.getAttribute("TargetMode") ?? "").trim().toLowerCase(),
			removedLower, renamedLower
		);
		if (act.kind === "keep") { if (act.svgId) result.svgRelIds.add(act.svgId); continue; }
		result.changed = true;
		if (act.kind === "rename") {
			rel.setAttribute("Target", act.updated);
			if (act.svgId) result.svgRelIds.add(act.svgId);
			continue;
		}
		rel.parentNode?.removeChild(rel);
		if (act.kind === "vba") { result.macrosStripped = true; if (act.target) result.removedVbaTargets.push(act.target); }
		else if (act.kind === "activex") { result.activeXStripped = true; if (act.target) result.removedActiveXTargets.push(act.target); }
		else if (act.kind === "track") result.externalTrackingBlocked++;
	}
	if (result.changed) result.xml = preserveXmlDecl(relsXml, getSerializer().serializeToString(doc));
	return result;
}

/** Cleans `[Content_Types].xml` for stripped VBA/ActiveX, macro main types, and transcoded media. */
export function sanitizeContentTypesXml(ctXml: string, opts: ContentTypesUpdateOptions): string {
	const doc = getParser().parseFromString(ctXml, "application/xml");
	const root = doc.documentElement;
	if (!root || doc.getElementsByTagName("parsererror").length > 0) return ctXml;

	const existingExts = new Set<string>();
	const children: Element[] = [];
	for (let c = root.firstElementChild; c; c = c.nextElementSibling) children.push(c);
	let changed = false;

	for (const el of children) {
		const ctLower = (el.getAttribute("ContentType") ?? "").trim().toLowerCase();
		if (el.localName === "Default") {
			const ext = (el.getAttribute("Extension") ?? "").trim().toLowerCase();
			if ((opts.strippedVba && ctLower.includes("vbaproject")) || (opts.strippedActiveX && ctLower.includes("activex"))) {
				root.removeChild(el); changed = true;
			} else if (ext) existingExts.add(ext);
		} else if (el.localName === "Override") {
			const normPart = normalizeZipPath(el.getAttribute("PartName") ?? "").toLowerCase();
			if (
				opts.removedPartPathsLower.has(normPart) || isVbaExecutablePath(normPart) || isActiveXPath(normPart) ||
				ctLower.includes("vbaproject") || ctLower.includes("vbadata") || ctLower.includes("activex")
			) {
				root.removeChild(el); changed = true; continue;
			}
			const renamed = opts.renamedPartsLower.get(normPart);
			if (renamed) {
				el.setAttribute("PartName", `/${normalizeZipPath(renamed)}`);
				const dot = renamed.lastIndexOf(".");
				const mapped = EXT_CT_MAP[dot >= 0 ? renamed.slice(dot + 1).toLowerCase() : ""];
				if (mapped) el.setAttribute("ContentType", mapped);
				changed = true; continue;
			}
			const upgraded = opts.stripMacroMainTypes ? MACRO_MAIN_CT_MAP[ctLower] : undefined;
			if (upgraded) { el.setAttribute("ContentType", upgraded); changed = true; }
		}
	}

	const rootNs = root.namespaceURI ?? CONTENT_TYPES_NS;
	for (const rawExt of opts.addedExtensions) {
		const ext = rawExt.trim().toLowerCase();
		const ct = ext && !existingExts.has(ext) ? EXT_CT_MAP[ext] : undefined;
		if (!ct) continue;
		const defEl = doc.createElementNS(rootNs, "Default");
		defEl.setAttribute("Extension", ext);
		defEl.setAttribute("ContentType", ct);
		root.insertBefore(defEl, root.firstChild);
		existingExts.add(ext);
		changed = true;
	}
	return changed ? preserveXmlDecl(ctXml, getSerializer().serializeToString(doc)) : ctXml;
}

/** Upgrades `<a:blip>` elements containing `<asvg:svgBlip>` to reference the vector SVG directly. */
export function upgradeSvgBlipsInXml(xml: string, validSvgRelIds?: ReadonlySet<string>): SvgBlipUpgradeResult {
	if (!xml.includes("svgBlip")) return { xml, upgradedCount: 0 };
	const doc = getParser().parseFromString(xml, "application/xml");
	if (doc.getElementsByTagName("parsererror").length > 0) return { xml, upgradedCount: 0 };
	const getEmbed = (el: Element): string => el.getAttributeNS(REL_OFFICE_NS, "embed") || el.getAttribute("r:embed") || "";

	let upgradedCount = 0;
	const all = doc.getElementsByTagName("*");
	for (let i = 0; i < all.length; i++) {
		const el = all[i];
		if (!el || el.localName !== "blip" || (el.namespaceURI !== DRAWINGML_NS && el.tagName !== "a:blip")) continue;
		let svgRelId = "";
		const desc = el.getElementsByTagName("*");
		for (let j = 0; j < desc.length; j++) {
			const c = desc[j];
			if (c && c.localName === "svgBlip" && (c.namespaceURI === ASVG_NS || c.tagName === "asvg:svgBlip")) {
				svgRelId = getEmbed(c).trim();
				if (svgRelId) break;
			}
		}
		if (!svgRelId || (validSvgRelIds && !validSvgRelIds.has(svgRelId)) || getEmbed(el).trim() === svgRelId) continue;
		if (el.hasAttributeNS(REL_OFFICE_NS, "embed")) el.setAttributeNS(REL_OFFICE_NS, "r:embed", svgRelId);
		else if (el.hasAttribute("r:embed")) el.setAttribute("r:embed", svgRelId);
		else {
			el.setAttributeNS(REL_OFFICE_NS, "r:embed", svgRelId);
			if (!el.ownerDocument.documentElement?.hasAttribute("xmlns:r")) el.setAttributeNS(XMLNS_NS, "xmlns:r", REL_OFFICE_NS);
		}
		upgradedCount++;
	}
	return upgradedCount > 0 ? { xml: preserveXmlDecl(xml, getSerializer().serializeToString(doc)), upgradedCount } : { xml, upgradedCount: 0 };
}
