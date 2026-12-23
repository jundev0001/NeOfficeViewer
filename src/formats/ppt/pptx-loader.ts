import {
	buildPresentation,
	renderSlide,
	type EmbeddedFontLimits,
	type FontFaceConfig,
	type MediaResolver,
	type PptxFiles,
	type PresentationData,
	type ResolvedMedia,
	type SlideHandle,
} from "@aiden0z/pptx-renderer";
import { CorruptedDocumentError, type OfficeExtension, type SanitizationReport } from "../../contracts/types";
import { extractAllOmmlFromXml, ommlToLatexResult, type ExtractedOmmlEquation } from "../../core/math";
import {
	decodeMetafileToSvg,
	ensureBmpHeader,
	isBmpBuffer,
	isDibBuffer,
	tiffFirstPageToPng,
} from "../../core/media";
import { normalizeZipPath, preprocessOoxmlPackage, resolveOoxmlTargetPath } from "../../core/ooxml";
import { revokeBlobUrls, toUint8Array, utf8Decoder } from "../../utils/dom";
import {
	decryptOfficeBytesIfNeeded,
	findDirectChild,
	findFirstDescendant,
	getAttrByLocalName,
	getCompanionRelsPath,
	getDirectChildren,
	getLocalName,
	parseRelsMap,
	parseXmlDoc,
	sanitizeDomSvgsAndImages,
} from "../../utils/ooxml-helpers";

export const PPT_MATH_MARKER_PREFIX = "\u27E6NEOFFICE_PPT_MATH_";
export const PPT_MATH_MARKER_SUFFIX = "\u27E7";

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

const DRAWINGML_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
const DRAWINGML_NS_SET = new Set([DRAWINGML_NS, "http://purl.oclc.org/ooxml/drawingml/main"]);
const PRESENTATIONML_NS_SET = new Set([
	"http://schemas.openxmlformats.org/presentationml/2006/main",
	"http://purl.oclc.org/ooxml/presentationml/main",
]);
const A14_NS = "http://schemas.microsoft.com/office/drawing/2010/main";
const OMML_NS_SET = new Set([
	"http://schemas.openxmlformats.org/officeDocument/2006/math",
	"http://purl.oclc.org/ooxml/officeDocument/math",
]);
const PPTX_MCE_NS = [
	"http://schemas.openxmlformats.org/presentationml/2006/main",
	"http://purl.oclc.org/ooxml/presentationml/main",
	DRAWINGML_NS,
	"http://purl.oclc.org/ooxml/drawingml/main",
	"http://schemas.openxmlformats.org/drawingml/2006/chart",
	"http://purl.oclc.org/ooxml/drawingml/chart",
	"http://schemas.openxmlformats.org/drawingml/2006/diagram",
	"http://purl.oclc.org/ooxml/drawingml/diagram",
	"http://schemas.openxmlformats.org/drawingml/2006/picture",
	"http://schemas.openxmlformats.org/officeDocument/2006/relationships",
	"http://schemas.openxmlformats.org/officeDocument/2006/math",
	"http://purl.oclc.org/ooxml/officeDocument/math",
	"http://schemas.microsoft.com/office/drawing/2008/diagram",
	A14_NS,
	"http://schemas.microsoft.com/office/drawing/2016/SVG/main",
];
const PPTX_MCE_PREFIXES = ["p", "a", "c", "dgm", "dsp", "pic", "r", "a14", "m", "asvg"];
const NATIVE_OMML = new Set([
	"oMath", "oMathPara", "oMathParaPr", "argPr", "ctrlPr", "r", "rPr", "t",
	"f", "fPr", "num", "den", "rad", "radPr", "deg", "e",
	"sSub", "sSubPr", "sSup", "sSupPr", "sSubSup", "sSubSupPr", "sub", "sup",
	"d", "dPr", "nary", "naryPr", "m", "mPr", "mr", "func", "funcPr", "fName",
]);
const OMML_PR = new Set([
	"oMathParaPr", "argPr", "ctrlPr", "rPr", "fPr", "radPr",
	"sSubPr", "sSupPr", "sSubSupPr", "dPr", "naryPr", "mPr", "funcPr",
]);
const XML_ENTITIES: Readonly<Record<string, string>> = Object.assign(Object.create(null) as Record<string, string>, {
	lt: "<", gt: ">", amp: "&", quot: '"', apos: "'",
});
const MAX_XML_DEPTH = 256;

const PPTX_FONTS_RE = /^ppt\/fonts\/[^/]+\.fntdata$/i;
const LAZY_PPTX_MEDIA_EXTS: ReadonlySet<string> = new Set(["tif", "tiff", "emf", "emz", "wmz", "dib", "bmp"]);
const EMBEDDED_FONT_VARIANTS: ReadonlyArray<readonly [string, string, string]> = [
	["regular", "400", "normal"],
	["bold", "700", "normal"],
	["italic", "400", "italic"],
	["boldItalic", "700", "italic"],
];
const ODTTF_DASHED_GUID_RE = /([0-9a-fA-F]{8})-([0-9a-fA-F]{4})-([0-9a-fA-F]{4})-([0-9a-fA-F]{4})-([0-9a-fA-F]{12})/;
const ODTTF_PLAIN_GUID_RE = /([0-9a-fA-F]{32})/;
const PPTX_SLIDE_RELS_RE = /^ppt\/slides\/_rels\/[^/]+\.xml\.rels$/;
const PPTX_SLIDES_RE = /^ppt\/slides\/[^/]+\.xml$/;
const PPTX_LAYOUT_RELS_RE = /^ppt\/slideLayouts\/_rels\/[^/]+\.xml\.rels$/;
const PPTX_LAYOUTS_RE = /^ppt\/slideLayouts\/[^/]+\.xml$/;
const PPTX_MASTER_RELS_RE = /^ppt\/slideMasters\/_rels\/[^/]+\.xml\.rels$/;
const PPTX_MASTERS_RE = /^ppt\/slideMasters\/[^/]+\.xml$/;
const PPTX_THEMES_RE = /^ppt\/theme\/(?!themeOverride[^/]*\.xml$)[^/]+\.xml$/;
const PPTX_THEME_OVERRIDES_RE = /^ppt\/theme\/themeOverride[^/]*\.xml$/;
const PPTX_CHART_RELS_RE = /^ppt\/charts\/_rels\/[^/]+\.xml\.rels$/;
const PPTX_CHARTS_RE = /^ppt\/charts\/(?!style[^/]*\.xml$)(?!colors[^/]*\.xml$)[^/]+\.xml$/;
const PPTX_CHART_STYLES_RE = /^ppt\/charts\/style[^/]*\.xml$/;
const PPTX_CHART_COLORS_RE = /^ppt\/charts\/colors[^/]*\.xml$/;
const PPTX_DIAGRAMS_RE = /^ppt\/diagrams\/[^/]+\.xml$/;

export interface PptMathPlaceholder { id: number; marker: string; latex: string; display: boolean }
export interface PptSlideModel {
	index: number;
	slideNumber: number;
	title: string;
	bodyText: string;
	speakerNotes: string;
	equations: ExtractedOmmlEquation[];
	mathPlaceholders: Map<number, PptMathPlaceholder>;
}
export interface LoadedPptDeck {
	kind: "pptx" | "ppt";
	width: number;
	height: number;
	slides: PptSlideModel[];
	sanitizationReport: SanitizationReport;
	readonly mediaResolver?: MediaResolver;
	readonly embeddedFontFaces?: readonly FontFaceConfig[];
	renderSlideElement: (
		slideIndex: number,
		doc: Document,
		onNavigateSlide?: (targetSlideIndex: number) => void
	) => { element: HTMLElement; ready: Promise<void>; dispose: () => void };
	disposeDeck: () => void;
}
export interface PptLoadOptions {
	extension: OfficeExtension;
	password?: string;
	requestPassword?: (reason?: string) => Promise<string | null>;
}

interface NsXmlNode {
	rawTagName: string;
	prefix: string;
	local: string;
	nsUri: string;
	attrs: Record<string, string> | null;
	xmlnsDeclared: Record<string, string> | null;
	nsScope: Record<string, string>;
	children: NsXmlNode[] | null;
	start: number;
	openEnd: number;
	end: number;
}

function decodeXmlEntities(raw: string): string {
	if (!raw.includes("&")) return raw;
	return raw.replace(/&(#x[0-9a-fA-F]+|#\d+|[a-zA-Z]+);/g, (full, ent: string) => {
		if (ent.charCodeAt(0) === 35) {
			const cp = ent.charCodeAt(1) === 120 || ent.charCodeAt(1) === 88
				? Number.parseInt(ent.slice(2), 16)
				: Number.parseInt(ent.slice(1), 10);
			return Number.isFinite(cp) && cp >= 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : full;
		}
		return XML_ENTITIES[ent] ?? full;
	});
}

const isNameStart = (c: number): boolean => (c >= 65 && c <= 90) || (c >= 97 && c <= 122) || c === 95 || c >= 128;

function findTagEnd(xml: string, pos: number): number {
	const len = xml.length;
	let quote = 0;
	while (pos < len) {
		const ch = xml.charCodeAt(pos);
		if (quote !== 0) {
			if (ch === quote) quote = 0;
		} else if (ch === 34 || ch === 39) {
			quote = ch;
		} else if (ch === 62) {
			return pos;
		}
		pos += 1;
	}
	return -1;
}

function hasXmlnsSubstr(xml: string, start: number, end: number): boolean {
	const limit = end - 4;
	for (let i = start; i < limit; i += 1) {
		if (
			xml.charCodeAt(i) === 120 &&
			xml.charCodeAt(i + 1) === 109 &&
			xml.charCodeAt(i + 2) === 108 &&
			xml.charCodeAt(i + 3) === 110 &&
			xml.charCodeAt(i + 4) === 115
		) return true;
	}
	return false;
}

function parseAttrsAndXmlns(
	xml: string,
	start: number,
	end: number,
	parentNs: Record<string, string>,
	xmlnsOnly = false
): { attrs: Record<string, string> | null; xmlnsDeclared: Record<string, string> | null; nsScope: Record<string, string> } | null {
	let p = start;
	let attrs: Record<string, string> | null = null;
	let xmlnsDeclared: Record<string, string> | null = null;
	while (p < end) {
		while (p < end && xml.charCodeAt(p) <= 32) p += 1;
		if (p >= end) break;
		if (!isNameStart(xml.charCodeAt(p))) return null;
		const aStart = p;
		while (p < end) {
			const c = xml.charCodeAt(p);
			if (c <= 32 || c === 61) break;
			p += 1;
		}
		const aName = xml.slice(aStart, p);
		while (p < end && xml.charCodeAt(p) <= 32) p += 1;
		if (p >= end || xml.charCodeAt(p) !== 61) return null;
		p += 1;
		while (p < end && xml.charCodeAt(p) <= 32) p += 1;
		if (p >= end) return null;
		const q = xml.charCodeAt(p);
		if (q !== 34 && q !== 39) return null;
		const vEnd = xml.indexOf(q === 34 ? '"' : "'", p + 1);
		if (vEnd < 0 || vEnd >= end) return null;
		const rawVal = xml.slice(p + 1, vEnd);
		p = vEnd + 1;

		if (aName === "xmlns") {
			xmlnsDeclared ??= Object.create(null) as Record<string, string>;
			xmlnsDeclared[""] = decodeXmlEntities(rawVal);
		} else if (aName.startsWith("xmlns:")) {
			xmlnsDeclared ??= Object.create(null) as Record<string, string>;
			xmlnsDeclared[aName.slice(6)] = decodeXmlEntities(rawVal);
		} else if (!xmlnsOnly) {
			attrs ??= Object.create(null) as Record<string, string>;
			attrs[aName] = decodeXmlEntities(rawVal);
		}
	}
	const nsScope = xmlnsDeclared
		? Object.assign(Object.create(null) as Record<string, string>, parentNs, xmlnsDeclared)
		: parentNs;
	return { attrs, xmlnsDeclared, nsScope };
}

function getTagAttrLocal(xml: string, start: number, end: number, targetLocal: string): string | null {
	let p = start;
	while (p < end) {
		while (p < end && xml.charCodeAt(p) <= 32) p += 1;
		if (p >= end) break;
		const aStart = p;
		let colon = -1;
		while (p < end) {
			const c = xml.charCodeAt(p);
			if (c <= 32 || c === 61) break;
			if (c === 58) colon = p;
			p += 1;
		}
		const local = colon >= 0 ? xml.slice(colon + 1, p) : xml.slice(aStart, p);
		while (p < end && xml.charCodeAt(p) <= 32) p += 1;
		if (p >= end || xml.charCodeAt(p) !== 61) break;
		p += 1;
		while (p < end && xml.charCodeAt(p) <= 32) p += 1;
		if (p >= end) break;
		const q = xml.charCodeAt(p);
		if (q !== 34 && q !== 39) break;
		const vEnd = xml.indexOf(q === 34 ? '"' : "'", p + 1);
		if (vEnd < 0 || vEnd >= end) break;
		if (local === targetLocal) return decodeXmlEntities(xml.slice(p + 1, vEnd));
		p = vEnd + 1;
	}
	return null;
}

function skipSpecialXmlToken(xml: string, lt: number): number {
	const c1 = xml.charCodeAt(lt + 1);
	if (c1 === 63) {
		const end = xml.indexOf("?>", lt + 2);
		return end < 0 ? -1 : end + 2;
	}
	if (c1 === 33) {
		if (xml.startsWith("<!--", lt)) {
			const end = xml.indexOf("-->", lt + 4);
			return end < 0 ? -1 : end + 3;
		}
		if (xml.startsWith("<![CDATA[", lt)) {
			const end = xml.indexOf("]]>", lt + 9);
			return end < 0 ? -1 : end + 3;
		}
		const end = xml.indexOf(">", lt + 2);
		return end < 0 ? -1 : end + 1;
	}
	return -2;
}

function parseMathSubtree(xml: string, startLt: number, parentNs: Record<string, string>): NsXmlNode | null {
	const len = xml.length;
	let pos = startLt;
	const stack: NsXmlNode[] = [];
	let root: NsXmlNode | null = null;

	while (pos < len) {
		const lt = pos === startLt ? startLt : xml.indexOf("<", pos);
		if (lt < 0) return null;
		const special = skipSpecialXmlToken(xml, lt);
		if (special === -1) return null;
		if (special >= 0) { pos = special; continue; }

		const c1 = xml.charCodeAt(lt + 1);
		if (c1 === 47) {
			let p = lt + 2;
			if (p >= len || !isNameStart(xml.charCodeAt(p))) return null;
			while (p < len) {
				const ch = xml.charCodeAt(p);
				if (ch <= 32 || ch === 62) break;
				p += 1;
			}
			const closeName = xml.slice(lt + 2, p);
			while (p < len && xml.charCodeAt(p) <= 32) p += 1;
			if (p >= len || xml.charCodeAt(p) !== 62 || stack.length === 0) return null;
			const popped = stack.pop();
			if (!popped || popped.rawTagName !== closeName) return null;
			popped.end = p + 1;
			if (stack.length === 0) return root;
			pos = p + 1;
			continue;
		}

		if (lt + 1 >= len || !isNameStart(c1)) return null;
		let p = lt + 1;
		let colon = -1;
		while (p < len) {
			const ch = xml.charCodeAt(p);
			if (ch <= 32 || ch === 62 || ch === 47) break;
			if (ch === 60) return null;
			if (ch === 58) colon = p;
			p += 1;
		}
		const gt = findTagEnd(xml, p);
		if (gt < 0) return null;
		const selfClosing = xml.charCodeAt(gt - 1) === 47;
		const attrEnd = selfClosing ? gt - 1 : gt;
		const rawTagName = xml.slice(lt + 1, p);
		const prefix = colon >= 0 ? xml.slice(lt + 1, colon) : "";
		const local = colon >= 0 ? xml.slice(colon + 1, p) : rawTagName;
		const parent = stack.length > 0 ? stack[stack.length - 1]! : null;
		const parsed = parseAttrsAndXmlns(xml, p, attrEnd, parent ? parent.nsScope : parentNs, false);
		if (!parsed) return null;
		const node: NsXmlNode = {
			rawTagName,
			prefix,
			local,
			nsUri: parsed.nsScope[prefix] ?? "",
			attrs: parsed.attrs,
			xmlnsDeclared: parsed.xmlnsDeclared,
			nsScope: parsed.nsScope,
			children: null,
			start: lt,
			openEnd: gt + 1,
			end: selfClosing ? gt + 1 : -1,
		};
		if (parent) {
			if (!parent.children) parent.children = [node];
			else parent.children.push(node);
		} else {
			root = node;
		}
		if (selfClosing) {
			if (stack.length === 0) return root;
		} else {
			if (stack.length >= MAX_XML_DEPTH) return null;
			stack.push(node);
		}
		pos = gt + 1;
	}
	return null;
}

function getOmmlValAttr(node: NsXmlNode | undefined): string | null {
	const attrs = node?.attrs;
	if (!attrs) return null;
	if ("m:val" in attrs) return attrs["m:val"] ?? null;
	if ("val" in attrs) return attrs.val ?? null;
	for (const k of Object.keys(attrs)) {
		if (k.endsWith(":val")) return attrs[k] ?? null;
	}
	return null;
}

function isOmmlOnOff(node: NsXmlNode | undefined): boolean {
	if (!node) return false;
	const val = getOmmlValAttr(node);
	if (val === null) return true;
	const norm = val.trim().toLowerCase();
	return norm !== "0" && norm !== "off" && norm !== "false";
}

function hasNonEmptyOmmlContent(node: NsXmlNode | undefined): boolean {
	const kids = node?.children;
	if (!kids || kids.length === 0) return false;
	for (let i = 0; i < kids.length; i += 1) {
		const ch = kids[i];
		if (ch && !OMML_PR.has(ch.local)) return true;
	}
	return false;
}

function hasUnsupportedOmmlRunStyle(rPrNode: NsXmlNode): boolean {
	const kids = rPrNode.children;
	if (!kids) return false;
	for (let i = 0; i < kids.length; i += 1) {
		const prop = kids[i];
		if (!prop || !OMML_NS_SET.has(prop.nsUri)) continue;
		if (prop.local === "scr") {
			const val = getOmmlValAttr(prop)?.trim().toLowerCase() ?? "";
			if (val && val !== "roman") return true;
		} else if (prop.local === "sty") {
			const val = getOmmlValAttr(prop)?.trim().toLowerCase() ?? "";
			if (val === "b" || val === "bi") return true;
		}
	}
	return false;
}

function isOmmlSupportedByPptxRendererNode(a14MathNode: NsXmlNode): boolean {
	if (a14MathNode.nsUri !== A14_NS) return false;
	let hasRoot = false;
	const check = (node: NsXmlNode): boolean => {
		const loc = node.local;
		if (!OMML_NS_SET.has(node.nsUri) || !NATIVE_OMML.has(loc)) return false;
		if (OMML_PR.has(loc)) return true;
		if (loc === "oMath" || loc === "oMathPara") hasRoot = true;
		const kids = node.children ?? [];
		if (loc === "r") {
			let hasText = false;
			for (const ch of kids) {
				if (ch.local === "rPr" && (DRAWINGML_NS_SET.has(ch.nsUri) || OMML_NS_SET.has(ch.nsUri))) {
					if (OMML_NS_SET.has(ch.nsUri) && hasUnsupportedOmmlRunStyle(ch)) return false;
					continue;
				}
				if (ch.local === "t" && OMML_NS_SET.has(ch.nsUri)) { hasText = true; continue; }
				return false;
			}
			return hasText;
		}
		if (loc === "f") {
			let hasNum = false;
			let hasDen = false;
			for (const ch of kids) {
				if (ch.local === "fPr") {
					const val = getOmmlValAttr(ch.children?.find((c) => c.local === "type"));
					if (val && !["bar", "noBar", "skw", "lin"].includes(val)) return false;
				} else if (ch.local === "num") hasNum = true;
				else if (ch.local === "den") hasDen = true;
				if (!check(ch)) return false;
			}
			return hasNum && hasDen;
		}
		if (loc === "nary") {
			let subHide = false;
			let supHide = false;
			let subNode: NsXmlNode | undefined;
			let supNode: NsXmlNode | undefined;
			for (const ch of kids) {
				if (ch.local === "naryPr") {
					const val = getOmmlValAttr(ch.children?.find((c) => c.local === "limLoc"));
					if (val && val !== "subSup" && val !== "undOvr") return false;
					if (isOmmlOnOff(ch.children?.find((c) => c.local === "subHide"))) subHide = true;
					if (isOmmlOnOff(ch.children?.find((c) => c.local === "supHide"))) supHide = true;
				} else if (ch.local === "sub") {
					subNode = ch;
				} else if (ch.local === "sup") {
					supNode = ch;
				}
				if (!check(ch)) return false;
			}
			if ((subHide && hasNonEmptyOmmlContent(subNode)) || (supHide && hasNonEmptyOmmlContent(supNode))) {
				return false;
			}
			return true;
		}
		return kids.every(check);
	};
	const top = a14MathNode.children ?? [];
	return top.length > 0 && top.every((ch) => (ch.local === "oMath" || ch.local === "oMathPara") && check(ch)) && hasRoot;
}

function findFirstDrawingMlRunPropsNode(mathWrapper: NsXmlNode): NsXmlNode | null {
	let fallback: NsXmlNode | null = null;
	const walk = (node: NsXmlNode): NsXmlNode | null => {
		const kids = node.children;
		if (!kids) return null;
		for (let i = 0; i < kids.length; i += 1) {
			const el = kids[i]!;
			if (el.local === "rPr") {
				const ns = el.nsUri;
				if (DRAWINGML_NS_SET.has(ns) || (!OMML_NS_SET.has(ns) && el.rawTagName === "a:rPr")) {
					fallback ??= el;
					const a = el.attrs;
					if ((a && ("sz" in a || "b" in a || "u" in a)) || (el.children && el.children.length > 0)) {
						return el;
					}
				}
			}
			const found = walk(el);
			if (found) return found;
		}
		return null;
	};
	return walk(mathWrapper) ?? fallback;
}

function collectInheritedXmlnsForRPr(
	rPrNode: NsXmlNode,
	rScope: Record<string, string>
): Array<readonly [string, string]> {
	const needed = new Map<string, string>();
	const walk = (node: NsXmlNode, known: Record<string, string>): void => {
		const curKnown = node.xmlnsDeclared
			? Object.assign(Object.create(null) as Record<string, string>, known, node.xmlnsDeclared)
			: known;
		const elemUri = node.nsScope[node.prefix];
		if (elemUri && curKnown[node.prefix] !== elemUri && !needed.has(node.prefix)) {
			needed.set(node.prefix, elemUri);
		}
		if (node.attrs) {
			for (const attrName of Object.keys(node.attrs)) {
				const c = attrName.indexOf(":");
				if (c <= 0) continue;
				const ap = attrName.slice(0, c);
				if (ap === "xml") continue;
				const aUri = node.nsScope[ap];
				if (aUri && curKnown[ap] !== aUri && !needed.has(ap)) {
					needed.set(ap, aUri);
				}
			}
		}
		if (node.children) {
			for (let i = 0; i < node.children.length; i += 1) walk(node.children[i]!, curKnown);
		}
	};
	walk(rPrNode, rScope);
	return Array.from(needed.entries());
}

function stripItalicFromOpenTag(
	openTag: string,
	injectXmlns?: ReadonlyArray<readonly [string, string]>
): string {
	const len = openTag.length;
	let p = 1;
	while (p < len) {
		const c = openTag.charCodeAt(p);
		if (c <= 32 || c === 62 || c === 47) break;
		p += 1;
	}
	const out: string[] = [openTag.slice(0, p)];
	let cursor = p;
	while (p < len) {
		const wsStart = p;
		while (p < len && openTag.charCodeAt(p) <= 32) p += 1;
		if (p >= len) break;
		const c = openTag.charCodeAt(p);
		if (c === 62 || c === 47) break;
		const nameStart = p;
		while (p < len) {
			const nc = openTag.charCodeAt(p);
			if (nc <= 32 || nc === 61 || nc === 62 || nc === 47) break;
			p += 1;
		}
		const attrName = openTag.slice(nameStart, p);
		while (p < len && openTag.charCodeAt(p) <= 32) p += 1;
		if (p >= len || openTag.charCodeAt(p) !== 61) break;
		p += 1;
		while (p < len && openTag.charCodeAt(p) <= 32) p += 1;
		if (p >= len) break;
		const q = openTag.charCodeAt(p);
		if (q !== 34 && q !== 39) break;
		const vEnd = openTag.indexOf(q === 34 ? '"' : "'", p + 1);
		if (vEnd < 0) break;
		const rawVal = openTag.slice(p + 1, vEnd);
		p = vEnd + 1;
		if (attrName === "i" && (rawVal === "1" || rawVal === "true")) {
			if (wsStart > cursor) out.push(openTag.slice(cursor, wsStart));
			cursor = p;
		}
	}
	const tail = openTag.slice(cursor);
	if (injectXmlns && injectXmlns.length > 0) {
		const closeIdx = tail.endsWith("/>") ? tail.length - 2 : tail.endsWith(">") ? tail.length - 1 : tail.length;
		const extra = injectXmlns.map(([prefix, uri]) => (prefix ? ` xmlns:${prefix}="${uri}"` : ` xmlns="${uri}"`)).join("");
		out.push(tail.slice(0, closeIdx), extra, tail.slice(closeIdx));
	} else {
		out.push(tail);
	}
	return out.join("");
}

function buildReplacementRunXml(
	slideXml: string,
	sourceRPr: NsXmlNode | null,
	marker: string,
	outerScope: Record<string, string>
): string {
	const needA = outerScope.a !== DRAWINGML_NS;
	const rOpen = needA ? `<a:r xmlns:a="${DRAWINGML_NS}">` : "<a:r>";
	if (!sourceRPr) return `${rOpen}<a:t>${marker}</a:t></a:r>`;
	const rScope = needA
		? Object.assign(Object.create(null) as Record<string, string>, outerScope, { a: DRAWINGML_NS })
		: outerScope;
	const missingXmlns = collectInheritedXmlnsForRPr(sourceRPr, rScope);
	const cleanOpen = stripItalicFromOpenTag(slideXml.slice(sourceRPr.start, sourceRPr.openEnd), missingXmlns);
	const rPrXml = sourceRPr.end > sourceRPr.openEnd
		? `${cleanOpen}${slideXml.slice(sourceRPr.openEnd, sourceRPr.end)}`
		: cleanOpen;
	return `${rOpen}${rPrXml}<a:t>${marker}</a:t></a:r>`;
}

function collectEquationsFromSubtree(
	node: NsXmlNode,
	slideXml: string,
	out: ExtractedOmmlEquation[]
): ExtractedOmmlEquation | null {
	let firstPara: ExtractedOmmlEquation | null = null;
	let firstInline: ExtractedOmmlEquation | null = null;
	const walk = (el: NsXmlNode): void => {
		if (el.local === "oMathPara" || el.local === "oMath") {
			const xmlSnippet = slideXml.slice(el.start, el.end);
			const conv = ommlToLatexResult(xmlSnippet);
			if (conv.latex) {
				const eq: ExtractedOmmlEquation = { latex: conv.latex, display: el.local === "oMathPara", xmlSnippet };
				out.push(eq);
				if (el.local === "oMathPara") firstPara ??= eq;
				else firstInline ??= eq;
			}
			return;
		}
		if (!el.children) return;
		for (let i = 0; i < el.children.length; i += 1) walk(el.children[i]!);
	};
	walk(node);
	return firstPara ?? firstInline;
}

function scanAndPatchPptxMath(
	slideXml: string,
	collectEquations: boolean
): { xml: string; placeholders: Map<number, PptMathPlaceholder>; changed: boolean; equations: ExtractedOmmlEquation[] } {
	const placeholders = new Map<number, PptMathPlaceholder>();
	const equations: ExtractedOmmlEquation[] = [];
	if (!slideXml.includes("oMath")) return { xml: slideXml, placeholders, changed: false, equations };

	const mayHaveA14 = slideXml.includes(A14_NS) || slideXml.includes("a14:m");
	if (!collectEquations && !mayHaveA14) return { xml: slideXml, placeholders, changed: false, equations };

	const hasAltContent = collectEquations && slideXml.includes("AlternateContent");
	const len = slideXml.length;
	let pos = 0;
	const tagStack: string[] = [];
	const rootScope = Object.create(null) as Record<string, string>;
	const nsFrames: Array<{ depth: number; scope: Record<string, string> }> = [];
	const replacements: Array<{ start: number; end: number; replacement: string }> = [];
	let counter = 0;

	const abort = () => ({
		xml: slideXml,
		placeholders: new Map<number, PptMathPlaceholder>(),
		changed: false,
		equations: collectEquations ? extractAllOmmlFromXml(slideXml) : [],
	});

	while (pos < len) {
		const lt = slideXml.indexOf("<", pos);
		if (lt < 0) break;
		const special = skipSpecialXmlToken(slideXml, lt);
		if (special === -1) return abort();
		if (special >= 0) { pos = special; continue; }

		const c1 = slideXml.charCodeAt(lt + 1);
		if (c1 === 47) {
			let p = lt + 2;
			if (p >= len || !isNameStart(slideXml.charCodeAt(p))) return abort();
			while (p < len) {
				const ch = slideXml.charCodeAt(p);
				if (ch <= 32 || ch === 62) break;
				p += 1;
			}
			const closeName = slideXml.slice(lt + 2, p);
			while (p < len && slideXml.charCodeAt(p) <= 32) p += 1;
			if (p >= len || slideXml.charCodeAt(p) !== 62 || tagStack.length === 0) return abort();
			if (tagStack.pop() !== closeName) return abort();
			while (nsFrames.length > 0 && nsFrames[nsFrames.length - 1]!.depth > tagStack.length) {
				nsFrames.pop();
			}
			pos = p + 1;
			continue;
		}

		if (lt + 1 >= len || !isNameStart(c1)) return abort();
		let p = lt + 1;
		let colon = -1;
		while (p < len) {
			const ch = slideXml.charCodeAt(p);
			if (ch <= 32 || ch === 62 || ch === 47) break;
			if (ch === 60) return abort();
			if (ch === 58) colon = p;
			p += 1;
		}
		const gt = findTagEnd(slideXml, p);
		if (gt < 0) return abort();
		const selfClosing = slideXml.charCodeAt(gt - 1) === 47;
		const attrEnd = selfClosing ? gt - 1 : gt;
		const rawTagName = slideXml.slice(lt + 1, p);
		const prefix = colon >= 0 ? slideXml.slice(lt + 1, colon) : "";
		const local = colon >= 0 ? slideXml.slice(colon + 1, p) : rawTagName;

		const parentScope = nsFrames.length > 0 ? nsFrames[nsFrames.length - 1]!.scope : rootScope;
		let curScope = parentScope;
		let hasNewXmlns = false;
		if (attrEnd > p && hasXmlnsSubstr(slideXml, p, attrEnd)) {
			const parsed = parseAttrsAndXmlns(slideXml, p, attrEnd, parentScope, true);
			if (!parsed) return abort();
			if (parsed.xmlnsDeclared) {
				curScope = parsed.nsScope;
				hasNewXmlns = true;
			}
		}

		if (mayHaveA14 && local === "m" && !selfClosing) {
			const nsUri = curScope[prefix] ?? "";
			if (nsUri === A14_NS || rawTagName === "a14:m") {
				const wrapper = parseMathSubtree(slideXml, lt, parentScope);
				if (!wrapper) return abort();

				let primaryEq: ExtractedOmmlEquation | null = null;
				if (collectEquations && !hasAltContent) {
					primaryEq = collectEquationsFromSubtree(wrapper, slideXml, equations);
				}

				if (!isOmmlSupportedByPptxRendererNode(wrapper)) {
					let latex = "";
					let display = false;
					if (primaryEq) {
						latex = primaryEq.latex;
						display = primaryEq.display;
					} else {
						const directPara = wrapper.children?.find((c) => c.local === "oMathPara");
						const directInline = directPara ? undefined : wrapper.children?.find((c) => c.local === "oMath");
						const target = directPara ?? directInline ?? wrapper;
						const conv = ommlToLatexResult(slideXml.slice(target.start, target.end));
						latex = conv.latex;
						display = directPara ? true : directInline ? false : conv.display;
					}
					if (latex) {
						const id = counter++;
						const marker = `${PPT_MATH_MARKER_PREFIX}${id}${PPT_MATH_MARKER_SUFFIX}`;
						placeholders.set(id, { id, marker, latex, display });
						const sourceRPr = findFirstDrawingMlRunPropsNode(wrapper);
						replacements.push({
							start: wrapper.start,
							end: wrapper.end,
							replacement: buildReplacementRunXml(slideXml, sourceRPr, marker, parentScope),
						});
					}
				}
				pos = wrapper.end;
				continue;
			}
		}

		if (collectEquations && !hasAltContent && !selfClosing && (local === "oMathPara" || local === "oMath")) {
			const mathNode = parseMathSubtree(slideXml, lt, parentScope);
			if (!mathNode) return abort();
			const xmlSnippet = slideXml.slice(mathNode.start, mathNode.end);
			const conv = ommlToLatexResult(xmlSnippet);
			if (conv.latex) {
				equations.push({ latex: conv.latex, display: local === "oMathPara", xmlSnippet });
			}
			pos = mathNode.end;
			continue;
		}

		if (!selfClosing) {
			tagStack.push(rawTagName);
			if (hasNewXmlns) nsFrames.push({ depth: tagStack.length, scope: curScope });
		}
		pos = gt + 1;
	}

	if (tagStack.length !== 0) return abort();

	const finalEquations = hasAltContent ? extractAllOmmlFromXml(slideXml) : equations;
	if (replacements.length === 0) {
		return { xml: slideXml, placeholders, changed: false, equations: finalEquations };
	}

	const chunks: string[] = [];
	let cursor = 0;
	for (let i = 0; i < replacements.length; i += 1) {
		const rep = replacements[i]!;
		if (rep.start > cursor) chunks.push(slideXml.slice(cursor, rep.start));
		chunks.push(rep.replacement);
		cursor = rep.end;
	}
	if (cursor < len) chunks.push(slideXml.slice(cursor));
	return { xml: chunks.join(""), placeholders, changed: true, equations: finalEquations };
}

export function patchUnsupportedPptxMathInSlideXml(
	slideXml: string
): { xml: string; placeholders: Map<number, PptMathPlaceholder>; changed: boolean } {
	const res = scanAndPatchPptxMath(slideXml, false);
	return { xml: res.xml, placeholders: res.placeholders, changed: res.changed };
}

function isDrawingMlParagraph(prefix: string, scope: Readonly<Record<string, string>>): boolean {
	const nsUri = scope[prefix];
	if (nsUri !== undefined) {
		return DRAWINGML_NS_SET.has(nsUri) || (!PRESENTATIONML_NS_SET.has(nsUri) && nsUri === "");
	}
	return prefix !== "p";
}

function extractSlideTextAndTitle(slideXml: string): { title: string; bodyText: string; firstLine: string } {
	const len = slideXml.length;
	let pos = 0;
	let depth = 0;
	let title = "";
	const paragraphs: string[] = [];
	const spStack: Array<{ depth: number; isTitle: boolean; text: string }> = [];
	const nsFrames: Array<{ depth: number; scope: Record<string, string> }> = [
		{ depth: 0, scope: Object.create(null) as Record<string, string> },
	];
	let pElemDepth = 0;
	let curP = "";
	let tDepth = 0;

	while (pos < len) {
		const lt = slideXml.indexOf("<", pos);
		if (lt < 0) break;
		if (lt > pos && tDepth > 0) {
			const txt = decodeXmlEntities(slideXml.slice(pos, lt));
			if (pElemDepth > 0) curP += txt;
			if (!title && spStack.length > 0) spStack[spStack.length - 1]!.text += txt;
		}
		const c1 = slideXml.charCodeAt(lt + 1);
		if (c1 === 33 && slideXml.startsWith("<![CDATA[", lt)) {
			const end = slideXml.indexOf("]]>", lt + 9);
			if (end < 0) break;
			if (tDepth > 0) {
				const txt = slideXml.slice(lt + 9, end);
				if (pElemDepth > 0) curP += txt;
				if (!title && spStack.length > 0) spStack[spStack.length - 1]!.text += txt;
			}
			pos = end + 3;
			continue;
		}
		const special = skipSpecialXmlToken(slideXml, lt);
		if (special === -1) break;
		if (special >= 0) { pos = special; continue; }

		if (c1 === 47) {
			let p = lt + 2;
			let colon = -1;
			while (p < len) {
				const ch = slideXml.charCodeAt(p);
				if (ch <= 32 || ch === 62) break;
				if (ch === 58) colon = p;
				p += 1;
			}
			const local = colon >= 0 ? slideXml.slice(colon + 1, p) : slideXml.slice(lt + 2, p);
			const gt = slideXml.indexOf(">", p);
			if (gt < 0) break;

			if (local === "t" && tDepth > 0) tDepth -= 1;
			if (pElemDepth > 0 && depth === pElemDepth) {
				const trimmed = curP.trim();
				if (trimmed) paragraphs.push(trimmed);
				curP = "";
				pElemDepth = 0;
			}
			if (spStack.length > 0 && spStack[spStack.length - 1]!.depth === depth) {
				const sp = spStack.pop()!;
				if (!title && sp.isTitle) {
					const clean = sp.text.replace(/\s+/g, " ").trim();
					if (clean) title = clean;
				}
			}
			if (nsFrames.length > 1 && nsFrames[nsFrames.length - 1]!.depth === depth) {
				nsFrames.pop();
			}
			depth = Math.max(0, depth - 1);
			pos = gt + 1;
			continue;
		}

		let p = lt + 1;
		let colon = -1;
		while (p < len) {
			const ch = slideXml.charCodeAt(p);
			if (ch <= 32 || ch === 62 || ch === 47) break;
			if (ch === 58) colon = p;
			p += 1;
		}
		const gt = findTagEnd(slideXml, p);
		if (gt < 0) break;
		const selfClosing = slideXml.charCodeAt(gt - 1) === 47;
		const attrEnd = selfClosing ? gt - 1 : gt;
		const prefix = colon >= 0 ? slideXml.slice(lt + 1, colon) : "";
		const local = colon >= 0 ? slideXml.slice(colon + 1, p) : slideXml.slice(lt + 1, p);
		const elemDepth = depth + 1;

		let curScope = nsFrames[nsFrames.length - 1]!.scope;
		let hasNewXmlns = false;
		if (hasXmlnsSubstr(slideXml, p, attrEnd)) {
			const parsed = parseAttrsAndXmlns(slideXml, p, attrEnd, curScope, true);
			if (parsed?.xmlnsDeclared) {
				curScope = parsed.nsScope;
				hasNewXmlns = true;
			}
		}

		if (local === "sp" && !selfClosing) {
			spStack.push({ depth: elemDepth, isTitle: false, text: "" });
		} else if (local === "ph" && spStack.length > 0 && !title) {
			const phType = getTagAttrLocal(slideXml, p, attrEnd, "type") ?? "";
			if (/^(?:title|ctrtitle)$/i.test(phType)) spStack[spStack.length - 1]!.isTitle = true;
		} else if (local === "p" && isDrawingMlParagraph(prefix, curScope) && !selfClosing && pElemDepth === 0) {
			pElemDepth = elemDepth;
			curP = "";
		} else if (local === "t" && !selfClosing) {
			tDepth += 1;
		} else if (local === "br" && pElemDepth > 0) {
			curP += "\n";
		} else if (local === "tab" && pElemDepth > 0) {
			curP += "\t";
		}

		if (!selfClosing) {
			depth = elemDepth;
			if (hasNewXmlns) nsFrames.push({ depth: elemDepth, scope: curScope });
		}
		pos = gt + 1;
	}

	return { title, bodyText: paragraphs.join("\n").trim(), firstLine: paragraphs[0] ?? "" };
}

function extractSpeakerNotesText(notesXml: string): string {
	if (!/<[a-z0-9_]*:?t\b/i.test(notesXml)) return "";
	const len = notesXml.length;
	let pos = 0;
	let depth = 0;
	const paragraphs: string[] = [];
	const spStack: Array<{ depth: number; skip: boolean; paragraphs: string[] }> = [];
	const nsFrames: Array<{ depth: number; scope: Record<string, string> }> = [
		{ depth: 0, scope: Object.create(null) as Record<string, string> },
	];
	let pElemDepth = 0;
	let rElemDepth = 0;
	let tDepth = 0;
	let line = "";

	while (pos < len) {
		const lt = notesXml.indexOf("<", pos);
		if (lt < 0) break;
		if (lt > pos && tDepth > 0) line += decodeXmlEntities(notesXml.slice(pos, lt));
		const c1 = notesXml.charCodeAt(lt + 1);
		if (c1 === 33 && notesXml.startsWith("<![CDATA[", lt)) {
			const end = notesXml.indexOf("]]>", lt + 9);
			if (end < 0) break;
			if (tDepth > 0) line += notesXml.slice(lt + 9, end);
			pos = end + 3;
			continue;
		}
		const special = skipSpecialXmlToken(notesXml, lt);
		if (special === -1) break;
		if (special >= 0) { pos = special; continue; }

		if (c1 === 47) {
			let p = lt + 2;
			let colon = -1;
			while (p < len) {
				const ch = notesXml.charCodeAt(p);
				if (ch <= 32 || ch === 62) break;
				if (ch === 58) colon = p;
				p += 1;
			}
			const local = colon >= 0 ? notesXml.slice(colon + 1, p) : notesXml.slice(lt + 2, p);
			const gt = notesXml.indexOf(">", p);
			if (gt < 0) break;

			if (local === "t" && tDepth > 0) tDepth -= 1;
			if (rElemDepth > 0 && depth === rElemDepth) rElemDepth = 0;
			if (pElemDepth > 0 && depth === pElemDepth) {
				const trimmed = line.trim();
				if (trimmed) {
					if (spStack.length > 0) spStack[spStack.length - 1]!.paragraphs.push(trimmed);
					else paragraphs.push(trimmed);
				}
				line = "";
				pElemDepth = 0;
			}
			if (spStack.length > 0 && spStack[spStack.length - 1]!.depth === depth) {
				const sp = spStack.pop()!;
				if (!sp.skip && sp.paragraphs.length > 0) {
					const target = spStack.length > 0 ? spStack[spStack.length - 1]!.paragraphs : paragraphs;
					target.push(...sp.paragraphs);
				}
			}
			if (nsFrames.length > 1 && nsFrames[nsFrames.length - 1]!.depth === depth) {
				nsFrames.pop();
			}
			depth = Math.max(0, depth - 1);
			pos = gt + 1;
			continue;
		}

		let p = lt + 1;
		let colon = -1;
		while (p < len) {
			const ch = notesXml.charCodeAt(p);
			if (ch <= 32 || ch === 62 || ch === 47) break;
			if (ch === 58) colon = p;
			p += 1;
		}
		const gt = findTagEnd(notesXml, p);
		if (gt < 0) break;
		const selfClosing = notesXml.charCodeAt(gt - 1) === 47;
		const attrEnd = selfClosing ? gt - 1 : gt;
		const prefix = colon >= 0 ? notesXml.slice(lt + 1, colon) : "";
		const local = colon >= 0 ? notesXml.slice(colon + 1, p) : notesXml.slice(lt + 1, p);
		const elemDepth = depth + 1;

		let curScope = nsFrames[nsFrames.length - 1]!.scope;
		let hasNewXmlns = false;
		if (hasXmlnsSubstr(notesXml, p, attrEnd)) {
			const parsed = parseAttrsAndXmlns(notesXml, p, attrEnd, curScope, true);
			if (parsed?.xmlnsDeclared) {
				curScope = parsed.nsScope;
				hasNewXmlns = true;
			}
		}

		if (local === "sp" && !selfClosing) {
			spStack.push({ depth: elemDepth, skip: false, paragraphs: [] });
		} else if (local === "ph" && spStack.length > 0) {
			const pt = (getTagAttrLocal(notesXml, p, attrEnd, "type") ?? "").toLowerCase();
			if (pt === "sldnum" || pt === "hdr" || pt === "ftr") spStack[spStack.length - 1]!.skip = true;
		} else if (local === "p" && isDrawingMlParagraph(prefix, curScope) && !selfClosing && pElemDepth === 0) {
			pElemDepth = elemDepth;
			line = "";
		} else if (pElemDepth > 0 && elemDepth === pElemDepth + 1) {
			if (local === "r" && !selfClosing) rElemDepth = elemDepth;
			else if (local === "br") line += "\n";
			else if (local === "tab") line += "\t";
		} else if (rElemDepth > 0 && local === "t" && !selfClosing) {
			tDepth += 1;
		}

		if (!selfClosing) {
			depth = elemDepth;
			if (hasNewXmlns) nsFrames.push({ depth: elemDepth, scope: curScope });
		}
		pos = gt + 1;
	}
	return paragraphs.join("\n").trim();
}

function findNotesPathForSlide(
	actualRelsPath: string,
	relsXml: string,
	lowerToPath: ReadonlyMap<string, string>
): string | null {
	if (!/notesslide/i.test(relsXml)) return null;
	const len = relsXml.length;
	let pos = 0;
	while (pos < len) {
		const lt = relsXml.indexOf("<", pos);
		if (lt < 0) break;
		const special = skipSpecialXmlToken(relsXml, lt);
		if (special === -1) break;
		if (special >= 0) { pos = special; continue; }
		if (relsXml.charCodeAt(lt + 1) === 47) {
			const gt = relsXml.indexOf(">", lt + 2);
			if (gt < 0) break;
			pos = gt + 1;
			continue;
		}
		let p = lt + 1;
		let colon = -1;
		while (p < len) {
			const ch = relsXml.charCodeAt(p);
			if (ch <= 32 || ch === 62 || ch === 47) break;
			if (ch === 58) colon = p;
			p += 1;
		}
		const gt = findTagEnd(relsXml, p);
		if (gt < 0) break;
		const local = colon >= 0 ? relsXml.slice(colon + 1, p) : relsXml.slice(lt + 1, p);
		if (local === "Relationship") {
			const attrEnd = relsXml.charCodeAt(gt - 1) === 47 ? gt - 1 : gt;
			const type = (getTagAttrLocal(relsXml, p, attrEnd, "Type") ?? "").toLowerCase();
			const target = getTagAttrLocal(relsXml, p, attrEnd, "Target") ?? "";
			if (target && (type.includes("notesslide") || /notesslides\/notesslide\d*\.xml$/i.test(target))) {
				const actual = lowerToPath.get(resolveOoxmlTargetPath(actualRelsPath, target).toLowerCase());
				if (actual) return actual;
			}
		}
		pos = gt + 1;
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

function setWithDecodedAlias<T>(map: Map<string, T>, path: string, value: T): void {
	map.set(path, value);
	const decoded = decodePathSegments(path);
	if (decoded !== path && !map.has(decoded)) {
		map.set(decoded, value);
	}
}

function getFileExtension(path: string): string {
	const slash = path.lastIndexOf("/");
	const name = slash >= 0 ? path.slice(slash + 1) : path;
	const dot = name.lastIndexOf(".");
	return dot >= 0 ? name.slice(dot + 1).toLowerCase() : "";
}

function replaceFileExt(path: string, ext: string): string {
	const dot = path.lastIndexOf(".");
	return dot > path.lastIndexOf("/") ? `${path.slice(0, dot)}.${ext}` : `${path}.${ext}`;
}

type LazyMediaExt = "tif" | "tiff" | "emf" | "emz" | "wmz" | "dib" | "bmp";

interface LazyMediaEntry {
	path: string;
	ext: LazyMediaExt;
	data: Uint8Array;
}

function isLazyTranscodeMedia(ext: string, bytes: Uint8Array): ext is LazyMediaExt {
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

export const decryptPptBytesIfNeeded = (rawBytes: Uint8Array, options: PptLoadOptions): Promise<Uint8Array> =>
	decryptOfficeBytesIfNeeded(rawBytes, options);

export async function loadPptxDeck(input: ArrayBuffer | Uint8Array, options: PptLoadOptions): Promise<LoadedPptDeck> {
	const decryptedBytes = await decryptPptBytesIfNeeded(toUint8Array(input), options);
	const preprocessed = await preprocessOoxmlPackage(decryptedBytes, {
		format: options.extension,
		resolveMce: true,
		mceOptions: { supportedNamespaces: PPTX_MCE_NS, supportedPrefixes: PPTX_MCE_PREFIXES },
		upgradeSvgBlips: true,
		transcodeUnsupportedMedia: true,
		skipTranscodeExtensions: LAZY_PPTX_MEDIA_EXTS,
		skipRepack: true,
	});

	const files = preprocessed.entries;
	const lowerToPath = preprocessed.lowerToPath;
	if (!files || !lowerToPath) {
		throw new CorruptedDocumentError("Failed to read preprocessed PowerPoint archive.", options.extension);
	}

	const lazyMediaResolver = new LazyTranscodingMediaResolver(lowerToPath.keys());

	const pptxFiles: PptxFiles = {
		contentTypes: "",
		presentation: "",
		presentationRels: "",
		slides: new Map(),
		slideRels: new Map(),
		slideLayouts: new Map(),
		slideLayoutRels: new Map(),
		slideMasters: new Map(),
		slideMasterRels: new Map(),
		themes: new Map(),
		themeOverrides: new Map(),
		media: new Map(),
		fonts: new Map(),
		charts: new Map(),
		chartRels: new Map(),
		chartStyles: new Map(),
		chartColors: new Map(),
		diagramDrawings: new Map(),
	};

	const equationsBySlide = new Map<string, ExtractedOmmlEquation[]>();
	const placeholdersBySlide = new Map<string, Map<number, PptMathPlaceholder>>();
	const notesBySlide = new Map<string, string>();
	const metaBySlide = new Map<string, { title: string; bodyText: string; firstLine: string }>();

	const getSlideRelsXml = (relsPath: string): string | null => {
		const cached = pptxFiles.slideRels.get(relsPath);
		if (cached !== undefined) return cached;
		const bytes = files.get(relsPath);
		if (!bytes) return null;
		const text = utf8Decoder.decode(bytes);
		setWithDecodedAlias(pptxFiles.slideRels, relsPath, text);
		return text;
	};

	for (const [path, bytes] of files) {
		if (path === "[Content_Types].xml") {
			pptxFiles.contentTypes = utf8Decoder.decode(bytes);
		} else if (path === "ppt/presentation.xml") {
			pptxFiles.presentation = utf8Decoder.decode(bytes);
		} else if (path === "ppt/_rels/presentation.xml.rels") {
			pptxFiles.presentationRels = utf8Decoder.decode(bytes);
		} else if (path === "ppt/tableStyles.xml") {
			pptxFiles.tableStyles = utf8Decoder.decode(bytes);
		} else if (path.toLowerCase().startsWith("ppt/media/")) {
			const ext = getFileExtension(path);
			if (isLazyTranscodeMedia(ext, bytes)) {
				lazyMediaResolver.register(path, ext, bytes);
			} else {
				setWithDecodedAlias(pptxFiles.media, path, bytes);
			}
		} else if (PPTX_FONTS_RE.test(path)) {
			setWithDecodedAlias(pptxFiles.fonts!, path, bytes);
		} else if (PPTX_SLIDE_RELS_RE.test(path)) {
			if (!pptxFiles.slideRels.has(path)) {
				setWithDecodedAlias(pptxFiles.slideRels, path, utf8Decoder.decode(bytes));
			}
		} else if (PPTX_SLIDES_RE.test(path)) {
			const slideXml = utf8Decoder.decode(bytes);
			const lowerPath = path.toLowerCase();
			metaBySlide.set(lowerPath, extractSlideTextAndTitle(slideXml));
			let finalSlideXml = slideXml;
			if (slideXml.includes("oMath")) {
				const mathRes = scanAndPatchPptxMath(slideXml, true);
				equationsBySlide.set(lowerPath, mathRes.equations);
				if (mathRes.changed) {
					finalSlideXml = mathRes.xml;
					placeholdersBySlide.set(lowerPath, mathRes.placeholders);
				}
			}
			setWithDecodedAlias(pptxFiles.slides, path, finalSlideXml);

			const actualRelsPath = lowerToPath.get(getCompanionRelsPath(path).toLowerCase());
			const relsXml = actualRelsPath ? getSlideRelsXml(actualRelsPath) : null;
			const notesPath = actualRelsPath && relsXml ? findNotesPathForSlide(actualRelsPath, relsXml, lowerToPath) : null;
			const notesBytes = notesPath ? files.get(notesPath) : undefined;
			if (notesBytes) notesBySlide.set(lowerPath, extractSpeakerNotesText(utf8Decoder.decode(notesBytes)));
		} else if (PPTX_LAYOUT_RELS_RE.test(path)) {
			setWithDecodedAlias(pptxFiles.slideLayoutRels, path, utf8Decoder.decode(bytes));
		} else if (PPTX_LAYOUTS_RE.test(path)) {
			setWithDecodedAlias(pptxFiles.slideLayouts, path, utf8Decoder.decode(bytes));
		} else if (PPTX_MASTER_RELS_RE.test(path)) {
			setWithDecodedAlias(pptxFiles.slideMasterRels, path, utf8Decoder.decode(bytes));
		} else if (PPTX_MASTERS_RE.test(path)) {
			setWithDecodedAlias(pptxFiles.slideMasters, path, utf8Decoder.decode(bytes));
		} else if (PPTX_THEMES_RE.test(path)) {
			setWithDecodedAlias(pptxFiles.themes, path, utf8Decoder.decode(bytes));
		} else if (PPTX_THEME_OVERRIDES_RE.test(path)) {
			setWithDecodedAlias(pptxFiles.themeOverrides!, path, utf8Decoder.decode(bytes));
		} else if (PPTX_CHART_RELS_RE.test(path)) {
			setWithDecodedAlias(pptxFiles.chartRels!, path, utf8Decoder.decode(bytes));
		} else if (PPTX_CHARTS_RE.test(path)) {
			setWithDecodedAlias(pptxFiles.charts, path, utf8Decoder.decode(bytes));
		} else if (PPTX_CHART_STYLES_RE.test(path)) {
			setWithDecodedAlias(pptxFiles.chartStyles, path, utf8Decoder.decode(bytes));
		} else if (PPTX_CHART_COLORS_RE.test(path)) {
			setWithDecodedAlias(pptxFiles.chartColors, path, utf8Decoder.decode(bytes));
		} else if (PPTX_DIAGRAMS_RE.test(path)) {
			setWithDecodedAlias(pptxFiles.diagramDrawings, path, utf8Decoder.decode(bytes));
		}
	}

	if (lazyMediaResolver.totalCount > 0) {
		pptxFiles.mediaResolver = lazyMediaResolver;
	}

	const embeddedExtraFontFaces = extractEmbeddedExtraFontFaces(
		pptxFiles.presentation,
		pptxFiles.presentationRels,
		files,
		lowerToPath
	);

	let presentation: PresentationData;
	try {
		presentation = buildPresentation(pptxFiles, { lazySlides: true });
	} catch (error) {
		throw new CorruptedDocumentError("Failed to parse PowerPoint presentation.", options.extension, error);
	}

	const slides: PptSlideModel[] = presentation.slides.map((slideData, idx) => {
		const slideNumber = idx + 1;
		const key = normalizeZipPath(slideData.slidePath).toLowerCase();
		const meta = metaBySlide.get(key);
		return {
			index: idx,
			slideNumber,
			title: meta?.title || meta?.firstLine.slice(0, 80) || `Slide ${slideNumber}`,
			bodyText: meta?.bodyText ?? "",
			speakerNotes: notesBySlide.get(key) ?? "",
			equations: equationsBySlide.get(key) ?? [],
			mathPlaceholders: placeholdersBySlide.get(key) ?? new Map<number, PptMathPlaceholder>(),
		};
	});

	const mediaUrlCache = new Map<string, string>();
	const activeHandles = new Set<SlideHandle>();
	const safeDispose = (h: SlideHandle): void => { try { h.dispose(); } catch { /* ignore */ } };

	return {
		kind: "pptx",
		width: presentation.width || 960,
		height: presentation.height || 540,
		slides,
		sanitizationReport: preprocessed.sanitizationReport,
		mediaResolver: lazyMediaResolver,
		embeddedFontFaces: embeddedExtraFontFaces,
		renderSlideElement: (slideIndex, doc, onNavigateSlide) => {
			const slideData = presentation.slides[slideIndex];
			if (!slideData) {
				const empty = doc.createElement("div");
				empty.className = "ne-ppt-empty-slide";
				empty.textContent = "Slide not found.";
				return { element: empty, ready: Promise.resolve(), dispose: () => {} };
			}
			let disposed = false;
			const handle = renderSlide(presentation, slideData, {
				externalMedia: "block",
				mediaUrlCache,
				embeddedFontLimits: PPTX_EMBEDDED_FONT_LIMITS,
				...(embeddedExtraFontFaces.length > 0 ? { fontFaces: embeddedExtraFontFaces } : {}),
				onNavigate: (target) => { if (typeof target.slideIndex === "number") onNavigateSlide?.(target.slideIndex); },
			});
			activeHandles.add(handle);
			sanitizeDomSvgsAndImages(handle.element, doc, { onlyIfSuspicious: true });
			const ready = handle.ready.then(() => {
				if (!disposed) {
					sanitizeDomSvgsAndImages(handle.element, doc, { onlyIfSuspicious: true });
				}
			});
			return {
				element: handle.element,
				ready,
				dispose: () => {
					disposed = true;
					activeHandles.delete(handle);
					safeDispose(handle);
				},
			};
		},
		disposeDeck: () => {
			for (const h of Array.from(activeHandles)) safeDispose(h);
			activeHandles.clear();
			lazyMediaResolver.clear();
			revokeBlobUrls(mediaUrlCache.values());
			mediaUrlCache.clear();
		},
	};
}
