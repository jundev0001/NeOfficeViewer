export const MCE_NAMESPACE = "http://schemas.openxmlformats.org/markup-compatibility/2006";

const XMLNS_NS = "http://www.w3.org/2000/xmlns/";
const ATTR_RE = /([A-Za-z_][\w.:-]*)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;

export const DEFAULT_MCE_PREFIX_NAMESPACE_MAP: Readonly<Record<string, string>> = {
	a14: "http://schemas.microsoft.com/office/drawing/2010/main",
	m: "http://schemas.openxmlformats.org/officeDocument/2006/math",
	w14: "http://schemas.microsoft.com/office/word/2010/wordml",
	w15: "http://schemas.microsoft.com/office/word/2012/wordml",
	wps: "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
	wpg: "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
	wpc: "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas",
	wpi: "http://schemas.microsoft.com/office/word/2010/wordprocessingInk",
	p14: "http://schemas.microsoft.com/office/powerpoint/2010/main",
	p15: "http://schemas.microsoft.com/office/powerpoint/2012/main",
	asvg: "http://schemas.microsoft.com/office/drawing/2016/SVG/main",
	c14: "http://schemas.microsoft.com/office/drawing/2007/8/2/chart",
	c15: "http://schemas.microsoft.com/office/drawing/2012/chart",
	a: "http://schemas.openxmlformats.org/drawingml/2006/main",
	c: "http://schemas.openxmlformats.org/drawingml/2006/chart",
	pic: "http://schemas.openxmlformats.org/drawingml/2006/picture",
	p: "http://schemas.openxmlformats.org/presentationml/2006/main",
	r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
	w: "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
	wp: "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
	x: "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
};

export const DEFAULT_SUPPORTED_MCE_PREFIXES: readonly string[] = Object.keys(DEFAULT_MCE_PREFIX_NAMESPACE_MAP);
export const DEFAULT_SUPPORTED_MCE_NAMESPACES: readonly string[] = Object.values(DEFAULT_MCE_PREFIX_NAMESPACE_MAP);

export interface MceResolverOptions {
	supportedNamespaces?: Iterable<string>;
	supportedPrefixes?: Iterable<string>;
	additionalNamespaces?: Iterable<string>;
	additionalPrefixes?: Iterable<string>;
}

export interface MceResolveXmlResult { xml: string; resolvedCount: number; }

interface MceConfig { namespaces: Set<string>; prefixes: Set<string>; explicitPrefixes: Set<string>; }
interface NsFrame { depth: number; decls: Map<string, string>; }
interface BranchSlice { decls: Map<string, string> | null; innerStart: number; innerEnd: number; }
interface TagToken { lt: number; gt: number; isClose: boolean; selfClose: boolean; }

const DEFAULT_CONFIG: MceConfig = {
	namespaces: new Set(DEFAULT_SUPPORTED_MCE_NAMESPACES),
	prefixes: new Set(DEFAULT_SUPPORTED_MCE_PREFIXES),
	explicitPrefixes: new Set(),
};

function normalizeOptions(options?: MceResolverOptions): MceConfig {
	if (!options) return DEFAULT_CONFIG;
	const namespaces = new Set(options.supportedNamespaces ?? DEFAULT_SUPPORTED_MCE_NAMESPACES);
	const prefixes = new Set(options.supportedPrefixes ?? DEFAULT_SUPPORTED_MCE_PREFIXES);
	const explicitPrefixes = new Set<string>();
	for (const p of options.supportedPrefixes ?? []) {
		explicitPrefixes.add(p);
		const known = DEFAULT_MCE_PREFIX_NAMESPACE_MAP[p];
		if (known && !options.supportedNamespaces) namespaces.add(known);
	}
	for (const ns of options.additionalNamespaces ?? []) namespaces.add(ns);
	for (const p of options.additionalPrefixes ?? []) {
		prefixes.add(p);
		explicitPrefixes.add(p);
		const known = DEFAULT_MCE_PREFIX_NAMESPACE_MAP[p];
		if (known) namespaces.add(known);
	}
	return { namespaces, prefixes, explicitPrefixes };
}

function isRequiresSupported(req: string, lookupUri: (p: string) => string | null, cfg: MceConfig): boolean {
	const trimmed = req.trim();
	if (!trimmed) return false;
	for (const p of trimmed.split(/\s+/)) {
		if (!p) continue;
		const uri = lookupUri(p);
		if (uri !== null && uri.length > 0) {
			if (!cfg.namespaces.has(uri) && !cfg.explicitPrefixes.has(p)) return false;
		} else if (!cfg.prefixes.has(p)) {
			return false;
		}
	}
	return true;
}

// --- DOM in-place resolver ---

const isMceEl = (el: Element, local: string): boolean =>
	el.localName === local && (el.namespaceURI === MCE_NAMESPACE || (el.namespaceURI === null && el.tagName === `mc:${local}`));

function domPrefixUri(el: Element, prefix: string): string | null {
	const attr = `xmlns:${prefix}`;
	for (let cur: Element | null = el; cur; cur = cur.parentElement) {
		const val = cur.getAttribute(attr);
		if (val !== null) return val;
	}
	return typeof el.lookupNamespaceURI === "function" ? el.lookupNamespaceURI(prefix) : null;
}

/** Resolves all `mc:AlternateContent` elements inside an XML `Document` in-place (inside-out). */
export function resolveMceDocument(doc: Document, options?: MceResolverOptions): number {
	const cfg = normalizeOptions(options);
	const targets: Element[] = [];
	const all = doc.getElementsByTagName("*");
	for (let i = 0; i < all.length; i++) if (all[i] && isMceEl(all[i]!, "AlternateContent")) targets.push(all[i]!);
	const depthOf = (n: Node): number => { let d = 0; for (let c = n.parentNode; c; c = c.parentNode) d++; return d; };
	targets.sort((a, b) => depthOf(b) - depthOf(a));

	let count = 0;
	for (const ac of targets) {
		const parent = ac.parentNode;
		if (!parent) continue;
		let chosen: Element | null = null;
		let fb: Element | null = null;
		for (let c = ac.firstElementChild; c; c = c.nextElementSibling) {
			if (isMceEl(c, "Choice")) {
				if (isRequiresSupported(c.getAttribute("Requires") ?? "", (p) => domPrefixUri(c, p), cfg)) { chosen = c; break; }
			} else if (isMceEl(c, "Fallback") && !fb) fb = c;
		}
		chosen ??= fb;
		if (!chosen) { parent.removeChild(ac); count++; continue; }

		const decls = new Map<string, string>();
		for (const el of [ac, chosen]) {
			for (let i = 0; i < el.attributes.length; i++) {
				const a = el.attributes[i];
				if (a && (a.name === "xmlns" || a.name.startsWith("xmlns:") || a.namespaceURI === XMLNS_NS)) decls.set(a.name, a.value);
			}
		}
		const promoted: Node[] = [];
		while (chosen.firstChild) {
			const node = chosen.firstChild;
			chosen.removeChild(node);
			if (node.nodeType === 1) {
				const elem = node as Element;
				for (const [k, u] of decls) if (!elem.hasAttribute(k)) elem.setAttributeNS(XMLNS_NS, k, u);
			}
			promoted.push(node);
		}
		if (parent === doc) {
			const firstEl = promoted.find((n): n is Element => n.nodeType === 1);
			if (firstEl) { doc.replaceChild(firstEl, ac); count++; }
		} else {
			const frag = doc.createDocumentFragment();
			for (const n of promoted) frag.appendChild(n);
			parent.replaceChild(frag, ac);
			count++;
		}
	}
	return count;
}

// --- Zero-DOM streaming string resolver ---

function findTagEnd(xml: string, start: number, end: number): number {
	let q = 0;
	for (let i = start; i < end; i++) {
		const c = xml.charCodeAt(i);
		if (q) { if (c === q) q = 0; } else if (c === 34 || c === 39) q = c; else if (c === 62) return i;
	}
	return -1;
}

function nextTag(xml: string, from: number, end: number): TagToken | null | "malformed" {
	for (let pos = from; pos < end; ) {
		const lt = xml.indexOf("<", pos);
		if (lt < 0 || lt >= end) return null;
		const c1 = xml.charCodeAt(lt + 1);
		if (c1 === 63 || c1 === 33) {
			const delim = c1 === 63 ? "?>" : xml.startsWith("<!--", lt) ? "-->" : xml.startsWith("<![CDATA[", lt) ? "]]>" : "";
			const skip = c1 === 63 ? 2 : delim === "-->" ? 4 : delim === "]]>" ? 9 : 0;
			if (delim) {
				const idx = xml.indexOf(delim, lt + skip);
				if (idx < 0 || idx + delim.length > end) return "malformed";
				pos = idx + delim.length;
			} else {
				const gt = findTagEnd(xml, lt + 2, end);
				if (gt < 0) return "malformed";
				pos = gt + 1;
			}
			continue;
		}
		const gt = findTagEnd(xml, lt + 1, end);
		if (gt < 0) return "malformed";
		return { lt, gt, isClose: c1 === 47, selfClose: c1 !== 47 && xml.charCodeAt(gt - 1) === 47 };
	}
	return null;
}

function splitTagHead(xml: string, tok: TagToken): { qname: string; attrs: string } {
	const attrEnd = tok.selfClose ? tok.gt - 1 : tok.gt;
	let i = tok.lt + 1;
	while (i < attrEnd && xml.charCodeAt(i) > 32 && xml.charCodeAt(i) !== 47 && xml.charCodeAt(i) !== 62) i++;
	return { qname: xml.slice(tok.lt + 1, i), attrs: xml.slice(i, attrEnd) };
}

const XML_NAMED_ENT: Readonly<Record<string, string>> = Object.assign(Object.create(null) as Record<string, string>, {
	lt: "<", gt: ">", amp: "&", quot: '"', apos: "'",
});

const decodeEnt = (s: string): string =>
	s.includes("&")
		? s.replace(/&(#x[0-9a-fA-F]+|#\d+|[a-zA-Z]+);/g, (full, e: string) => {
			if (e.charCodeAt(0) === 35) {
				const cp = e.charCodeAt(1) === 120 || e.charCodeAt(1) === 88 ? Number.parseInt(e.slice(2), 16) : Number.parseInt(e.slice(1), 10);
				return Number.isFinite(cp) && cp >= 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : full;
			}
			return XML_NAMED_ENT[e] ?? full;
		})
		: s;

function extractXmlns(attrs: string): Map<string, string> | null {
	if (!attrs.includes("xmlns")) return null;
	const decls = new Map<string, string>();
	ATTR_RE.lastIndex = 0;
	for (let m: RegExpExecArray | null; (m = ATTR_RE.exec(attrs)) !== null; ) {
		const name = m[1] ?? "";
		if (name === "xmlns" || name.startsWith("xmlns:")) decls.set(name, decodeEnt(m[2] ?? m[3] ?? ""));
	}
	return decls.size > 0 ? decls : null;
}

function lookupNs(stack: readonly NsFrame[], prefix: string): string | null {
	const key = prefix ? `xmlns:${prefix}` : "xmlns";
	for (let i = stack.length - 1; i >= 0; i--) {
		const val = stack[i]?.decls.get(key);
		if (val !== undefined) return val;
	}
	return null;
}

function extractRequiresAttr(attrs: string): string {
	if (!attrs.includes("Requires")) return "";
	ATTR_RE.lastIndex = 0;
	for (let m: RegExpExecArray | null; (m = ATTR_RE.exec(attrs)) !== null; ) {
		if (m[1] === "Requires") return decodeEnt(m[2] ?? m[3] ?? "");
	}
	return "";
}

function isMceQName(qname: string, expected: string, stack: readonly NsFrame[]): boolean {
	if (!qname.endsWith(expected)) return false;
	const colon = qname.indexOf(":");
	if ((colon >= 0 ? qname.slice(colon + 1) : qname) !== expected) return false;
	const ns = lookupNs(stack, colon >= 0 ? qname.slice(0, colon) : "");
	return ns === MCE_NAMESPACE || (ns === null && qname === `mc:${expected}`);
}

function injectXmlns(fragment: string, decls: ReadonlyMap<string, string>): string {
	if (decls.size === 0 || !fragment.includes("<")) return fragment;
	const out: string[] = [];
	let last = 0, pos = 0, depth = 0;
	while (pos < fragment.length) {
		const tok = nextTag(fragment, pos, fragment.length);
		if (!tok) break;
		if (tok === "malformed") return fragment;
		if (tok.isClose) { depth = Math.max(0, depth - 1); pos = tok.gt + 1; continue; }
		if (depth === 0) {
			const existing = extractXmlns(splitTagHead(fragment, tok).attrs);
			let add = "";
			for (const [k, u] of decls) if (!existing?.has(k)) add += ` ${k}="${u.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;")}"`;
			if (add) { const ins = tok.selfClose ? tok.gt - 1 : tok.gt; out.push(fragment.slice(last, ins), add); last = ins; }
		}
		if (!tok.selfClose) depth++;
		pos = tok.gt + 1;
	}
	return last === 0 ? fragment : `${out.join("")}${fragment.slice(last)}`;
}

function scanAcBlock(
	xml: string, innerStart: number, end: number, tagDepth: number, nsStack: NsFrame[], cfg: MceConfig
): { chosen: BranchSlice | null; acEnd: number } | null {
	let selected: BranchSlice | null = null, fallback: BranchSlice | null = null, relDepth = 0;
	let active: { kind: "choice" | "fallback"; ok: boolean; decls: Map<string, string> | null; start: number } | null = null;
	for (let cur = innerStart; cur < end; ) {
		const tok = nextTag(xml, cur, end);
		if (!tok || tok === "malformed") return null;
		if (tok.isClose) {
			if (relDepth === 0) return { chosen: selected ?? fallback, acEnd: tok.gt + 1 };
			if (relDepth === 1 && active) {
				const slice: BranchSlice = { decls: active.decls, innerStart: active.start, innerEnd: tok.lt };
				if (active.kind === "choice" && active.ok && !selected) selected = slice;
				else if (active.kind === "fallback" && !fallback) fallback = slice;
				active = null;
			}
			relDepth--; cur = tok.gt + 1; continue;
		}
		if (relDepth === 0) {
			const { qname, attrs } = splitTagHead(xml, tok);
			const decls = extractXmlns(attrs);
			if (decls) nsStack.push({ depth: tagDepth + 1, decls });
			const isChoice = isMceQName(qname, "Choice", nsStack);
			const isFallback = !isChoice && isMceQName(qname, "Fallback", nsStack);
			const reqVal = isChoice && !selected ? extractRequiresAttr(attrs) : "";
			const ok = isChoice && !selected && isRequiresSupported(reqVal, (p) => lookupNs(nsStack, p), cfg);
			if (decls) nsStack.pop();
			if (tok.selfClose) {
				const empty: BranchSlice = { decls, innerStart: tok.gt + 1, innerEnd: tok.gt + 1 };
				if (isChoice && ok && !selected) selected = empty;
				else if (isFallback && !fallback) fallback = empty;
			} else {
				active = isChoice ? { kind: "choice", ok, decls, start: tok.gt + 1 } : isFallback ? { kind: "fallback", ok: true, decls, start: tok.gt + 1 } : null;
				relDepth = 1;
			}
		} else if (!tok.selfClose) relDepth++;
		cur = tok.gt + 1;
	}
	return null;
}

function resolveSlice(xml: string, start: number, end: number, nsStack: NsFrame[], cfg: MceConfig): MceResolveXmlResult | null {
	const stackBase = nsStack.length, out: string[] = [];
	let last = start, pos = start, depth = 0, count = 0;
	const popTo = (d: number): void => { while (nsStack.length > stackBase && (nsStack[nsStack.length - 1]?.depth ?? -1) >= d) nsStack.pop(); };

	while (pos < end) {
		const tok = nextTag(xml, pos, end);
		if (!tok) break;
		if (tok === "malformed") return null;
		if (tok.isClose) { popTo(depth); depth = Math.max(0, depth - 1); pos = tok.gt + 1; continue; }

		const { qname, attrs } = splitTagHead(xml, tok);
		const tagDecls = extractXmlns(attrs), tagDepth = depth + 1;
		if (tagDecls) nsStack.push({ depth: tagDepth, decls: tagDecls });

		if (isMceQName(qname, "AlternateContent", nsStack)) {
			if (tok.selfClose) {
				if (tagDecls) nsStack.pop();
				out.push(xml.slice(last, tok.lt)); last = tok.gt + 1; pos = tok.gt + 1; count++; continue;
			}
			const scanned = scanAcBlock(xml, tok.gt + 1, end, tagDepth, nsStack, cfg);
			if (!scanned) return null;
			let replacement = "";
			if (scanned.chosen) {
				const { decls: cDecls, innerStart, innerEnd } = scanned.chosen;
				if (cDecls) nsStack.push({ depth: tagDepth + 1, decls: cDecls });
				const inner = resolveSlice(xml, innerStart, innerEnd, nsStack, cfg);
				if (cDecls) nsStack.pop();
				if (!inner) return null;
				count += inner.resolvedCount;
				const merged = new Map<string, string>();
				if (tagDecls) for (const [k, v] of tagDecls) merged.set(k, v);
				if (cDecls) for (const [k, v] of cDecls) merged.set(k, v);
				replacement = injectXmlns(inner.xml, merged);
			}
			if (tagDecls) nsStack.pop();
			out.push(xml.slice(last, tok.lt), replacement);
			last = scanned.acEnd; pos = scanned.acEnd; count++; continue;
		}
		if (tok.selfClose) { if (tagDecls) nsStack.pop(); } else depth = tagDepth;
		pos = tok.gt + 1;
	}
	popTo(0);
	return count === 0 ? { xml: xml.slice(start, end), resolvedCount: 0 } : { xml: `${out.join("")}${xml.slice(last, end)}`, resolvedCount: count };
}

/** Resolves `mc:AlternateContent` blocks in an XML string and returns resolved XML and count. */
export function resolveMceXmlWithStats(xml: string, options?: MceResolverOptions): MceResolveXmlResult {
	if (!xml.includes("AlternateContent")) return { xml, resolvedCount: 0 };
	return resolveSlice(xml, 0, xml.length, [], normalizeOptions(options)) ?? { xml, resolvedCount: 0 };
}

/** Resolves ISO/IEC 29500-3 `mc:AlternateContent` elements in an XML string. */
export function resolveMceXml(xml: string, options?: MceResolverOptions): string {
	return resolveMceXmlWithStats(xml, options).xml;
}
