import {
	endsWithLatexCommand,
	escapeLatexTextMode,
	isAlnumCode,
	isLetterCode,
	LIMIT_BASE_COMMANDS,
	normalizeMathTextToLatex,
	STANDARD_MATH_FUNCTIONS,
	tidyLatexWhitespace,
	wrapScriptBase,
} from "./latex-utils";

export interface OmmlConversionResult { latex: string; display: boolean; }
export interface ExtractedOmmlEquation { latex: string; display: boolean; xmlSnippet: string; }

interface XNode {
	name: string;
	ns: string;
	attrs: Record<string, string> | null;
	children: XNode[] | null;
	text: string;
	start: number;
	end: number;
}

const A14_NS = "http://schemas.microsoft.com/office/drawing/2010/main";
const MAX_OMML_DEPTH = 256;
const nullMap = <T>(entries: Record<string, T>): Readonly<Record<string, T>> =>
	Object.assign(Object.create(null) as Record<string, T>, entries);
const NARY_MAP: Readonly<Record<string, string>> = nullMap({
	"\u2211": "\\sum", "\u220F": "\\prod", "\u2210": "\\coprod", "\u222B": "\\int", "\u222C": "\\iint",
	"\u222D": "\\iiint", "\u222E": "\\oint", "\u222F": "\\oiint", "\u2230": "\\oiiint", "\u22C3": "\\bigcup",
	"\u22C2": "\\bigcap", "\u22C1": "\\bigvee", "\u22C0": "\\bigwedge", "\u2295": "\\bigoplus", "\u2A01": "\\bigoplus",
	"\u2297": "\\bigotimes", "\u2A02": "\\bigotimes", "\u2A00": "\\bigodot", "\u2A04": "\\biguplus", "\u2A06": "\\bigsqcup",
});
const DELIM_MAP: Readonly<Record<string, string>> = nullMap({
	"": ".", "(": "(", ")": ")", "[": "[", "]": "]", "{": "\\{", "}": "\\}", "/": "/", "\\": "\\backslash",
	"\u27E8": "\\langle", "\u2329": "\\langle", "\u3008": "\\langle", "\u27E9": "\\rangle", "\u232A": "\\rangle", "\u3009": "\\rangle",
	"|": "|", "\u2223": "|", "\u2016": "\\|", "\u2225": "\\|", "\u2308": "\\lceil", "\u2309": "\\rceil", "\u230A": "\\lfloor", "\u230B": "\\rfloor",
});
const MIDDLE_DELIMS = new Set("( ) [ ] \\{ \\} \\langle \\rangle | \\| \\lceil \\rceil \\lfloor \\rfloor / \\backslash".split(" "));
const MATRIX_ENV: Readonly<Record<string, string>> = nullMap({
	"(:)": "pmatrix", "[:]": "bmatrix", "{:}": "Bmatrix", "|:|": "vmatrix",
	"\u2223:\u2223": "vmatrix", "\u2016:\u2016": "Vmatrix", "\u2225:\u2225": "Vmatrix",
});
const ACCENT_MAP: Readonly<Record<string, string>> = nullMap({
	"\u0302": "\\hat", "^": "\\hat", "\u02C6": "\\hat", "\u0304": "\\bar", "\u00AF": "\\bar", "\u203E": "\\bar",
	"\u0305": "\\overline", "\u0303": "\\tilde", "~": "\\tilde", "\u02DC": "\\tilde", "\u0307": "\\dot", "\u02D9": "\\dot",
	"\u0308": "\\ddot", "\u00A8": "\\ddot", "\u20DB": "\\dddot", "\u20D7": "\\vec", "\u2192": "\\vec",
	"\u20D6": "\\overleftarrow", "\u2190": "\\overleftarrow", "\u20E1": "\\overleftrightarrow", "\u2194": "\\overleftrightarrow",
	"\u030C": "\\check", "\u02C7": "\\check", "\u0306": "\\breve", "\u02D8": "\\breve", "\u0301": "\\acute",
	"\u00B4": "\\acute", "\u0300": "\\grave", "`": "\\grave",
});
const GROUP_CHR: Readonly<Record<string, string>> = nullMap({ "\u23DE": "\\overbrace", "\u23DF": "\\underbrace", "\u2192": "\\overrightarrow", "\u2190": "\\overleftarrow" });
const SCR_STYLE: Readonly<Record<string, string>> = nullMap({ "double-struck": "\\mathbb", script: "\\mathcal", fraktur: "\\mathfrak", monospace: "\\mathtt", "sans-serif": "\\mathsf" });
const STY_STYLE: Readonly<Record<string, string>> = nullMap({ b: "\\mathbf", bi: "\\boldsymbol" });
const STYLED_LATEX_CMDS = new Set("\\mathbb \\mathcal \\mathfrak \\mathbf \\mathsf \\mathtt \\boldsymbol \\mathrm \\text".split(" "));
const PROP_TAGS = new Set("oMathParaPr fPr radPr sSupPr sSubPr sSubSupPr sPrePr naryPr dPr mPr mrPr eqArrPr accPr barPr groupChrPr limLowPr limUppPr funcPr boxPr borderBoxPr phantPr rPr ctrlPr argPr pPr".split(" "));
const XML_ENT: Readonly<Record<string, string>> = nullMap({ lt: "<", gt: ">", amp: "&", quot: '"', apos: "'" });

function decodeXml(raw: string): string {
	if (raw.indexOf("&") < 0) return raw;
	return raw.replace(/&(#x[0-9a-fA-F]+|#\d+|[a-zA-Z]+);/g, (full, e: string) => {
		if (e.charCodeAt(0) === 35) {
			const cp = e.charCodeAt(1) === 120 || e.charCodeAt(1) === 88 ? Number.parseInt(e.slice(2), 16) : Number.parseInt(e.slice(1), 10);
			return Number.isFinite(cp) && cp >= 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : full;
		}
		return XML_ENT[e] ?? full;
	});
}

const isNameStart = (c: number): boolean => (c >= 65 && c <= 90) || (c >= 97 && c <= 122) || c === 95 || c >= 128;

function parseXmlFast(xml: string): XNode | null {
	const len = xml.length;
	let pos = 0;
	while (pos < len && xml.charCodeAt(pos) <= 32) pos += 1;
	if (pos >= len) return null;

	const root: XNode = { name: "#root", ns: "", attrs: null, children: null, text: "", start: 0, end: len };
	const stack: XNode[] = [root];

	while (pos < len) {
		const lt = xml.indexOf("<", pos);
		if (lt < 0) return stack.length > 1 ? null : (root.children?.length === 1 ? (root.children[0] ?? null) : (root.children ? root : null));
		if (lt > pos && stack.length > 1) {
			const top = stack[stack.length - 1];
			if (top && top.name === "t") top.text += decodeXml(xml.slice(pos, lt));
		}
		const c1 = xml.charCodeAt(lt + 1);
		if (c1 === 63) {
			const end = xml.indexOf("?>", lt + 2);
			if (end < 0) return null;
			pos = end + 2; continue;
		}
		if (c1 === 33) {
			if (xml.startsWith("<!--", lt)) {
				const end = xml.indexOf("-->", lt + 4);
				if (end < 0) return null;
				pos = end + 3;
			} else if (xml.startsWith("<![CDATA[", lt)) {
				const end = xml.indexOf("]]>", lt + 9);
				if (end < 0) return null;
				const top = stack[stack.length - 1];
				if (top && top.name === "t") top.text += xml.slice(lt + 9, end);
				pos = end + 3;
			} else {
				const end = xml.indexOf(">", lt + 2);
				if (end < 0) return null;
				pos = end + 1;
			}
			continue;
		}
		if (c1 === 47) {
			let p = lt + 2;
			if (p >= len || !isNameStart(xml.charCodeAt(p))) return null;
			let colon = -1;
			while (p < len) { const ch = xml.charCodeAt(p); if (ch <= 32 || ch === 62) break; if (ch === 58) colon = p; p += 1; }
			const local = colon >= 0 ? xml.slice(colon + 1, p) : xml.slice(lt + 2, p);
			while (p < len && xml.charCodeAt(p) <= 32) p += 1;
			if (p >= len || xml.charCodeAt(p) !== 62 || stack.length <= 1) return null;
			const popped = stack.pop();
			if (!popped || popped.name !== local) return null;
			popped.end = p + 1; pos = p + 1; continue;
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
		if (p >= len) return null;
		const ns = colon >= 0 ? xml.slice(lt + 1, colon) : "";
		const name = colon >= 0 ? xml.slice(colon + 1, p) : xml.slice(lt + 1, p);
		let attrs: Record<string, string> | null = null;
		let selfClosing = false;
		while (p < len) {
			while (p < len && xml.charCodeAt(p) <= 32) p += 1;
			if (p >= len) return null;
			const ch = xml.charCodeAt(p);
			if (ch === 62) { p += 1; break; }
			if (ch === 47) { if (xml.charCodeAt(p + 1) !== 62) return null; selfClosing = true; p += 2; break; }
			if (!isNameStart(ch)) return null;
			const aStart = p;
			let aColon = -1;
			while (p < len) { const ac = xml.charCodeAt(p); if (ac <= 32 || ac === 61) break; if (ac === 58) aColon = p; p += 1; }
			const aPrefix = aColon >= 0 ? xml.slice(aStart, aColon) : "";
			const aLocal = aColon >= 0 ? xml.slice(aColon + 1, p) : xml.slice(aStart, p);
			while (p < len && xml.charCodeAt(p) <= 32) p += 1;
			if (xml.charCodeAt(p) !== 61) return null;
			p += 1;
			while (p < len && xml.charCodeAt(p) <= 32) p += 1;
			const q = xml.charCodeAt(p);
			if (q !== 34 && q !== 39) return null;
			const vEnd = xml.indexOf(q === 34 ? '"' : "'", p + 1);
			if (vEnd < 0) return null;
			if (aPrefix !== "xmlns" && aLocal !== "xmlns") {
				if (!attrs) attrs = Object.create(null) as Record<string, string>;
				attrs[aLocal] = decodeXml(xml.slice(p + 1, vEnd));
			}
			p = vEnd + 1;
		}
		if (!selfClosing && stack.length > MAX_OMML_DEPTH) return null;
		const node: XNode = { name, ns, attrs, children: null, text: "", start: lt, end: selfClosing ? p : -1 };
		const parent = stack[stack.length - 1];
		if (parent) {
			if (!parent.children) parent.children = [node]; else parent.children.push(node);
		}
		if (!selfClosing) stack.push(node);
		pos = p;
	}
	if (stack.length !== 1 || !root.children || root.children.length === 0) return null;
	return root.children.length === 1 ? (root.children[0] ?? null) : root;
}

function domToXNode(el: Element, depth = 0): XNode {
	const raw = el.localName || el.tagName;
	const colon = raw.indexOf(":");
	const name = colon >= 0 ? raw.slice(colon + 1) : raw;
	let attrs: Record<string, string> | null = null;
	for (let i = 0; i < el.attributes.length; i += 1) {
		const a = el.attributes[i];
		if (!a) continue;
		const c = a.name.indexOf(":");
		const k = a.localName || (c >= 0 ? a.name.slice(c + 1) : a.name);
		if (k !== "xmlns" && !a.name.startsWith("xmlns:")) { if (!attrs) attrs = Object.create(null) as Record<string, string>; attrs[k] = a.value; }
	}
	let children: XNode[] | null = null;
	if (depth < MAX_OMML_DEPTH) {
		for (let i = 0; i < el.childNodes.length; i += 1) {
			const ch = el.childNodes[i];
			if (ch && ch.nodeType === 1) {
				const x = domToXNode(ch as Element, depth + 1);
				if (!children) children = [x]; else children.push(x);
			}
		}
	}
	return { name, ns: el.namespaceURI ?? "", attrs, children, text: name === "t" ? (el.textContent ?? "") : "", start: 0, end: 0 };
}

function findChild(parent: XNode | null, name: string): XNode | null {
	const list = parent?.children;
	if (!list) return null;
	for (let i = 0; i < list.length; i += 1) { const c = list[i]; if (c && c.name === name) return c; }
	return null;
}

function findChildren(parent: XNode, name: string): XNode[] {
	const out: XNode[] = [];
	const list = parent.children;
	if (!list) return out;
	for (let i = 0; i < list.length; i += 1) { const c = list[i]; if (c && c.name === name) out.push(c); }
	return out;
}

const getVal = (el: XNode | null): string | null => (el?.attrs && "val" in el.attrs ? (el.attrs.val ?? null) : null);

function isOnOff(el: XNode | null): boolean {
	if (!el) return false;
	const v = getVal(el);
	if (v === null) return true;
	const n = v.trim().toLowerCase();
	return n !== "0" && n !== "off" && n !== "false";
}

const isPptWrapper = (el: XNode): boolean =>
	el.name === "m" && (el.ns === "a14" || el.ns === A14_NS || findChild(el, "oMathPara") !== null || findChild(el, "oMath") !== null);

function unwrapStdFn(raw: string): string {
	const t = raw.trim();
	if (!t) return "";
	const m = /^(?:\\(?:text|mathrm)\{\s*([A-Za-z]+)\s*\}|([A-Za-z]+))(.*)$/.exec(t);
	const name = m?.[1] ?? m?.[2] ?? "";
	return name && STANDARD_MATH_FUNCTIONS.has(name) ? `\\${name}${m?.[3] ?? ""}` : t;
}

function countAmps(s: string): number {
	let n = 0;
	for (let i = 0; i < s.length; i += 1) {
		if (s.charCodeAt(i) === 38) {
			let bs = 0;
			for (let j = i - 1; j >= 0 && s.charCodeAt(j) === 92; j -= 1) bs += 1;
			if ((bs & 1) === 0) n += 1;
		}
	}
	return n;
}

function normAlign(row: string): string {
	if (row.indexOf("&") < 0) return row.trim();
	let out = "";
	for (let i = 0; i < row.length; i += 1) {
		if (row.charCodeAt(i) === 38) {
			let bs = 0;
			for (let j = i - 1; j >= 0 && row.charCodeAt(j) === 92; j -= 1) bs += 1;
			if ((bs & 1) === 0) {
				out = out.trimEnd();
				out += out.length > 0 ? " & " : "& ";
				while (i + 1 < row.length && row.charCodeAt(i + 1) === 32) i += 1;
				continue;
			}
		}
		out += row[i] ?? "";
	}
	return out.trim();
}

function convertChildren(parent: XNode | null, allowAmp: boolean): string {
	const list = parent?.children;
	if (!list) return "";
	let out = "";
	for (let i = 0; i < list.length; i += 1) {
		const child = list[i];
		if (!child || PROP_TAGS.has(child.name)) continue;
		const part = convertNode(child, allowAmp);
		if (!part) continue;
		if (out.length > 0 && isAlnumCode(part.charCodeAt(0)) && endsWithLatexCommand(out)) out += " ";
		out += part;
	}
	return out;
}

const childTex = (p: XNode, name: string): string => convertChildren(findChild(p, name), false).trim();
const matrixRows = (el: XNode): string[][] => findChildren(el, "mr").map((r) => findChildren(r, "e").map((c) => convertChildren(c, false).trim()));
const fmtMatrix = (env: string, rows: string[][]): string => `\\begin{${env}} ${rows.map((r) => r.join(" & ")).join(" \\\\ ")} \\end{${env}}`;
const eqArrRows = (el: XNode): string[] => findChildren(el, "e").map((r) => normAlign(convertChildren(r, true)));

function convertDelimiter(el: XNode): string {
	const dPr = findChild(el, "dPr");
	const begEl = findChild(dPr, "begChr"), endEl = findChild(dPr, "endChr"), sepEl = findChild(dPr, "sepChr");
	const begRaw = begEl ? (getVal(begEl) ?? "") : "(", endRaw = endEl ? (getVal(endEl) ?? "") : ")", sepRaw = sepEl ? (getVal(sepEl) ?? "") : "|";
	const eList = findChildren(el, "e");

	if (eList.length === 1 && eList[0]?.children) {
		const meaningful = eList[0].children.filter((c) => !PROP_TAGS.has(c.name));
		const sole = meaningful.length === 1 ? meaningful[0] : undefined;
		if (sole) {
			if (sole.name === "m" && !isPptWrapper(sole)) {
				const env = MATRIX_ENV[`${begRaw}:${endRaw}`];
				if (env) return fmtMatrix(env, matrixRows(sole));
				if (begRaw === "{" && endRaw === "") {
					const rows = matrixRows(sole);
					if (rows.every((r) => r.length <= 2)) return fmtMatrix("cases", rows);
				}
			}
			if (sole.name === "f" && begRaw === "(" && endRaw === ")" && (getVal(findChild(findChild(sole, "fPr"), "type")) ?? "bar").trim() === "noBar") {
				return `\\binom{${childTex(sole, "num")}}{${childTex(sole, "den")}}`;
			}
			if (sole.name === "eqArr" && begRaw === "{" && endRaw === "") {
				const rows = eqArrRows(sole);
				if (rows.every((r) => countAmps(r) <= 1)) return `\\begin{cases} ${rows.join(" \\\\ ")} \\end{cases}`;
			}
		}
	}

	const mapD = (ch: string): string => DELIM_MAP[ch] ?? (ch ? normalizeMathTextToLatex(ch) : ".");
	const sepD = mapD(sepRaw);
	const sep = sepRaw.length === 0 ? " " : MIDDLE_DELIMS.has(sepD) ? ` \\middle${sepD} ` : `${sepD} `;
	return `\\left${mapD(begRaw)} ${eList.map((e) => convertChildren(e, false).trim()).join(sep)} \\right${mapD(endRaw)}`;
}

function hasBareLatinLetter(latex: string): boolean {
	for (let i = 0; i < latex.length; i += 1) {
		const c = latex.charCodeAt(i);
		if (c === 92) {
			const start = i;
			i += 1;
			if (i < latex.length && isLetterCode(latex.charCodeAt(i))) {
				while (i + 1 < latex.length && isLetterCode(latex.charCodeAt(i + 1))) i += 1;
				if (i + 1 < latex.length && latex.charCodeAt(i + 1) === 123 && STYLED_LATEX_CMDS.has(latex.slice(start, i + 1))) {
					let depth = 0;
					for (i += 1; i < latex.length; i += 1) {
						const bc = latex.charCodeAt(i);
						if (bc === 92) i += 1;
						else if (bc === 123) depth += 1;
						else if (bc === 125) {
							depth -= 1;
							if (depth === 0) break;
						}
					}
				}
			}
			continue;
		}
		if (isLetterCode(c)) return true;
	}
	return false;
}

function wrapRunStyle(latex: string, cmd: string): string {
	const trimmed = latex.trim();
	return !trimmed || (trimmed.startsWith(`${cmd}{`) && trimmed.endsWith("}")) ? latex : `${cmd}{${latex}}`;
}

function convertRun(el: XNode, allowAmp: boolean): string {
	let raw = "";
	const list = el.children;
	if (list) {
		for (let i = 0; i < list.length; i += 1) {
			const c = list[i];
			if (c?.name === "t") raw += c.text;
			else if (c?.name === "br") raw += " \\\\ ";
		}
	}
	if (!raw) return "";
	const rPr = findChild(el, "rPr");
	if (isOnOff(findChild(rPr, "nor"))) return `\\text{${escapeLatexTextMode(raw)}}`;
	const norm = normalizeMathTextToLatex(raw, { allowRawAmpersand: allowAmp });
	if (!rPr) return norm;
	const scr = getVal(findChild(rPr, "scr"))?.trim() || "";
	const sty = getVal(findChild(rPr, "sty"))?.trim() || "";
	const scrCmd = SCR_STYLE[scr];
	const styCmd = STY_STYLE[sty];
	if (scrCmd) {
		const styled = wrapRunStyle(norm, scrCmd);
		return styCmd && scr !== "double-struck" ? wrapRunStyle(styled, styCmd) : styled;
	}
	if (styCmd) return wrapRunStyle(norm, styCmd);
	if (sty === "p" && hasBareLatinLetter(norm)) return wrapRunStyle(norm, "\\mathrm");
	return norm;
}

function convertOMathPara(el: XNode): string {
	const list = findChildren(el, "oMath");
	if (list.length === 0) return tidyLatexWhitespace(convertChildren(el, false));
	if (list.length === 1) return tidyLatexWhitespace(convertChildren(list[0] ?? null, false));
	const lines = list.map((c) => tidyLatexWhitespace(convertChildren(c, false))).filter(Boolean);
	return lines.length <= 1 ? (lines[0] ?? "") : `\\begin{aligned} ${lines.join(" \\\\ ")} \\end{aligned}`;
}

function convertNode(el: XNode, allowAmp: boolean): string {
	switch (el.name) {
		case "oMathPara": return convertOMathPara(el);
		case "oMath": case "e": case "num": case "den": case "deg": case "sup": case "sub": case "lim": case "fName":
			return convertChildren(el, allowAmp);
		case "f": {
			const tp = (getVal(findChild(findChild(el, "fPr"), "type")) ?? "bar").trim();
			const n = childTex(el, "num"), d = childTex(el, "den");
			return tp === "noBar" ? `{${n} \\atop ${d}}` : tp === "lin" || tp === "skw" ? `{${n}}/{${d}}` : `\\frac{${n}}{${d}}`;
		}
		case "rad": {
			const deg = isOnOff(findChild(findChild(el, "radPr"), "degHide")) ? "" : childTex(el, "deg");
			return deg ? `\\sqrt[${deg}]{${childTex(el, "e")}}` : `\\sqrt{${childTex(el, "e")}}`;
		}
		case "sSup": return `${wrapScriptBase(childTex(el, "e"))}^{${childTex(el, "sup")}}`;
		case "sSub": return `${wrapScriptBase(childTex(el, "e"))}_{${childTex(el, "sub")}}`;
		case "sSubSup": return `${wrapScriptBase(childTex(el, "e"))}_{${childTex(el, "sub")}}^{${childTex(el, "sup")}}`;
		case "sPre": {
			const sub = childTex(el, "sub"), sup = childTex(el, "sup");
			return `{}${sub ? `_{${sub}}` : ""}${sup ? `^{${sup}}` : ""}{${childTex(el, "e")}}`;
		}
		case "nary": {
			const pr = findChild(el, "naryPr");
			const rawOp = getVal(findChild(pr, "chr")) || "\u222B";
			const mappedOp = NARY_MAP[rawOp];
			let head = mappedOp ?? normalizeMathTextToLatex(rawOp);
			const sub = isOnOff(findChild(pr, "subHide")) ? "" : childTex(el, "sub");
			const sup = isOnOff(findChild(pr, "supHide")) ? "" : childTex(el, "sup");
			if (mappedOp && (sub || sup)) {
				const limLoc = getVal(findChild(pr, "limLoc"))?.trim();
				if (limLoc === "undOvr") head += "\\limits";
				else if (limLoc === "subSup") head += "\\nolimits";
			}
			if (sub) head += `_{${sub}}`;
			if (sup) head += `^{${sup}}`;
			const body = childTex(el, "e");
			return body ? `${head} ${body}` : head;
		}
		case "d": return convertDelimiter(el);
		case "m":
			if (isPptWrapper(el)) {
				const para = findChild(el, "oMathPara");
				if (para) return convertOMathPara(para);
				const inline = findChild(el, "oMath");
				if (inline) return convertChildren(inline, false);
			}
			return fmtMatrix("matrix", matrixRows(el));
		case "eqArr": return `\\begin{aligned} ${eqArrRows(el).join(" \\\\ ")} \\end{aligned}`;
		case "acc": return `${ACCENT_MAP[getVal(findChild(findChild(el, "accPr"), "chr")) ?? "\u0302"] ?? "\\hat"}{${childTex(el, "e")}}`;
		case "bar": return `${(getVal(findChild(findChild(el, "barPr"), "pos")) ?? "top").trim().toLowerCase() === "bot" ? "\\underline" : "\\overline"}{${childTex(el, "e")}}`;
		case "groupChr": {
			const pr = findChild(el, "groupChrPr");
			const cmd = GROUP_CHR[getVal(findChild(pr, "chr")) ?? ""] ?? ((getVal(findChild(pr, "pos")) ?? "").trim().toLowerCase() === "top" ? "\\overbrace" : "\\underbrace");
			return `${cmd}{${childTex(el, "e")}}`;
		}
		case "limLow": case "limUpp": {
			const low = el.name === "limLow", base = unwrapStdFn(childTex(el, "e")), lim = childTex(el, "lim");
			if (LIMIT_BASE_COMMANDS.has(base) || base.startsWith("\\underbrace{") || base.startsWith("\\overbrace{")) {
				return low ? `${base}_{${lim}}` : `${base}^{${lim}}`;
			}
			return low ? `\\underset{${lim}}{${base}}` : `\\overset{${lim}}{${base}}`;
		}
		case "func": {
			const f = unwrapStdFn(childTex(el, "fName")), a = childTex(el, "e");
			return !a ? f : !f ? a : `${f}\\,${a}`;
		}
		case "box": return convertChildren(findChild(el, "e") ?? el, allowAmp);
		case "borderBox": {
			const pr = findChild(el, "borderBoxPr"), base = childTex(el, "e");
			if (pr && isOnOff(findChild(pr, "hideTop")) && isOnOff(findChild(pr, "hideBot")) && isOnOff(findChild(pr, "hideLeft")) && isOnOff(findChild(pr, "hideRight"))) return base;
			return `\\boxed{${base}}`;
		}
		case "phant": {
			const show = findChild(findChild(el, "phantPr"), "show"), base = childTex(el, "e");
			return show && isOnOff(show) ? base : `\\phantom{${base}}`;
		}
		case "r": return convertRun(el, allowAmp);
		case "t": return normalizeMathTextToLatex(el.text, { allowRawAmpersand: allowAmp });
		case "AlternateContent": { const r = unwrapAlt(el); return r ? convertNode(r, allowAmp) : ""; }
		default: return PROP_TAGS.has(el.name) ? "" : convertChildren(el, allowAmp);
	}
}

function findFirstMath(el: XNode): XNode | null {
	if (el.name === "oMathPara" || el.name === "oMath") return el;
	if (el.name === "AlternateContent") return unwrapAlt(el);
	const list = el.children;
	if (!list) return null;
	for (let i = 0; i < list.length; i += 1) { const f = list[i] ? findFirstMath(list[i]!) : null; if (f) return f; }
	return null;
}

function unwrapAlt(el: XNode): XNode | null {
	for (const c of findChildren(el, "Choice")) { const f = findFirstMath(c); if (f) return f; }
	const fb = findChild(el, "Fallback");
	return fb ? findFirstMath(fb) : null;
}

function toResult(el: XNode): OmmlConversionResult {
	if (el.name === "AlternateContent") { const u = unwrapAlt(el); return u ? toResult(u) : { latex: "", display: false }; }
	if (isPptWrapper(el)) {
		const p = findChild(el, "oMathPara");
		if (p) return { latex: tidyLatexWhitespace(convertOMathPara(p)), display: true };
		const inl = findChild(el, "oMath");
		if (inl) return { latex: tidyLatexWhitespace(convertChildren(inl, false)), display: false };
	}
	if (el.name === "oMathPara") return { latex: tidyLatexWhitespace(convertOMathPara(el)), display: true };
	return { latex: tidyLatexWhitespace(convertNode(el, false)), display: false };
}

function collectOmml(node: XNode, xml: string, out: ExtractedOmmlEquation[]): void {
	if (node.name === "AlternateContent") {
		for (const c of findChildren(node, "Choice")) {
			const tmp: ExtractedOmmlEquation[] = [];
			collectOmml(c, xml, tmp);
			if (tmp.length > 0) { out.push(...tmp); return; }
		}
		const fb = findChild(node, "Fallback");
		if (fb) collectOmml(fb, xml, out);
		return;
	}
	if (node.name === "oMathPara" || node.name === "oMath") {
		const display = node.name === "oMathPara";
		const latex = tidyLatexWhitespace(display ? convertOMathPara(node) : convertChildren(node, false));
		if (latex) out.push({ latex, display, xmlSnippet: xml.slice(node.start, node.end) });
		return;
	}
	const list = node.children;
	if (!list) return;
	for (let i = 0; i < list.length; i += 1) { const c = list[i]; if (c) collectOmml(c, xml, out); }
}

export function ommlElementToLatex(element: Element): OmmlConversionResult { return toResult(domToXNode(element)); }

export function ommlToLatexResult(input: string | Element): OmmlConversionResult {
	if (typeof input !== "string") return ommlElementToLatex(input);
	const root = parseXmlFast(input);
	return root ? toResult(findFirstMath(root) ?? root) : { latex: "", display: false };
}

export function ommlToLatex(input: string | Element): string { return ommlToLatexResult(input).latex; }

export function extractAllOmmlFromXml(xml: string): ExtractedOmmlEquation[] {
	const root = parseXmlFast(xml);
	if (!root) return [];
	const results: ExtractedOmmlEquation[] = [];
	collectOmml(root, xml, results);
	return results;
}
