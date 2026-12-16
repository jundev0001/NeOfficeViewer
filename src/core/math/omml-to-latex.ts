import {
	escapeLatexTextMode,
	joinLatexTokens,
	LIMIT_BASE_COMMANDS,
	normalizeMathTextToLatex,
	STANDARD_MATH_FUNCTIONS,
	tidyLatexWhitespace,
	wrapScriptBase,
} from "./latex-utils";

export interface OmmlConversionResult {
	latex: string;
	display: boolean;
}

export interface ExtractedOmmlEquation {
	latex: string;
	display: boolean;
	xmlSnippet: string;
}

interface ConversionContext {
	allowRawAmpersand: boolean;
}

const DEFAULT_CONTEXT: ConversionContext = {
	allowRawAmpersand: false,
};

const KNOWN_OOXML_NAMESPACES: Readonly<Record<string, string>> = {
	m: "http://schemas.openxmlformats.org/officeDocument/2006/math",
	w: "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
	a: "http://schemas.openxmlformats.org/drawingml/2006/main",
	a14: "http://schemas.microsoft.com/office/drawing/2010/main",
	p: "http://schemas.openxmlformats.org/presentationml/2006/main",
	mc: "http://schemas.openxmlformats.org/markup-compatibility/2006",
	r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
	wp: "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
	v: "urn:schemas-microsoft-com:vml",
	o: "urn:schemas-microsoft-com:office:office",
	x: "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
};

const NARY_OPERATOR_MAP: Readonly<Record<string, string>> = {
	"\u2211": "\\sum",
	"\u220F": "\\prod",
	"\u2210": "\\coprod",
	"\u222B": "\\int",
	"\u222C": "\\iint",
	"\u222D": "\\iiint",
	"\u222E": "\\oint",
	"\u222F": "\\oiint",
	"\u2230": "\\oiiint",
	"\u22C3": "\\bigcup",
	"\u22C2": "\\bigcap",
	"\u22C1": "\\bigvee",
	"\u22C0": "\\bigwedge",
	"\u2295": "\\bigoplus",
	"\u2A01": "\\bigoplus",
	"\u2297": "\\bigotimes",
	"\u2A02": "\\bigotimes",
	"\u2A00": "\\bigodot",
	"\u2A04": "\\biguplus",
	"\u2A06": "\\bigsqcup",
};

const DELIMITER_MAP: Readonly<Record<string, string>> = {
	"": ".",
	"(": "(",
	")": ")",
	"[": "[",
	"]": "]",
	"{": "\\{",
	"}": "\\}",
	"\u27E8": "\\langle",
	"\u2329": "\\langle",
	"\u3008": "\\langle",
	"\u27E9": "\\rangle",
	"\u232A": "\\rangle",
	"\u3009": "\\rangle",
	"|": "|",
	"\u2223": "|",
	"\u2016": "\\|",
	"\u2225": "\\|",
	"\u2308": "\\lceil",
	"\u2309": "\\rceil",
	"\u230A": "\\lfloor",
	"\u230B": "\\rfloor",
	"/": "/",
	"\\": "\\backslash",
};

const VALID_MIDDLE_DELIMITERS: ReadonlySet<string> = new Set([
	"(",
	")",
	"[",
	"]",
	"\\{",
	"\\}",
	"\\langle",
	"\\rangle",
	"|",
	"\\|",
	"\\lceil",
	"\\rceil",
	"\\lfloor",
	"\\rfloor",
	"/",
	"\\backslash",
]);

const MATRIX_ENV_BY_DELIM: Readonly<Record<string, string>> = {
	"(:)": "pmatrix",
	"[:]": "bmatrix",
	"{:}": "Bmatrix",
	"|:|": "vmatrix",
	"\u2223:\u2223": "vmatrix",
	"\u2016:\u2016": "Vmatrix",
	"\u2225:\u2225": "Vmatrix",
};

const ACCENT_MAP: Readonly<Record<string, string>> = {
	"\u0302": "\\hat",
	"^": "\\hat",
	"\u02C6": "\\hat",
	"\u0304": "\\bar",
	"\u00AF": "\\bar",
	"\u203E": "\\bar",
	"\u0305": "\\overline",
	"\u0303": "\\tilde",
	"~": "\\tilde",
	"\u02DC": "\\tilde",
	"\u0307": "\\dot",
	"\u02D9": "\\dot",
	"\u0308": "\\ddot",
	"\u00A8": "\\ddot",
	"\u20DB": "\\dddot",
	"\u20D7": "\\vec",
	"\u2192": "\\vec",
	"\u20D6": "\\overleftarrow",
	"\u2190": "\\overleftarrow",
	"\u20E1": "\\overleftrightarrow",
	"\u2194": "\\overleftrightarrow",
	"\u030C": "\\check",
	"\u02C7": "\\check",
	"\u0306": "\\breve",
	"\u02D8": "\\breve",
	"\u0301": "\\acute",
	"\u00B4": "\\acute",
	"\u0300": "\\grave",
	"`": "\\grave",
};

const OMML_PROPERTY_TAG_NAMES: ReadonlySet<string> = new Set([
	"oMathParaPr",
	"fPr",
	"radPr",
	"sSupPr",
	"sSubPr",
	"sSubSupPr",
	"sPrePr",
	"naryPr",
	"dPr",
	"mPr",
	"mrPr",
	"eqArrPr",
	"accPr",
	"barPr",
	"groupChrPr",
	"limLowPr",
	"limUppPr",
	"funcPr",
	"boxPr",
	"borderBoxPr",
	"phantPr",
	"rPr",
	"ctrlPr",
	"argPr",
	"pPr",
]);

function getLocalName(el: Element): string {
	const raw = el.localName || el.tagName;
	const colonIdx = raw.indexOf(":");
	return colonIdx >= 0 ? raw.slice(colonIdx + 1) : raw;
}

function getDirectElementChildren(parent: Element): Element[] {
	const out: Element[] = [];
	for (let i = 0; i < parent.childNodes.length; i += 1) {
		const child = parent.childNodes[i];
		if (child && child.nodeType === 1) {
			out.push(child as Element);
		}
	}
	return out;
}

function findDirectChild(parent: Element, localName: string): Element | null {
	for (let i = 0; i < parent.childNodes.length; i += 1) {
		const child = parent.childNodes[i];
		if (child && child.nodeType === 1 && getLocalName(child as Element) === localName) {
			return child as Element;
		}
	}
	return null;
}

function findDirectChildren(parent: Element, localName: string): Element[] {
	const out: Element[] = [];
	for (let i = 0; i < parent.childNodes.length; i += 1) {
		const child = parent.childNodes[i];
		if (child && child.nodeType === 1 && getLocalName(child as Element) === localName) {
			out.push(child as Element);
		}
	}
	return out;
}

function getOmmlAttr(el: Element | null, attrLocalName: string): string | null {
	if (!el) {
		return null;
	}
	const suffix = `:${attrLocalName}`;
	for (let i = 0; i < el.attributes.length; i += 1) {
		const attr = el.attributes[i];
		if (!attr) {
			continue;
		}
		if (
			attr.localName === attrLocalName ||
			attr.name === attrLocalName ||
			attr.name.endsWith(suffix)
		) {
			return attr.value;
		}
	}
	return null;
}

function getOmmlVal(el: Element | null): string | null {
	return getOmmlAttr(el, "val");
}

function isOnOffEnabled(el: Element | null): boolean {
	if (!el) {
		return false;
	}
	const val = getOmmlVal(el);
	if (val === null) {
		// In OOXML ST_OnOff, presence of an element without m:val means "true".
		return true;
	}
	const normalized = val.trim().toLowerCase();
	return normalized !== "0" && normalized !== "off" && normalized !== "false";
}

function hasXmlParseError(doc: Document): boolean {
	if (!doc.documentElement) {
		return true;
	}
	if (getLocalName(doc.documentElement).toLowerCase() === "parsererror") {
		return true;
	}
	return doc.getElementsByTagName("parsererror").length > 0;
}

function stripXmlDeclaration(xml: string): string {
	return xml.replace(/^\s*<\?xml[^?]*\?>\s*/i, "");
}

function collectPrefixes(xml: string): string[] {
	const prefixes = new Set<string>(Object.keys(KNOWN_OOXML_NAMESPACES));
	const tagPattern = /<\/?([A-Za-z_][\w.-]*):[A-Za-z_][\w.-]*/g;
	const attrPattern = /\s([A-Za-z_][\w.-]*):[A-Za-z_][\w.-]*\s*=/g;
	for (const match of xml.matchAll(tagPattern)) {
		const prefix = match[1];
		if (prefix && prefix !== "xml" && prefix !== "xmlns") {
			prefixes.add(prefix);
		}
	}
	for (const match of xml.matchAll(attrPattern)) {
		const prefix = match[1];
		if (prefix && prefix !== "xml" && prefix !== "xmlns") {
			prefixes.add(prefix);
		}
	}
	return Array.from(prefixes);
}

function parseOmmlXml(xml: string): Document | null {
	const trimmed = xml.trim();
	if (!trimmed || typeof DOMParser === "undefined") {
		return null;
	}

	const parser = new DOMParser();
	const directDoc = parser.parseFromString(trimmed, "application/xml");
	if (!hasXmlParseError(directDoc)) {
		return directDoc;
	}

	// Retry by wrapping XML fragments or snippets with undeclared OOXML namespace prefixes.
	const body = stripXmlDeclaration(trimmed);
	const prefixes = collectPrefixes(body);
	const xmlnsAttrs = prefixes
		.map((prefix) => {
			const uri = KNOWN_OOXML_NAMESPACES[prefix] ?? `urn:ne-office-ns:${prefix}`;
			return `xmlns:${prefix}="${uri}"`;
		})
		.join(" ");

	const wrapped = `<neMathRoot ${xmlnsAttrs}>${body}</neMathRoot>`;
	const wrappedDoc = parser.parseFromString(wrapped, "application/xml");
	if (!hasXmlParseError(wrappedDoc)) {
		return wrappedDoc;
	}
	return null;
}

function serializeElement(el: Element): string {
	if (typeof XMLSerializer !== "undefined") {
		try {
			return new XMLSerializer().serializeToString(el);
		} catch {
			// Fall through to outerHTML fallback.
		}
	}
	return el.outerHTML ?? "";
}

function getMeaningfulChildren(parent: Element): Element[] {
	return getDirectElementChildren(parent).filter(
		(child) => !OMML_PROPERTY_TAG_NAMES.has(getLocalName(child))
	);
}

function isPowerPointMathWrapper(el: Element): boolean {
	if (getLocalName(el) !== "m") {
		return false;
	}
	// Distinguish <a14:m> math wrapper from OMML <m:m> matrix element.
	if (el.namespaceURI === KNOWN_OOXML_NAMESPACES.a14) {
		return true;
	}
	return (
		findDirectChild(el, "oMathPara") !== null ||
		findDirectChild(el, "oMath") !== null
	);
}

function unwrapStandardFunctionName(rawFName: string): string {
	const trimmed = rawFName.trim();
	if (!trimmed) {
		return "";
	}

	// Match optional `\text{...}` or `\mathrm{...}` around a function name plus optional script suffix.
	const textWrappedMatch = /^\\(?:text|mathrm)\{([A-Za-z]+)\}(.*)$/.exec(trimmed);
	if (textWrappedMatch) {
		const name = textWrappedMatch[1] ?? "";
		const suffix = textWrappedMatch[2] ?? "";
		if (STANDARD_MATH_FUNCTIONS.has(name)) {
			return `\\${name}${suffix}`;
		}
	}

	const bareMatch = /^([A-Za-z]+)(.*)$/.exec(trimmed);
	if (bareMatch) {
		const name = bareMatch[1] ?? "";
		const suffix = bareMatch[2] ?? "";
		if (STANDARD_MATH_FUNCTIONS.has(name)) {
			return `\\${name}${suffix}`;
		}
	}

	return trimmed;
}

function mapDelimiterChar(char: string): string {
	const mapped = DELIMITER_MAP[char];
	if (mapped !== undefined) {
		return mapped;
	}
	if (!char) {
		return ".";
	}
	return normalizeMathTextToLatex(char);
}

function formatLeftRightDelim(command: "\\left" | "\\right", delim: string): string {
	if (delim.startsWith("\\")) {
		return `${command}${delim}`;
	}
	return `${command}${delim}`;
}

function countUnescapedAmpersands(latex: string): number {
	let count = 0;
	for (let i = 0; i < latex.length; i += 1) {
		if (latex[i] === "&") {
			let backslashes = 0;
			let j = i - 1;
			while (j >= 0 && latex[j] === "\\") {
				backslashes += 1;
				j -= 1;
			}
			if (backslashes % 2 === 0) {
				count += 1;
			}
		}
	}
	return count;
}

function normalizeAlignmentSpacing(rowLatex: string): string {
	let out = "";
	for (let i = 0; i < rowLatex.length; i += 1) {
		const ch = rowLatex[i];
		if (ch === "&") {
			let backslashes = 0;
			let j = i - 1;
			while (j >= 0 && rowLatex[j] === "\\") {
				backslashes += 1;
				j -= 1;
			}
			if (backslashes % 2 === 0) {
				out = out.trimEnd();
				if (out.length > 0) {
					out += " & ";
				} else {
					out += "& ";
				}
				while (i + 1 < rowLatex.length && rowLatex[i + 1] === " ") {
					i += 1;
				}
				continue;
			}
		}
		out += ch ?? "";
	}
	return out.trim();
}

function convertChildren(parent: Element, ctx: ConversionContext): string {
	const parts: string[] = [];
	const children = getDirectElementChildren(parent);
	for (const child of children) {
		const name = getLocalName(child);
		if (OMML_PROPERTY_TAG_NAMES.has(name)) {
			continue;
		}
		const converted = convertNode(child, ctx);
		if (converted) {
			parts.push(converted);
		}
	}
	return joinLatexTokens(parts);
}

function convertFraction(el: Element): string {
	const fPr = findDirectChild(el, "fPr");
	const typeEl = fPr ? findDirectChild(fPr, "type") : null;
	const fracType = (getOmmlVal(typeEl) ?? "bar").trim();

	const numEl = findDirectChild(el, "num");
	const denEl = findDirectChild(el, "den");
	const num = numEl ? convertChildren(numEl, DEFAULT_CONTEXT).trim() : "";
	const den = denEl ? convertChildren(denEl, DEFAULT_CONTEXT).trim() : "";

	if (fracType === "noBar") {
		return `{${num} \\atop ${den}}`;
	}
	if (fracType === "lin" || fracType === "skw") {
		return `{${num}}/{${den}}`;
	}
	return `\\frac{${num}}{${den}}`;
}

function convertRadical(el: Element): string {
	const radPr = findDirectChild(el, "radPr");
	const degHideEl = radPr ? findDirectChild(radPr, "degHide") : null;
	const degHide = isOnOffEnabled(degHideEl);

	const degEl = findDirectChild(el, "deg");
	const baseEl = findDirectChild(el, "e");
	const deg = degEl ? convertChildren(degEl, DEFAULT_CONTEXT).trim() : "";
	const base = baseEl ? convertChildren(baseEl, DEFAULT_CONTEXT).trim() : "";

	if (degHide || !deg) {
		return `\\sqrt{${base}}`;
	}
	return `\\sqrt[${deg}]{${base}}`;
}

function convertSSup(el: Element): string {
	const baseEl = findDirectChild(el, "e");
	const supEl = findDirectChild(el, "sup");
	const base = baseEl ? convertChildren(baseEl, DEFAULT_CONTEXT).trim() : "";
	const sup = supEl ? convertChildren(supEl, DEFAULT_CONTEXT).trim() : "";
	return `${wrapScriptBase(base)}^{${sup}}`;
}

function convertSSub(el: Element): string {
	const baseEl = findDirectChild(el, "e");
	const subEl = findDirectChild(el, "sub");
	const base = baseEl ? convertChildren(baseEl, DEFAULT_CONTEXT).trim() : "";
	const sub = subEl ? convertChildren(subEl, DEFAULT_CONTEXT).trim() : "";
	return `${wrapScriptBase(base)}_{${sub}}`;
}

function convertSSubSup(el: Element): string {
	const baseEl = findDirectChild(el, "e");
	const subEl = findDirectChild(el, "sub");
	const supEl = findDirectChild(el, "sup");
	const base = baseEl ? convertChildren(baseEl, DEFAULT_CONTEXT).trim() : "";
	const sub = subEl ? convertChildren(subEl, DEFAULT_CONTEXT).trim() : "";
	const sup = supEl ? convertChildren(supEl, DEFAULT_CONTEXT).trim() : "";
	return `${wrapScriptBase(base)}_{${sub}}^{${sup}}`;
}

function convertSPre(el: Element): string {
	const baseEl = findDirectChild(el, "e");
	const subEl = findDirectChild(el, "sub");
	const supEl = findDirectChild(el, "sup");
	const base = baseEl ? convertChildren(baseEl, DEFAULT_CONTEXT).trim() : "";
	const sub = subEl ? convertChildren(subEl, DEFAULT_CONTEXT).trim() : "";
	const sup = supEl ? convertChildren(supEl, DEFAULT_CONTEXT).trim() : "";

	let prefix = "{}";
	if (sub) {
		prefix += `_{${sub}}`;
	}
	if (sup) {
		prefix += `^{${sup}}`;
	}
	return `${prefix}{${base}}`;
}

function convertNary(el: Element): string {
	const naryPr = findDirectChild(el, "naryPr");
	const chrEl = naryPr ? findDirectChild(naryPr, "chr") : null;
	const chrVal = getOmmlVal(chrEl);
	const rawOp = chrVal !== null && chrVal.length > 0 ? chrVal : "\u222B";
	const operator = NARY_OPERATOR_MAP[rawOp] ?? normalizeMathTextToLatex(rawOp);

	const subHide = isOnOffEnabled(naryPr ? findDirectChild(naryPr, "subHide") : null);
	const supHide = isOnOffEnabled(naryPr ? findDirectChild(naryPr, "supHide") : null);

	const subEl = findDirectChild(el, "sub");
	const supEl = findDirectChild(el, "sup");
	const baseEl = findDirectChild(el, "e");

	const sub = subEl ? convertChildren(subEl, DEFAULT_CONTEXT).trim() : "";
	const sup = supEl ? convertChildren(supEl, DEFAULT_CONTEXT).trim() : "";
	const body = baseEl ? convertChildren(baseEl, DEFAULT_CONTEXT).trim() : "";

	let head = operator;
	if (!subHide && sub) {
		head += `_{${sub}}`;
	}
	if (!supHide && sup) {
		head += `^{${sup}}`;
	}
	return body ? `${head} ${body}` : head;
}

function convertMatrixRows(matrixEl: Element): string[][] {
	const rows = findDirectChildren(matrixEl, "mr");
	return rows.map((rowEl) => {
		const cells = findDirectChildren(rowEl, "e");
		return cells.map((cellEl) => convertChildren(cellEl, DEFAULT_CONTEXT).trim());
	});
}

function formatMatrixEnvironment(envName: string, rows: string[][]): string {
	const body = rows.map((cells) => cells.join(" & ")).join(" \\\\ ");
	return `\\begin{${envName}} ${body} \\end{${envName}}`;
}

function convertMatrix(el: Element, envName = "matrix"): string {
	const rows = convertMatrixRows(el);
	return formatMatrixEnvironment(envName, rows);
}

function convertEqArrRows(el: Element): string[] {
	const rowEls = findDirectChildren(el, "e");
	return rowEls.map((rowEl) =>
		normalizeAlignmentSpacing(convertChildren(rowEl, { allowRawAmpersand: true }))
	);
}

function convertEqArr(el: Element): string {
	const rows = convertEqArrRows(el);
	return `\\begin{aligned} ${rows.join(" \\\\ ")} \\end{aligned}`;
}

function convertDelimiter(el: Element): string {
	const dPr = findDirectChild(el, "dPr");
	const begChrEl = dPr ? findDirectChild(dPr, "begChr") : null;
	const endChrEl = dPr ? findDirectChild(dPr, "endChr") : null;
	const sepChrEl = dPr ? findDirectChild(dPr, "sepChr") : null;

	const begRaw = begChrEl ? (getOmmlVal(begChrEl) ?? "") : "(";
	const endRaw = endChrEl ? (getOmmlVal(endChrEl) ?? "") : ")";
	const sepRaw = sepChrEl ? (getOmmlVal(sepChrEl) ?? "") : "|";

	const eChildren = findDirectChildren(el, "e");

	if (eChildren.length === 1) {
		const singleE = eChildren[0];
		if (singleE) {
			const meaningful = getMeaningfulChildren(singleE);
			if (meaningful.length === 1) {
				const soleChild = meaningful[0];
				if (soleChild) {
					const soleName = getLocalName(soleChild);

					// Optimize delimiter-wrapped matrices into pmatrix/bmatrix/Bmatrix/vmatrix/Vmatrix.
					if (soleName === "m" && !isPowerPointMathWrapper(soleChild)) {
						const env = MATRIX_ENV_BY_DELIM[`${begRaw}:${endRaw}`];
						if (env) {
							return convertMatrix(soleChild, env);
						}
						if (begRaw === "{" && endRaw === "") {
							const rows = convertMatrixRows(soleChild);
							const maxCols = rows.reduce((max, row) => Math.max(max, row.length), 0);
							if (maxCols <= 2) {
								return formatMatrixEnvironment("cases", rows);
							}
						}
					}

					// Optimize ( num /noBar den ) into \binom{num}{den}.
					if (soleName === "f" && begRaw === "(" && endRaw === ")") {
						const fPr = findDirectChild(soleChild, "fPr");
						const typeEl = fPr ? findDirectChild(fPr, "type") : null;
						if ((getOmmlVal(typeEl) ?? "bar").trim() === "noBar") {
							const numEl = findDirectChild(soleChild, "num");
							const denEl = findDirectChild(soleChild, "den");
							const num = numEl ? convertChildren(numEl, DEFAULT_CONTEXT).trim() : "";
							const den = denEl ? convertChildren(denEl, DEFAULT_CONTEXT).trim() : "";
							return `\\binom{${num}}{${den}}`;
						}
					}

					// Optimize left-brace piecewise equation arrays into \begin{cases}...\end{cases}.
					if (soleName === "eqArr" && begRaw === "{" && endRaw === "") {
						const rows = convertEqArrRows(soleChild);
						const fitsCases = rows.every((row) => countUnescapedAmpersands(row) <= 1);
						if (fitsCases) {
							return `\\begin{cases} ${rows.join(" \\\\ ")} \\end{cases}`;
						}
					}
				}
			}
		}
	}

	const leftDelim = mapDelimiterChar(begRaw);
	const rightDelim = mapDelimiterChar(endRaw);
	const sepDelim = mapDelimiterChar(sepRaw);

	let separatorStr = " ";
	if (sepRaw.length > 0) {
		if (VALID_MIDDLE_DELIMITERS.has(sepDelim)) {
			separatorStr = ` \\middle${sepDelim} `;
		} else {
			separatorStr = `${sepDelim} `;
		}
	}

	const parts = eChildren.map((eEl) => convertChildren(eEl, DEFAULT_CONTEXT).trim());
	const inner = parts.join(separatorStr);

	return `${formatLeftRightDelim("\\left", leftDelim)} ${inner} ${formatLeftRightDelim("\\right", rightDelim)}`;
}

function convertAccent(el: Element): string {
	const accPr = findDirectChild(el, "accPr");
	const chrEl = accPr ? findDirectChild(accPr, "chr") : null;
	const chr = getOmmlVal(chrEl) ?? "\u0302";
	const cmd = ACCENT_MAP[chr] ?? "\\hat";

	const baseEl = findDirectChild(el, "e");
	const base = baseEl ? convertChildren(baseEl, DEFAULT_CONTEXT).trim() : "";
	return `${cmd}{${base}}`;
}

function convertBar(el: Element): string {
	const barPr = findDirectChild(el, "barPr");
	const posEl = barPr ? findDirectChild(barPr, "pos") : null;
	const pos = (getOmmlVal(posEl) ?? "top").trim().toLowerCase();

	const baseEl = findDirectChild(el, "e");
	const base = baseEl ? convertChildren(baseEl, DEFAULT_CONTEXT).trim() : "";
	return pos === "bot" ? `\\underline{${base}}` : `\\overline{${base}}`;
}

function convertGroupChr(el: Element): string {
	const groupPr = findDirectChild(el, "groupChrPr");
	const chrEl = groupPr ? findDirectChild(groupPr, "chr") : null;
	const posEl = groupPr ? findDirectChild(groupPr, "pos") : null;

	const chr = getOmmlVal(chrEl);
	const pos = (getOmmlVal(posEl) ?? "").trim().toLowerCase();

	const baseEl = findDirectChild(el, "e");
	const base = baseEl ? convertChildren(baseEl, DEFAULT_CONTEXT).trim() : "";

	if (chr === "\u23DE") {
		return `\\overbrace{${base}}`;
	}
	if (chr === "\u23DF") {
		return `\\underbrace{${base}}`;
	}
	if (chr === "\u2192") {
		return `\\overrightarrow{${base}}`;
	}
	if (chr === "\u2190") {
		return `\\overleftarrow{${base}}`;
	}
	if (pos === "top") {
		return `\\overbrace{${base}}`;
	}
	return `\\underbrace{${base}}`;
}

function convertLim(el: Element, direction: "low" | "upp"): string {
	const baseEl = findDirectChild(el, "e");
	const limEl = findDirectChild(el, "lim");
	const rawBase = baseEl ? convertChildren(baseEl, DEFAULT_CONTEXT).trim() : "";
	const lim = limEl ? convertChildren(limEl, DEFAULT_CONTEXT).trim() : "";

	const normalizedBase = unwrapStandardFunctionName(rawBase);
	const useNativeScript =
		LIMIT_BASE_COMMANDS.has(normalizedBase) ||
		normalizedBase.startsWith("\\underbrace{") ||
		normalizedBase.startsWith("\\overbrace{");

	if (useNativeScript) {
		return direction === "low"
			? `${normalizedBase}_{${lim}}`
			: `${normalizedBase}^{${lim}}`;
	}

	return direction === "low"
		? `\\underset{${lim}}{${normalizedBase}}`
		: `\\overset{${lim}}{${normalizedBase}}`;
}

function convertFunc(el: Element): string {
	const fNameEl = findDirectChild(el, "fName");
	const baseEl = findDirectChild(el, "e");

	const rawFName = fNameEl ? convertChildren(fNameEl, DEFAULT_CONTEXT).trim() : "";
	const arg = baseEl ? convertChildren(baseEl, DEFAULT_CONTEXT).trim() : "";
	const fName = unwrapStandardFunctionName(rawFName);

	if (!arg) {
		return fName;
	}
	if (!fName) {
		return arg;
	}
	return `${fName}\\,${arg}`;
}

function convertBorderBox(el: Element): string {
	const props = findDirectChild(el, "borderBoxPr");
	const baseEl = findDirectChild(el, "e");
	const base = baseEl ? convertChildren(baseEl, DEFAULT_CONTEXT).trim() : "";
	if (props) {
		const hideTop = isOnOffEnabled(findDirectChild(props, "hideTop"));
		const hideBot = isOnOffEnabled(findDirectChild(props, "hideBot"));
		const hideLeft = isOnOffEnabled(findDirectChild(props, "hideLeft"));
		const hideRight = isOnOffEnabled(findDirectChild(props, "hideRight"));
		if (hideTop && hideBot && hideLeft && hideRight) {
			return base;
		}
	}
	return `\\boxed{${base}}`;
}

function convertPhantom(el: Element): string {
	const props = findDirectChild(el, "phantPr");
	const showEl = props ? findDirectChild(props, "show") : null;
	const baseEl = findDirectChild(el, "e");
	const base = baseEl ? convertChildren(baseEl, DEFAULT_CONTEXT).trim() : "";
	if (showEl && isOnOffEnabled(showEl)) {
		return base;
	}
	return `\\phantom{${base}}`;
}

function collectRunText(runEl: Element): string {
	let text = "";
	for (let i = 0; i < runEl.childNodes.length; i += 1) {
		const child = runEl.childNodes[i];
		if (!child) {
			continue;
		}
		if (child.nodeType === 1) {
			const childEl = child as Element;
			const name = getLocalName(childEl);
			if (name === "t") {
				text += childEl.textContent ?? "";
			} else if (name === "br") {
				text += " \\\\ ";
			}
		}
	}
	return text;
}

function wrapStyledRun(normalized: string, wrapperCmd: string): string {
	const trimmed = normalized.trim();
	if (!trimmed) {
		return normalized;
	}
	if (trimmed.startsWith(`${wrapperCmd}{`) && trimmed.endsWith("}")) {
		return normalized;
	}
	return `${wrapperCmd}{${normalized}}`;
}

function convertRun(el: Element, ctx: ConversionContext): string {
	const rawText = collectRunText(el);
	if (!rawText) {
		return "";
	}

	const rPr = findDirectChild(el, "rPr");
	const isNormalText = isOnOffEnabled(rPr ? findDirectChild(rPr, "nor") : null);
	if (isNormalText) {
		return `\\text{${escapeLatexTextMode(rawText)}}`;
	}

	const normalized = normalizeMathTextToLatex(rawText, {
		allowRawAmpersand: ctx.allowRawAmpersand,
	});
	if (!rPr) {
		return normalized;
	}

	const scrVal = getOmmlVal(findDirectChild(rPr, "scr"))?.trim();
	if (scrVal === "double-struck") {
		return wrapStyledRun(normalized, "\\mathbb");
	}
	if (scrVal === "script") {
		return wrapStyledRun(normalized, "\\mathcal");
	}
	if (scrVal === "fraktur") {
		return wrapStyledRun(normalized, "\\mathfrak");
	}
	if (scrVal === "monospace") {
		return wrapStyledRun(normalized, "\\mathtt");
	}
	if (scrVal === "sans-serif") {
		return wrapStyledRun(normalized, "\\mathsf");
	}

	const styVal = getOmmlVal(findDirectChild(rPr, "sty"))?.trim();
	if (styVal === "b") {
		return wrapStyledRun(normalized, "\\mathbf");
	}
	if (styVal === "bi") {
		return wrapStyledRun(normalized, "\\boldsymbol");
	}

	return normalized;
}

function convertOMathPara(el: Element): string {
	const oMathChildren = findDirectChildren(el, "oMath");
	if (oMathChildren.length === 0) {
		return tidyLatexWhitespace(convertChildren(el, DEFAULT_CONTEXT));
	}
	if (oMathChildren.length === 1) {
		const single = oMathChildren[0];
		return single ? tidyLatexWhitespace(convertChildren(single, DEFAULT_CONTEXT)) : "";
	}
	const lines = oMathChildren
		.map((child) => tidyLatexWhitespace(convertChildren(child, DEFAULT_CONTEXT)))
		.filter((line) => line.length > 0);
	if (lines.length <= 1) {
		return lines[0] ?? "";
	}
	return `\\begin{aligned} ${lines.join(" \\\\ ")} \\end{aligned}`;
}

function convertNode(el: Element, ctx: ConversionContext): string {
	const name = getLocalName(el);
	switch (name) {
		case "oMathPara":
			return convertOMathPara(el);
		case "oMath":
		case "e":
		case "num":
		case "den":
		case "deg":
		case "sup":
		case "sub":
		case "lim":
		case "fName":
			return convertChildren(el, ctx);
		case "f":
			return convertFraction(el);
		case "rad":
			return convertRadical(el);
		case "sSup":
			return convertSSup(el);
		case "sSub":
			return convertSSub(el);
		case "sSubSup":
			return convertSSubSup(el);
		case "sPre":
			return convertSPre(el);
		case "nary":
			return convertNary(el);
		case "d":
			return convertDelimiter(el);
		case "m":
			if (isPowerPointMathWrapper(el)) {
				const para = findDirectChild(el, "oMathPara");
				if (para) {
					return convertOMathPara(para);
				}
				const inline = findDirectChild(el, "oMath");
				if (inline) {
					return convertChildren(inline, DEFAULT_CONTEXT);
				}
			}
			return convertMatrix(el);
		case "eqArr":
			return convertEqArr(el);
		case "acc":
			return convertAccent(el);
		case "bar":
			return convertBar(el);
		case "groupChr":
			return convertGroupChr(el);
		case "limLow":
			return convertLim(el, "low");
		case "limUpp":
			return convertLim(el, "upp");
		case "func":
			return convertFunc(el);
		case "box": {
			const baseEl = findDirectChild(el, "e");
			return baseEl ? convertChildren(baseEl, ctx) : convertChildren(el, ctx);
		}
		case "borderBox":
			return convertBorderBox(el);
		case "phant":
			return convertPhantom(el);
		case "r":
			return convertRun(el, ctx);
		case "t":
			return normalizeMathTextToLatex(el.textContent ?? "", {
				allowRawAmpersand: ctx.allowRawAmpersand,
			});
		case "AlternateContent": {
			const resolved = unwrapAlternateContentMath(el);
			return resolved ? convertNode(resolved, ctx) : "";
		}
		default:
			if (OMML_PROPERTY_TAG_NAMES.has(name)) {
				return "";
			}
			return convertChildren(el, ctx);
	}
}

function findFirstMathRoot(el: Element): Element | null {
	const name = getLocalName(el);
	if (name === "oMathPara" || name === "oMath") {
		return el;
	}
	if (name === "AlternateContent") {
		return unwrapAlternateContentMath(el);
	}
	for (const child of getDirectElementChildren(el)) {
		const found = findFirstMathRoot(child);
		if (found) {
			return found;
		}
	}
	return null;
}

function unwrapAlternateContentMath(altContentEl: Element): Element | null {
	const choices = findDirectChildren(altContentEl, "Choice");
	for (const choice of choices) {
		const mathEl = findFirstMathRoot(choice);
		if (mathEl) {
			return mathEl;
		}
	}
	const fallback = findDirectChild(altContentEl, "Fallback");
	if (fallback) {
		return findFirstMathRoot(fallback);
	}
	return null;
}

function collectOmmlEquations(node: Element, results: ExtractedOmmlEquation[]): void {
	const name = getLocalName(node);

	if (name === "AlternateContent") {
		const choices = findDirectChildren(node, "Choice");
		for (const choice of choices) {
			const choiceResults: ExtractedOmmlEquation[] = [];
			collectOmmlEquations(choice, choiceResults);
			if (choiceResults.length > 0) {
				results.push(...choiceResults);
				return;
			}
		}
		const fallback = findDirectChild(node, "Fallback");
		if (fallback) {
			collectOmmlEquations(fallback, results);
		}
		return;
	}

	if (name === "oMathPara") {
		const latex = tidyLatexWhitespace(convertOMathPara(node));
		if (latex) {
			results.push({
				latex,
				display: true,
				xmlSnippet: serializeElement(node),
			});
		}
		return;
	}

	if (name === "oMath") {
		const latex = tidyLatexWhitespace(convertChildren(node, DEFAULT_CONTEXT));
		if (latex) {
			results.push({
				latex,
				display: false,
				xmlSnippet: serializeElement(node),
			});
		}
		return;
	}

	for (const child of getDirectElementChildren(node)) {
		collectOmmlEquations(child, results);
	}
}

/**
 * Converts a single OMML DOM Element (`m:oMath`, `m:oMathPara`, `a14:m`, or `mc:AlternateContent`)
 * into LaTeX along with its display-mode flag.
 */
export function ommlElementToLatex(element: Element): OmmlConversionResult {
	const name = getLocalName(element);

	if (name === "AlternateContent") {
		const unwrapped = unwrapAlternateContentMath(element);
		if (!unwrapped) {
			return { latex: "", display: false };
		}
		return ommlElementToLatex(unwrapped);
	}

	if (isPowerPointMathWrapper(element)) {
		const para = findDirectChild(element, "oMathPara");
		if (para) {
			return {
				latex: tidyLatexWhitespace(convertOMathPara(para)),
				display: true,
			};
		}
		const inline = findDirectChild(element, "oMath");
		if (inline) {
			return {
				latex: tidyLatexWhitespace(convertChildren(inline, DEFAULT_CONTEXT)),
				display: false,
			};
		}
	}

	if (name === "oMathPara") {
		return {
			latex: tidyLatexWhitespace(convertOMathPara(element)),
			display: true,
		};
	}

	return {
		latex: tidyLatexWhitespace(convertNode(element, DEFAULT_CONTEXT)),
		display: false,
	};
}

/**
 * Converts an OMML XML string or DOM Element into LaTeX and reports whether
 * it represents display (block) math (`m:oMathPara`) or inline math (`m:oMath`).
 */
export function ommlToLatexResult(input: string | Element): OmmlConversionResult {
	if (typeof input !== "string") {
		return ommlElementToLatex(input);
	}

	const doc = parseOmmlXml(input);
	if (!doc || !doc.documentElement) {
		return { latex: "", display: false };
	}

	const root = doc.documentElement;
	const mathRoot = findFirstMathRoot(root);
	if (mathRoot) {
		return ommlElementToLatex(mathRoot);
	}
	return ommlElementToLatex(root);
}

/**
 * Converts an OMML XML string or DOM Element directly into a LaTeX string.
 */
export function ommlToLatex(input: string | Element): string {
	return ommlToLatexResult(input).latex;
}

/**
 * Extracts and converts all OMML equations from an OOXML document (e.g., Word `document.xml`
 * or PowerPoint `slide1.xml`), properly unwrapping `mc:AlternateContent` and `<a14:m>` blocks.
 */
export function extractAllOmmlFromXml(xml: string): ExtractedOmmlEquation[] {
	const doc = parseOmmlXml(xml);
	if (!doc || !doc.documentElement) {
		return [];
	}

	const results: ExtractedOmmlEquation[] = [];
	collectOmmlEquations(doc.documentElement, results);
	return results;
}
