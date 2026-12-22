export const STANDARD_MATH_FUNCTIONS: ReadonlySet<string> = new Set(
	"sin cos tan cot sec csc arcsin arccos arctan sinh cosh tanh coth ln log exp lim limsup liminf max min sup inf det dim ker hom deg gcd arg Pr".split(" ")
);

export const LIMIT_BASE_COMMANDS: ReadonlySet<string> = new Set(
	"\\lim \\limsup \\liminf \\max \\min \\sup \\inf \\det \\gcd \\arg \\Pr".split(" ")
);

const nullMap = <T>(entries: Record<string, T>): Readonly<Record<string, T>> =>
	Object.assign(Object.create(null) as Record<string, T>, entries);

export const UNICODE_SYMBOL_TO_LATEX: Readonly<Record<string, string>> = nullMap({
	"\u2212": "-", "\u00B1": "\\pm", "\u2213": "\\mp", "\u00D7": "\\times", "\u00F7": "\\div",
	"\u00B7": "\\cdot", "\u22C5": "\\cdot", "\u2217": "\\ast", "\u2218": "\\circ", "\u2022": "\\bullet",
	"\u2295": "\\oplus", "\u2296": "\\ominus", "\u2297": "\\otimes", "\u2298": "\\oslash", "\u2299": "\\odot",
	"\u22C6": "\\star", "\u2020": "\\dagger", "\u2021": "\\ddagger",
	"\u2264": "\\leq", "\u2A7D": "\\leq", "\u2265": "\\geq", "\u2A7E": "\\geq", "\u2260": "\\neq",
	"\u2248": "\\approx", "\u2261": "\\equiv", "\u2262": "\\not\\equiv", "\u223C": "\\sim", "\u2243": "\\simeq",
	"\u2245": "\\cong", "\u221D": "\\propto", "\u226A": "\\ll", "\u226B": "\\gg", "\u2223": "\\mid",
	"\u2224": "\\nmid", "\u2225": "\\parallel", "\u22A5": "\\perp", "\u22A2": "\\vdash", "\u22A8": "\\models",
	"\u2254": ":=", "\u2255": "=:",
	"\u221E": "\\infty", "\u2202": "\\partial", "\u2207": "\\nabla", "\u2208": "\\in", "\u2209": "\\notin",
	"\u220B": "\\ni", "\u2282": "\\subset", "\u2283": "\\supset", "\u2286": "\\subseteq", "\u2287": "\\supseteq",
	"\u2284": "\\not\\subset", "\u222A": "\\cup", "\u2229": "\\cap", "\u2205": "\\emptyset", "\u2216": "\\setminus",
	"\u2200": "\\forall", "\u2203": "\\exists", "\u2204": "\\nexists", "\u00AC": "\\neg", "\u2227": "\\land",
	"\u2228": "\\lor", "\u2234": "\\therefore", "\u2235": "\\because",
	"\u2192": "\\to", "\u2190": "\\leftarrow", "\u2194": "\\leftrightarrow", "\u21D2": "\\Rightarrow",
	"\u21D0": "\\Leftarrow", "\u21D4": "\\Leftrightarrow", "\u21A6": "\\mapsto", "\u2191": "\\uparrow",
	"\u2193": "\\downarrow", "\u2195": "\\updownarrow", "\u21D1": "\\Uparrow", "\u21D3": "\\Downarrow",
	"\u2220": "\\angle", "\u25B3": "\\triangle", "\u25A1": "\\square", "\u220E": "\\blacksquare",
	"\u00B0": "^{\\circ}", "\u2032": "'", "\u2033": "''", "\u2034": "'''", "\u2026": "\\ldots",
	"\u22EF": "\\cdots", "\u22EE": "\\vdots", "\u22F1": "\\ddots",
	"\u27E8": "\\langle", "\u2329": "\\langle", "\u3008": "\\langle", "\u27E9": "\\rangle",
	"\u232A": "\\rangle", "\u3009": "\\rangle", "\u2308": "\\lceil", "\u2309": "\\rceil",
	"\u230A": "\\lfloor", "\u230B": "\\rfloor", "\u2016": "\\|", "\u2211": "\\sum", "\u220F": "\\prod",
	"\u2210": "\\coprod", "\u222B": "\\int", "\u222C": "\\iint", "\u222D": "\\iiint", "\u222E": "\\oint",
	"\u221A": "\\sqrt",
	"\u03B1": "\\alpha", "\u03B2": "\\beta", "\u03B3": "\\gamma", "\u03B4": "\\delta", "\u03B5": "\\varepsilon",
	"\u03F5": "\\epsilon", "\u03B6": "\\zeta", "\u03B7": "\\eta", "\u03B8": "\\theta", "\u03D1": "\\vartheta",
	"\u03B9": "\\iota", "\u03BA": "\\kappa", "\u03F0": "\\varkappa", "\u03BB": "\\lambda", "\u03BC": "\\mu",
	"\u03BD": "\\nu", "\u03BE": "\\xi", "\u03BF": "o", "\u03C0": "\\pi", "\u03D6": "\\varpi",
	"\u03C1": "\\rho", "\u03F1": "\\varrho", "\u03C2": "\\varsigma", "\u03C3": "\\sigma", "\u03C4": "\\tau",
	"\u03C5": "\\upsilon", "\u03C6": "\\varphi", "\u03D5": "\\phi", "\u03C7": "\\chi", "\u03C8": "\\psi",
	"\u03C9": "\\omega",
	"\u0391": "A", "\u0392": "B", "\u0393": "\\Gamma", "\u0394": "\\Delta", "\u0395": "E", "\u0396": "Z",
	"\u0397": "H", "\u0398": "\\Theta", "\u03F4": "\\Theta", "\u0399": "I", "\u039A": "K", "\u039B": "\\Lambda",
	"\u039C": "M", "\u039D": "N", "\u039E": "\\Xi", "\u039F": "O", "\u03A0": "\\Pi", "\u03A1": "P",
	"\u03A3": "\\Sigma", "\u03A4": "T", "\u03A5": "\\Upsilon", "\u03A6": "\\Phi", "\u03A7": "X",
	"\u03A8": "\\Psi", "\u03A9": "\\Omega",
	"\u2102": "\\mathbb{C}", "\u210A": "\\mathcal{g}", "\u210B": "\\mathcal{H}", "\u210C": "\\mathfrak{H}",
	"\u210D": "\\mathbb{H}", "\u210E": "h", "\u210F": "\\hbar", "\u2110": "\\mathcal{I}", "\u2111": "\\Im",
	"\u2112": "\\mathcal{L}", "\u2113": "\\ell", "\u2115": "\\mathbb{N}", "\u2118": "\\wp",
	"\u2119": "\\mathbb{P}", "\u211A": "\\mathbb{Q}", "\u211B": "\\mathcal{R}", "\u211C": "\\Re",
	"\u211D": "\\mathbb{R}", "\u2124": "\\mathbb{Z}", "\u2128": "\\mathfrak{Z}", "\u212C": "\\mathcal{B}",
	"\u212D": "\\mathfrak{C}", "\u212F": "e", "\u2130": "\\mathcal{E}", "\u2131": "\\mathcal{F}",
	"\u2133": "\\mathcal{M}", "\u2134": "o", "\u2135": "\\aleph", "\u2136": "\\beth", "\u2137": "\\gimel",
	"\u2138": "\\daleth",
});

const UNICODE_SUP_MAP: Readonly<Record<string, string>> = nullMap({
	"\u2070": "0", "\u00B9": "1", "\u00B2": "2", "\u00B3": "3", "\u2074": "4", "\u2075": "5",
	"\u2076": "6", "\u2077": "7", "\u2078": "8", "\u2079": "9", "\u207A": "+", "\u207B": "-",
	"\u207C": "=", "\u207D": "(", "\u207E": ")", "\u207F": "n", "\u2071": "i",
});

const UNICODE_SUB_MAP: Readonly<Record<string, string>> = nullMap({
	"\u2080": "0", "\u2081": "1", "\u2082": "2", "\u2083": "3", "\u2084": "4", "\u2085": "5",
	"\u2086": "6", "\u2087": "7", "\u2088": "8", "\u2089": "9", "\u208A": "+", "\u208B": "-",
	"\u208C": "=", "\u208D": "(", "\u208E": ")", "\u2090": "a", "\u2091": "e", "\u2092": "o",
	"\u2093": "x", "\u1D62": "i", "\u2C7C": "j", "\u1D63": "r", "\u1D64": "u", "\u1D65": "v",
});

const LATIN_STYLES = [
	"\\mathbf", "", "\\boldsymbol", "\\mathcal", "\\mathcal", "\\mathfrak", "\\mathbb",
	"\\mathfrak", "\\mathsf", "\\mathsf", "\\mathsf", "\\mathsf", "\\mathtt",
];
const DIGIT_STYLES = ["\\mathbf", "\\mathbb", "\\mathsf", "\\mathbf", "\\mathtt"];
const MATH_GREEK = (
	"A B \\Gamma \\Delta E Z H \\Theta I K \\Lambda M N \\Xi O \\Pi P \\Theta \\Sigma T \\Upsilon \\Phi X \\Psi \\Omega " +
	"\\nabla \\alpha \\beta \\gamma \\delta \\varepsilon \\zeta \\eta \\theta \\iota \\kappa \\lambda \\mu \\nu \\xi o " +
	"\\pi \\rho \\varsigma \\sigma \\tau \\upsilon \\varphi \\chi \\psi \\omega \\partial \\epsilon \\vartheta \\varkappa \\phi \\varrho \\varpi"
).split(" ");

function decodeMathAlphanumeric(cp: number): string | null {
	if (cp >= 0x1d400 && cp <= 0x1d6a3) {
		const off = cp - 0x1d400;
		const idx = off % 52;
		const ch = String.fromCharCode(idx < 26 ? 65 + idx : 71 + idx);
		const style = LATIN_STYLES[(off / 52) | 0];
		return style ? `${style}{${ch}}` : ch;
	}
	if (cp === 0x1d6a4) return "\\imath";
	if (cp === 0x1d6a5) return "\\jmath";
	if (cp >= 0x1d6a8 && cp <= 0x1d7c9) {
		const off = cp - 0x1d6a8;
		const item = MATH_GREEK[off % 58];
		if (!item) return null;
		return ((off / 58) | 0) === 1 ? item : `\\boldsymbol{${item}}`;
	}
	if (cp === 0x1d7ca || cp === 0x1d7cb) return "\\digamma";
	if (cp >= 0x1d7ce && cp <= 0x1d7ff) {
		const off = cp - 0x1d7ce;
		return `${DIGIT_STYLES[(off / 10) | 0] ?? "\\mathbf"}{${off % 10}}`;
	}
	return null;
}

export interface MathTextNormalizationOptions {
	allowRawAmpersand?: boolean;
}

export function isLetterCode(c: number): boolean {
	return (c >= 65 && c <= 90) || (c >= 97 && c <= 122);
}

export function isAlnumCode(c: number): boolean {
	return (c >= 65 && c <= 90) || (c >= 97 && c <= 122) || (c >= 48 && c <= 57);
}

export function endsWithLatexCommand(s: string): boolean {
	let k = s.length - 1;
	if (k < 1 || !isLetterCode(s.charCodeAt(k))) return false;
	while (k > 0 && isLetterCode(s.charCodeAt(k))) k -= 1;
	return s.charCodeAt(k) === 92;
}

const TEXT_ESCAPES: Readonly<Record<string, string>> = nullMap({
	"\\": "\\textbackslash{}", "{": "\\{", "}": "\\}", "%": "\\%", "#": "\\#",
	"$": "\\$", "_": "\\_", "&": "\\&", "^": "\\^{}", "~": "\\~{}",
});

export function escapeLatexTextMode(text: string): string {
	let out = "";
	for (let i = 0; i < text.length; i += 1) {
		const ch = text[i] ?? "";
		out += TEXT_ESCAPES[ch] ?? ch;
	}
	return out;
}

const MATH_ASCII_ESCAPES: Readonly<Record<number, string>> = {
	37: "\\%", 35: "\\#", 36: "\\$", 95: "\\_", 123: "\\{", 125: "\\}", 126: "\\sim",
};

export function normalizeMathTextToLatex(
	rawText: string,
	options: MathTextNormalizationOptions = {}
): string {
	const len = rawText.length;
	let out = "";
	let hasBs = false;
	let i = 0;

	const push = (tok: string): void => {
		if (!tok) return;
		if (hasBs && out.length > 0 && isAlnumCode(tok.charCodeAt(0)) && endsWithLatexCommand(out)) {
			out += " ";
		}
		out += tok;
		if (!hasBs && tok.indexOf("\\") >= 0) hasBs = true;
	};

	while (i < len) {
		const c = rawText.charCodeAt(i);
		if (c < 128) {
			if (c === 38) {
				push(options.allowRawAmpersand ? "&" : "\\&");
			} else {
				const esc = MATH_ASCII_ESCAPES[c];
				if (esc !== undefined) {
					push(esc);
				} else {
					if (hasBs && out.length > 0 && isAlnumCode(c) && endsWithLatexCommand(out)) out += " ";
					out += rawText[i] ?? "";
					if (c === 92) hasBs = true;
				}
			}
			i += 1;
			continue;
		}
		if (c === 0x200b || c === 0x2061 || c === 0x2062 || c === 0x2063) {
			i += 1;
			continue;
		}
		if (c === 0x2588 || c === 0x00a0) {
			out += " ";
			i += 1;
			continue;
		}
		if (c >= 0xd800 && c <= 0xdbff && i + 1 < len) {
			const cp = rawText.codePointAt(i);
			if (cp !== undefined) {
				const alpha = decodeMathAlphanumeric(cp);
				push(alpha ?? rawText.slice(i, i + 2));
				i += 2;
				continue;
			}
		}
		const ch = rawText[i] ?? "";
		const sup = UNICODE_SUP_MAP[ch];
		if (sup !== undefined) {
			let run = sup;
			i += 1;
			while (i < len) {
				const next = UNICODE_SUP_MAP[rawText[i] ?? ""];
				if (next === undefined) break;
				run += next;
				i += 1;
			}
			push(`^{${run}}`);
			continue;
		}
		const sub = UNICODE_SUB_MAP[ch];
		if (sub !== undefined) {
			let run = sub;
			i += 1;
			while (i < len) {
				const next = UNICODE_SUB_MAP[rawText[i] ?? ""];
				if (next === undefined) break;
				run += next;
				i += 1;
			}
			push(`_{${run}}`);
			continue;
		}
		push(UNICODE_SYMBOL_TO_LATEX[ch] ?? ch);
		i += 1;
	}
	return out;
}

export function joinLatexTokens(parts: readonly string[]): string {
	let result = "";
	for (let i = 0; i < parts.length; i += 1) {
		const part = parts[i];
		if (!part) continue;
		if (result.length > 0 && isAlnumCode(part.charCodeAt(0)) && endsWithLatexCommand(result)) {
			result += " ";
		}
		result += part;
	}
	return result;
}

export function wrapScriptBase(base: string): string {
	const trimmed = base.trim();
	if (!trimmed) return "{}";
	let simple = true;
	const start = trimmed.charCodeAt(0) === 92 ? 1 : 0;
	if (start === 1 && trimmed.length === 1) {
		simple = false;
	} else {
		for (let i = start; i < trimmed.length; i += 1) {
			const c = trimmed.charCodeAt(i);
			if (start === 1 ? !isLetterCode(c) : !isAlnumCode(c)) {
				simple = false;
				break;
			}
		}
	}
	if (simple || isSingleLatexGroup(trimmed)) return trimmed;
	return `{${trimmed}}`;
}

function isSingleLatexGroup(latex: string): boolean {
	if (latex.charCodeAt(0) !== 123) return false;
	let depth = 0;
	for (let i = 0; i < latex.length; i += 1) {
		const c = latex.charCodeAt(i);
		if (c === 92) {
			i += 1;
		} else if (c === 123) {
			depth += 1;
		} else if (c === 125) {
			depth -= 1;
			if (depth === 0) return i === latex.length - 1;
		}
	}
	return false;
}

export function tidyLatexWhitespace(latex: string): string {
	const trimmed = latex.trim();
	if (!trimmed) return "";
	return trimmed.indexOf("  ") >= 0 || trimmed.indexOf("\t") >= 0
		? trimmed.replace(/[ \t]{2,}/g, " ")
		: trimmed;
}
