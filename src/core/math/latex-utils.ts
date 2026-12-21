/**
 * Shared Unicode math normalization, symbol mapping, and LaTeX formatting helpers
 * used by the OMML and Hancom HWP equation converters.
 */

export const STANDARD_MATH_FUNCTIONS: ReadonlySet<string> = new Set([
	"sin",
	"cos",
	"tan",
	"cot",
	"sec",
	"csc",
	"arcsin",
	"arccos",
	"arctan",
	"sinh",
	"cosh",
	"tanh",
	"coth",
	"ln",
	"log",
	"exp",
	"lim",
	"limsup",
	"liminf",
	"max",
	"min",
	"sup",
	"inf",
	"det",
	"dim",
	"ker",
	"hom",
	"deg",
	"gcd",
	"arg",
	"Pr",
]);

export const LIMIT_BASE_COMMANDS: ReadonlySet<string> = new Set([
	"\\lim",
	"\\limsup",
	"\\liminf",
	"\\max",
	"\\min",
	"\\sup",
	"\\inf",
	"\\det",
	"\\gcd",
	"\\arg",
	"\\Pr",
]);

export const UNICODE_SYMBOL_TO_LATEX: Readonly<Record<string, string>> = {
	// Arithmetic & operators
	"\u2212": "-", // Unicode minus sign
	"\u00B1": "\\pm",
	"\u2213": "\\mp",
	"\u00D7": "\\times",
	"\u00F7": "\\div",
	"\u00B7": "\\cdot",
	"\u22C5": "\\cdot",
	"\u2217": "\\ast",
	"\u2218": "\\circ",
	"\u2022": "\\bullet",
	"\u2295": "\\oplus",
	"\u2296": "\\ominus",
	"\u2297": "\\otimes",
	"\u2298": "\\oslash",
	"\u2299": "\\odot",
	"\u22C6": "\\star",
	"\u2020": "\\dagger",
	"\u2021": "\\ddagger",

	// Relations
	"\u2264": "\\leq",
	"\u2A7D": "\\leq",
	"\u2265": "\\geq",
	"\u2A7E": "\\geq",
	"\u2260": "\\neq",
	"\u2248": "\\approx",
	"\u2261": "\\equiv",
	"\u2262": "\\not\\equiv",
	"\u223C": "\\sim",
	"\u2243": "\\simeq",
	"\u2245": "\\cong",
	"\u221D": "\\propto",
	"\u226A": "\\ll",
	"\u226B": "\\gg",
	"\u2223": "\\mid",
	"\u2224": "\\nmid",
	"\u2225": "\\parallel",
	"\u22A5": "\\perp",
	"\u22A2": "\\vdash",
	"\u22A8": "\\models",
	"\u2254": ":=",
	"\u2255": "=:",

	// Calculus, set theory, logic
	"\u221E": "\\infty",
	"\u2202": "\\partial",
	"\u2207": "\\nabla",
	"\u2208": "\\in",
	"\u2209": "\\notin",
	"\u220B": "\\ni",
	"\u2282": "\\subset",
	"\u2283": "\\supset",
	"\u2286": "\\subseteq",
	"\u2287": "\\supseteq",
	"\u2284": "\\not\\subset",
	"\u222A": "\\cup",
	"\u2229": "\\cap",
	"\u2205": "\\emptyset",
	"\u2216": "\\setminus",
	"\u2200": "\\forall",
	"\u2203": "\\exists",
	"\u2204": "\\nexists",
	"\u00AC": "\\neg",
	"\u2227": "\\land",
	"\u2228": "\\lor",
	"\u2234": "\\therefore",
	"\u2235": "\\because",

	// Arrows
	"\u2192": "\\to",
	"\u2190": "\\leftarrow",
	"\u2194": "\\leftrightarrow",
	"\u21D2": "\\Rightarrow",
	"\u21D0": "\\Leftarrow",
	"\u21D4": "\\Leftrightarrow",
	"\u21A6": "\\mapsto",
	"\u2191": "\\uparrow",
	"\u2193": "\\downarrow",
	"\u2195": "\\updownarrow",
	"\u21D1": "\\Uparrow",
	"\u21D3": "\\Downarrow",

	// Geometry, punctuation, ellipses, primes
	"\u2220": "\\angle",
	"\u25B3": "\\triangle",
	"\u25A1": "\\square",
	"\u220E": "\\blacksquare",
	"\u00B0": "^{\\circ}",
	"\u2032": "'",
	"\u2033": "''",
	"\u2034": "'''",
	"\u2026": "\\ldots",
	"\u22EF": "\\cdots",
	"\u22EE": "\\vdots",
	"\u22F1": "\\ddots",

	// Delimiters & standalone big ops
	"\u27E8": "\\langle",
	"\u2329": "\\langle",
	"\u3008": "\\langle",
	"\u27E9": "\\rangle",
	"\u232A": "\\rangle",
	"\u3009": "\\rangle",
	"\u2308": "\\lceil",
	"\u2309": "\\rceil",
	"\u230A": "\\lfloor",
	"\u230B": "\\rfloor",
	"\u2016": "\\|",
	"\u2211": "\\sum",
	"\u220F": "\\prod",
	"\u2210": "\\coprod",
	"\u222B": "\\int",
	"\u222C": "\\iint",
	"\u222D": "\\iiint",
	"\u222E": "\\oint",
	"\u221A": "\\sqrt",

	// Lowercase Greek
	"\u03B1": "\\alpha",
	"\u03B2": "\\beta",
	"\u03B3": "\\gamma",
	"\u03B4": "\\delta",
	"\u03B5": "\\varepsilon",
	"\u03F5": "\\epsilon",
	"\u03B6": "\\zeta",
	"\u03B7": "\\eta",
	"\u03B8": "\\theta",
	"\u03D1": "\\vartheta",
	"\u03B9": "\\iota",
	"\u03BA": "\\kappa",
	"\u03F0": "\\varkappa",
	"\u03BB": "\\lambda",
	"\u03BC": "\\mu",
	"\u03BD": "\\nu",
	"\u03BE": "\\xi",
	"\u03BF": "o",
	"\u03C0": "\\pi",
	"\u03D6": "\\varpi",
	"\u03C1": "\\rho",
	"\u03F1": "\\varrho",
	"\u03C2": "\\varsigma",
	"\u03C3": "\\sigma",
	"\u03C4": "\\tau",
	"\u03C5": "\\upsilon",
	"\u03C6": "\\varphi",
	"\u03D5": "\\phi",
	"\u03C7": "\\chi",
	"\u03C8": "\\psi",
	"\u03C9": "\\omega",

	// Uppercase Greek
	"\u0391": "A",
	"\u0392": "B",
	"\u0393": "\\Gamma",
	"\u0394": "\\Delta",
	"\u0395": "E",
	"\u0396": "Z",
	"\u0397": "H",
	"\u0398": "\\Theta",
	"\u03F4": "\\Theta",
	"\u0399": "I",
	"\u039A": "K",
	"\u039B": "\\Lambda",
	"\u039C": "M",
	"\u039D": "N",
	"\u039E": "\\Xi",
	"\u039F": "O",
	"\u03A0": "\\Pi",
	"\u03A1": "P",
	"\u03A3": "\\Sigma",
	"\u03A4": "T",
	"\u03A5": "\\Upsilon",
	"\u03A6": "\\Phi",
	"\u03A7": "X",
	"\u03A8": "\\Psi",
	"\u03A9": "\\Omega",

	// Letterlike math symbols
	"\u2102": "\\mathbb{C}",
	"\u210A": "\\mathcal{g}",
	"\u210B": "\\mathcal{H}",
	"\u210C": "\\mathfrak{H}",
	"\u210D": "\\mathbb{H}",
	"\u210E": "h",
	"\u210F": "\\hbar",
	"\u2110": "\\mathcal{I}",
	"\u2111": "\\Im",
	"\u2112": "\\mathcal{L}",
	"\u2113": "\\ell",
	"\u2115": "\\mathbb{N}",
	"\u2118": "\\wp",
	"\u2119": "\\mathbb{P}",
	"\u211A": "\\mathbb{Q}",
	"\u211B": "\\mathcal{R}",
	"\u211C": "\\Re",
	"\u211D": "\\mathbb{R}",
	"\u2124": "\\mathbb{Z}",
	"\u2128": "\\mathfrak{Z}",
	"\u212C": "\\mathcal{B}",
	"\u212D": "\\mathfrak{C}",
	"\u212F": "e",
	"\u2130": "\\mathcal{E}",
	"\u2131": "\\mathcal{F}",
	"\u2133": "\\mathcal{M}",
	"\u2134": "o",
	"\u2135": "\\aleph",
	"\u2136": "\\beth",
	"\u2137": "\\gimel",
	"\u2138": "\\daleth",
};

const UNICODE_SUPERSCRIPT_MAP: Readonly<Record<string, string>> = {
	"\u2070": "0",
	"\u00B9": "1",
	"\u00B2": "2",
	"\u00B3": "3",
	"\u2074": "4",
	"\u2075": "5",
	"\u2076": "6",
	"\u2077": "7",
	"\u2078": "8",
	"\u2079": "9",
	"\u207A": "+",
	"\u207B": "-",
	"\u207C": "=",
	"\u207D": "(",
	"\u207E": ")",
	"\u207F": "n",
	"\u2071": "i",
};

const UNICODE_SUBSCRIPT_MAP: Readonly<Record<string, string>> = {
	"\u2080": "0",
	"\u2081": "1",
	"\u2082": "2",
	"\u2083": "3",
	"\u2084": "4",
	"\u2085": "5",
	"\u2086": "6",
	"\u2087": "7",
	"\u2088": "8",
	"\u2089": "9",
	"\u208A": "+",
	"\u208B": "-",
	"\u208C": "=",
	"\u208D": "(",
	"\u208E": ")",
	"\u2090": "a",
	"\u2091": "e",
	"\u2092": "o",
	"\u2093": "x",
	"\u1D62": "i",
	"\u2C7C": "j",
	"\u1D63": "r",
	"\u1D64": "u",
	"\u1D65": "v",
};

const MATH_GREEK_BLOCK_ITEMS: readonly string[] = [
	// 0..24: Uppercase Greek
	"A",
	"B",
	"\\Gamma",
	"\\Delta",
	"E",
	"Z",
	"H",
	"\\Theta",
	"I",
	"K",
	"\\Lambda",
	"M",
	"N",
	"\\Xi",
	"O",
	"\\Pi",
	"P",
	"\\Theta",
	"\\Sigma",
	"T",
	"\\Upsilon",
	"\\Phi",
	"X",
	"\\Psi",
	"\\Omega",
	// 25: Nabla
	"\\nabla",
	// 26..50: Lowercase Greek
	"\\alpha",
	"\\beta",
	"\\gamma",
	"\\delta",
	"\\varepsilon",
	"\\zeta",
	"\\eta",
	"\\theta",
	"\\iota",
	"\\kappa",
	"\\lambda",
	"\\mu",
	"\\nu",
	"\\xi",
	"o",
	"\\pi",
	"\\rho",
	"\\varsigma",
	"\\sigma",
	"\\tau",
	"\\upsilon",
	"\\varphi",
	"\\chi",
	"\\psi",
	"\\omega",
	// 51..57: Additional Greek symbols
	"\\partial",
	"\\epsilon",
	"\\vartheta",
	"\\varkappa",
	"\\phi",
	"\\varrho",
	"\\varpi",
];

function decodeMathAlphanumericCodePoint(cp: number): string | null {
	// Latin ranges (52 chars each: 26 upper + 26 lower)
	if (cp >= 0x1d400 && cp <= 0x1d433) {
		const idx = cp - 0x1d400;
		const ch = String.fromCharCode(idx < 26 ? 65 + idx : 97 + (idx - 26));
		return `\\mathbf{${ch}}`;
	}
	if (cp >= 0x1d434 && cp <= 0x1d467) {
		const idx = cp - 0x1d434;
		return String.fromCharCode(idx < 26 ? 65 + idx : 97 + (idx - 26));
	}
	if (cp >= 0x1d468 && cp <= 0x1d49b) {
		const idx = cp - 0x1d468;
		const ch = String.fromCharCode(idx < 26 ? 65 + idx : 97 + (idx - 26));
		return `\\boldsymbol{${ch}}`;
	}
	if (cp >= 0x1d49c && cp <= 0x1d4cf) {
		const idx = cp - 0x1d49c;
		const ch = String.fromCharCode(idx < 26 ? 65 + idx : 97 + (idx - 26));
		return `\\mathcal{${ch}}`;
	}
	if (cp >= 0x1d4d0 && cp <= 0x1d503) {
		const idx = cp - 0x1d4d0;
		const ch = String.fromCharCode(idx < 26 ? 65 + idx : 97 + (idx - 26));
		return `\\mathcal{${ch}}`;
	}
	if (cp >= 0x1d504 && cp <= 0x1d537) {
		const idx = cp - 0x1d504;
		const ch = String.fromCharCode(idx < 26 ? 65 + idx : 97 + (idx - 26));
		return `\\mathfrak{${ch}}`;
	}
	if (cp >= 0x1d538 && cp <= 0x1d56b) {
		const idx = cp - 0x1d538;
		const ch = String.fromCharCode(idx < 26 ? 65 + idx : 97 + (idx - 26));
		return `\\mathbb{${ch}}`;
	}
	if (cp >= 0x1d56c && cp <= 0x1d59f) {
		const idx = cp - 0x1d56c;
		const ch = String.fromCharCode(idx < 26 ? 65 + idx : 97 + (idx - 26));
		return `\\mathfrak{${ch}}`;
	}
	if (cp >= 0x1d5a0 && cp <= 0x1d66f) {
		const offsetInStyle = (cp - 0x1d5a0) % 52;
		const ch = String.fromCharCode(
			offsetInStyle < 26 ? 65 + offsetInStyle : 97 + (offsetInStyle - 26)
		);
		return `\\mathsf{${ch}}`;
	}
	if (cp >= 0x1d670 && cp <= 0x1d6a3) {
		const idx = cp - 0x1d670;
		const ch = String.fromCharCode(idx < 26 ? 65 + idx : 97 + (idx - 26));
		return `\\mathtt{${ch}}`;
	}
	if (cp === 0x1d6a4) {
		return "\\imath";
	}
	if (cp === 0x1d6a5) {
		return "\\jmath";
	}

	// Greek ranges (58 codepoints each)
	if (cp >= 0x1d6a8 && cp <= 0x1d6e1) {
		const item = MATH_GREEK_BLOCK_ITEMS[cp - 0x1d6a8];
		return item ? `\\boldsymbol{${item}}` : null;
	}
	if (cp >= 0x1d6e2 && cp <= 0x1d71b) {
		return MATH_GREEK_BLOCK_ITEMS[cp - 0x1d6e2] ?? null;
	}
	if (cp >= 0x1d71c && cp <= 0x1d755) {
		const item = MATH_GREEK_BLOCK_ITEMS[cp - 0x1d71c];
		return item ? `\\boldsymbol{${item}}` : null;
	}
	if (cp >= 0x1d756 && cp <= 0x1d78f) {
		const item = MATH_GREEK_BLOCK_ITEMS[cp - 0x1d756];
		return item ? `\\boldsymbol{${item}}` : null;
	}
	if (cp >= 0x1d790 && cp <= 0x1d7c9) {
		const item = MATH_GREEK_BLOCK_ITEMS[cp - 0x1d790];
		return item ? `\\boldsymbol{${item}}` : null;
	}
	if (cp === 0x1d7ca || cp === 0x1d7cb) {
		return "\\digamma";
	}

	// Mathematical digits (10 each)
	if (cp >= 0x1d7ce && cp <= 0x1d7d7) {
		return `\\mathbf{${cp - 0x1d7ce}}`;
	}
	if (cp >= 0x1d7d8 && cp <= 0x1d7e1) {
		return `\\mathbb{${cp - 0x1d7d8}}`;
	}
	if (cp >= 0x1d7e2 && cp <= 0x1d7eb) {
		return `\\mathsf{${cp - 0x1d7e2}}`;
	}
	if (cp >= 0x1d7ec && cp <= 0x1d7f5) {
		return `\\mathbf{${cp - 0x1d7ec}}`;
	}
	if (cp >= 0x1d7f6 && cp <= 0x1d7ff) {
		return `\\mathtt{${cp - 0x1d7f6}}`;
	}

	return null;
}

export interface MathTextNormalizationOptions {
	allowRawAmpersand?: boolean;
}

/**
 * Escapes text placed inside LaTeX `\text{...}`.
 */
export function escapeLatexTextMode(text: string): string {
	let out = "";
	for (const ch of text) {
		switch (ch) {
			case "\\":
				out += "\\textbackslash{}";
				break;
			case "{":
				out += "\\{";
				break;
			case "}":
				out += "\\}";
				break;
			case "%":
				out += "\\%";
				break;
			case "#":
				out += "\\#";
				break;
			case "$":
				out += "\\$";
				break;
			case "_":
				out += "\\_";
				break;
			case "&":
				out += "\\&";
				break;
			case "^":
				out += "\\^{}";
				break;
			case "~":
				out += "\\~{}";
				break;
			default:
				out += ch;
		}
	}
	return out;
}

/**
 * Normalizes a math-mode text run containing Unicode Mathematical Alphanumeric
 * symbols, Unicode superscripts/subscripts, Greek letters, math operators, and
 * LaTeX-reserved characters into clean LaTeX.
 */
export function normalizeMathTextToLatex(
	rawText: string,
	options: MathTextNormalizationOptions = {}
): string {
	const chars = Array.from(rawText);
	const parts: string[] = [];
	let i = 0;

	while (i < chars.length) {
		const ch = chars[i];
		if (ch === undefined) {
			break;
		}

		// Strip zero-width spaces and OMML spacing placeholders
		if (ch === "\u200B" || ch === "\u2061" || ch === "\u2062" || ch === "\u2063") {
			i += 1;
			continue;
		}
		if (ch === "\u2588") {
			parts.push(" ");
			i += 1;
			continue;
		}
		if (ch === "\u00A0") {
			parts.push(" ");
			i += 1;
			continue;
		}

		// Group consecutive Unicode superscript characters (e.g., ² -> ^{2})
		const supMapped = UNICODE_SUPERSCRIPT_MAP[ch];
		if (supMapped !== undefined) {
			let supRun = supMapped;
			i += 1;
			while (i < chars.length) {
				const nextCh = chars[i];
				const nextSup = nextCh !== undefined ? UNICODE_SUPERSCRIPT_MAP[nextCh] : undefined;
				if (nextSup === undefined) {
					break;
				}
				supRun += nextSup;
				i += 1;
			}
			parts.push(`^{${supRun}}`);
			continue;
		}

		// Group consecutive Unicode subscript characters (e.g., ₀₁ -> _{01})
		const subMapped = UNICODE_SUBSCRIPT_MAP[ch];
		if (subMapped !== undefined) {
			let subRun = subMapped;
			i += 1;
			while (i < chars.length) {
				const nextCh = chars[i];
				const nextSub = nextCh !== undefined ? UNICODE_SUBSCRIPT_MAP[nextCh] : undefined;
				if (nextSub === undefined) {
					break;
				}
				subRun += nextSub;
				i += 1;
			}
			parts.push(`_{${subRun}}`);
			continue;
		}

		const cp = ch.codePointAt(0);
		if (cp !== undefined) {
			const mathAlpha = decodeMathAlphanumericCodePoint(cp);
			if (mathAlpha !== null) {
				parts.push(mathAlpha);
				i += 1;
				continue;
			}
		}

		const mappedSymbol = UNICODE_SYMBOL_TO_LATEX[ch];
		if (mappedSymbol !== undefined) {
			parts.push(mappedSymbol);
			i += 1;
			continue;
		}

		switch (ch) {
			case "%":
				parts.push("\\%");
				break;
			case "#":
				parts.push("\\#");
				break;
			case "$":
				parts.push("\\$");
				break;
			case "_":
				parts.push("\\_");
				break;
			case "&":
				parts.push(options.allowRawAmpersand ? "&" : "\\&");
				break;
			case "{":
				parts.push("\\{");
				break;
			case "}":
				parts.push("\\}");
				break;
			case "~":
				parts.push("\\sim");
				break;
			default:
				parts.push(ch);
		}
		i += 1;
	}

	return joinLatexTokens(parts);
}

const ENDS_WITH_COMMAND = /\\[A-Za-z]+$/;
const STARTS_WITH_LETTER = /^[A-Za-z]/;
const STARTS_WITH_DIGIT = /^[0-9]/;

/**
 * Joins LaTeX fragments while ensuring control words (e.g. `\alpha`, `\sin`, `\to`)
 * never merge into subsequent alphabetic identifiers or awkward tokens.
 */
export function joinLatexTokens(parts: readonly string[]): string {
	let result = "";
	for (const part of parts) {
		if (!part) {
			continue;
		}
		if (result.length > 0) {
			const prevEndsCmd = ENDS_WITH_COMMAND.test(result);
			const nextStartsLetter = STARTS_WITH_LETTER.test(part);
			const nextStartsDigit = STARTS_WITH_DIGIT.test(part);
			if (prevEndsCmd && (nextStartsLetter || nextStartsDigit)) {
				result += " ";
			}
		}
		result += part;
	}
	return result;
}

/**
 * Wraps a base expression in braces only when it is compound or already carries scripts,
 * keeping simple atoms like `x^{2}` and `\alpha_{i}` clean and idiomatic.
 */
export function wrapScriptBase(base: string): string {
	const trimmed = base.trim();
	if (!trimmed) {
		return "{}";
	}
	if (/^(?:[A-Za-z0-9]+|\\[A-Za-z]+)$/.test(trimmed)) {
		return trimmed;
	}
	if (isSingleLatexGroup(trimmed)) {
		return trimmed;
	}
	return `{${trimmed}}`;
}

function isSingleLatexGroup(latex: string): boolean {
	if (!latex.startsWith("{")) {
		return false;
	}
	let depth = 0;
	for (let i = 0; i < latex.length; i++) {
		switch (latex[i]) {
			case "\\":
				i++;
				break;
			case "{":
				depth++;
				break;
			case "}":
				depth--;
				if (depth === 0) {
					return i === latex.length - 1;
				}
				break;
		}
	}
	return false;
}

/**
 * Normalizes spacing in final LaTeX while preserving `\text{...}` content verbatim.
 */
export function tidyLatexWhitespace(latex: string): string {
	const trimmed = latex.trim();
	if (!trimmed) {
		return "";
	}
	return trimmed.replace(/[ \t]{2,}/g, " ");
}
