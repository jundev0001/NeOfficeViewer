import {
	escapeLatexTextMode,
	normalizeMathTextToLatex,
	tidyLatexWhitespace,
	wrapScriptBase,
} from "./latex-utils";

type TokenKind =
	| "LBRACE"
	| "RBRACE"
	| "HASH"
	| "AMP"
	| "TILDE"
	| "BACKTICK"
	| "SUP"
	| "SUB"
	| "STRING"
	| "NUMBER"
	| "WORD"
	| "MULTIOP"
	| "SYMBOL"
	| "EOF";

interface Token {
	kind: TokenKind;
	value: string;
	hadSpace: boolean;
}

type SequenceItemKind =
	| "atom"
	| "bigop"
	| "binary"
	| "relation"
	| "prefix"
	| "punct"
	| "space"
	| "open"
	| "close"
	| "align";

interface SequenceItem {
	latex: string;
	kind: SequenceItemKind;
	hadSpace: boolean;
	commandOp?: boolean;
}

interface ParsedPrimary {
	latex: string;
	kind: SequenceItemKind;
	wasBraced: boolean;
	hadSpace: boolean;
	commandOp?: boolean;
}

const MULTI_CHAR_OPERATORS: readonly string[] = [
	"<=>",
	"<->",
	"...",
	"+-",
	"-+",
	"!=",
	"<=",
	">=",
	"->",
	"<-",
	"=>",
	"<<",
	">>",
	"==",
	"~=",
	"=~",
	"~~",
	"||",
];

const MULTI_OP_TO_LATEX: Readonly<Record<string, { latex: string; kind: SequenceItemKind }>> = {
	"<=>": { latex: "\\Leftrightarrow", kind: "relation" },
	"<->": { latex: "\\leftrightarrow", kind: "relation" },
	"...": { latex: "\\ldots", kind: "atom" },
	"+-": { latex: "\\pm", kind: "binary" },
	"-+": { latex: "\\mp", kind: "binary" },
	"!=": { latex: "\\neq", kind: "relation" },
	"<=": { latex: "\\leq", kind: "relation" },
	">=": { latex: "\\geq", kind: "relation" },
	"->": { latex: "\\to", kind: "relation" },
	"<-": { latex: "\\leftarrow", kind: "relation" },
	"=>": { latex: "\\Rightarrow", kind: "relation" },
	"<<": { latex: "\\ll", kind: "relation" },
	">>": { latex: "\\gg", kind: "relation" },
	"==": { latex: "\\equiv", kind: "relation" },
	"~=": { latex: "\\cong", kind: "relation" },
	"=~": { latex: "\\cong", kind: "relation" },
	"~~": { latex: "\\approx", kind: "relation" },
	"||": { latex: "\\|", kind: "atom" },
};

/**
 * Case-sensitive Greek letter mapping for Hancom HWP Equation scripts.
 */
const GREEK_EXACT_MAP: Readonly<Record<string, string>> = {
	// Lowercase
	alpha: "\\alpha",
	beta: "\\beta",
	gamma: "\\gamma",
	delta: "\\delta",
	epsilon: "\\epsilon",
	varepsilon: "\\varepsilon",
	zeta: "\\zeta",
	eta: "\\eta",
	theta: "\\theta",
	vartheta: "\\vartheta",
	iota: "\\iota",
	kappa: "\\kappa",
	varkappa: "\\varkappa",
	lambda: "\\lambda",
	mu: "\\mu",
	nu: "\\nu",
	xi: "\\xi",
	omicron: "o",
	pi: "\\pi",
	varpi: "\\varpi",
	rho: "\\rho",
	varrho: "\\varrho",
	sigma: "\\sigma",
	varsigma: "\\varsigma",
	tau: "\\tau",
	upsilon: "\\upsilon",
	phi: "\\phi",
	varphi: "\\varphi",
	chi: "\\chi",
	psi: "\\psi",
	omega: "\\omega",

	// Uppercase (TitleCase & ALL-CAPS)
	Alpha: "A",
	ALPHA: "A",
	Beta: "B",
	BETA: "B",
	Gamma: "\\Gamma",
	GAMMA: "\\Gamma",
	Delta: "\\Delta",
	DELTA: "\\Delta",
	Epsilon: "E",
	EPSILON: "E",
	Zeta: "Z",
	ZETA: "Z",
	Eta: "H",
	ETA: "H",
	Theta: "\\Theta",
	THETA: "\\Theta",
	Iota: "I",
	IOTA: "I",
	Kappa: "K",
	KAPPA: "K",
	Lambda: "\\Lambda",
	LAMBDA: "\\Lambda",
	Mu: "M",
	MU: "M",
	Nu: "N",
	NU: "N",
	Xi: "\\Xi",
	XI: "\\Xi",
	Omicron: "O",
	OMICRON: "O",
	Pi: "\\Pi",
	PI: "\\Pi",
	Rho: "P",
	RHO: "P",
	Sigma: "\\Sigma",
	SIGMA: "\\Sigma",
	Tau: "T",
	TAU: "T",
	Upsilon: "\\Upsilon",
	UPSILON: "\\Upsilon",
	Phi: "\\Phi",
	PHI: "\\Phi",
	Chi: "X",
	CHI: "X",
	Psi: "\\Psi",
	PSI: "\\Psi",
	Omega: "\\Omega",
	OMEGA: "\\Omega",
};

const BIG_OPERATORS: Readonly<Record<string, string>> = {
	SUM: "\\sum",
	SMALLSUM: "\\sum",
	PROD: "\\prod",
	SMALLPROD: "\\prod",
	COPROD: "\\coprod",
	INT: "\\int",
	SMALLINT: "\\int",
	DINT: "\\iint",
	TINT: "\\iiint",
	OINT: "\\oint",
	ODINT: "\\oiint",
	OTINT: "\\oiiint",
	BIGCUP: "\\bigcup",
	BIGUNION: "\\bigcup",
	BIGCAP: "\\bigcap",
	BIGINTER: "\\bigcap",
	BIGVEE: "\\bigvee",
	BIGOR: "\\bigvee",
	BIGWEDGE: "\\bigwedge",
	BIGAND: "\\bigwedge",
	BIGOPLUS: "\\bigoplus",
	BIGOTIMES: "\\bigotimes",
	LIM: "\\lim",
	LIMSUP: "\\limsup",
	LIMINF: "\\liminf",
};

const MATRIX_ENVIRONMENTS: Readonly<Record<string, { env: string; arraySpec?: string }>> = {
	MATRIX: { env: "matrix" },
	PMATRIX: { env: "pmatrix" },
	BMATRIX: { env: "bmatrix" },
	DMATRIX: { env: "vmatrix" },
	VMATRIX: { env: "vmatrix" },
	CASES: { env: "cases" },
	PILE: { env: "array", arraySpec: "c" },
	LPILE: { env: "array", arraySpec: "l" },
	CPILE: { env: "array", arraySpec: "c" },
	RPILE: { env: "array", arraySpec: "r" },
	EQALIGN: { env: "aligned" },
};

const ACCENT_COMMANDS: Readonly<Record<string, string>> = {
	HAT: "\\hat",
	CHECK: "\\check",
	TILDE: "\\tilde",
	ACUTE: "\\acute",
	GRAVE: "\\grave",
	DOT: "\\dot",
	DDOT: "\\ddot",
	BAR: "\\bar",
	VEC: "\\vec",
	DYAD: "\\overleftrightarrow",
	UNDER: "\\underline",
	ARCH: "\\overset{\\frown}",
	OVERLINE: "\\overline",
	UNDERLINE: "\\underline",
	OVERBRACE: "\\overbrace",
	UNDERBRACE: "\\underbrace",
	BOX: "\\boxed",
};

const POSTFIX_ACCENT_KEYWORDS: ReadonlySet<string> = new Set([
	"HAT",
	"CHECK",
	"TILDE",
	"ACUTE",
	"GRAVE",
	"DOT",
	"DDOT",
	"BAR",
	"VEC",
	"DYAD",
	"UNDER",
	"ARCH",
]);

const STYLE_COMMANDS: Readonly<Record<string, string>> = {
	RM: "\\mathrm",
	IT: "\\mathit",
	BOLD: "\\mathbf",
	SF: "\\mathsf",
	TT: "\\mathtt",
	CAL: "\\mathcal",
	BB: "\\mathbb",
};

const FUNCTION_KEYWORDS: Readonly<Record<string, string>> = {
	SIN: "\\sin",
	COS: "\\cos",
	TAN: "\\tan",
	COT: "\\cot",
	SEC: "\\sec",
	CSC: "\\csc",
	ARCSIN: "\\arcsin",
	ARCCOS: "\\arccos",
	ARCTAN: "\\arctan",
	SINH: "\\sinh",
	COSH: "\\cosh",
	TANH: "\\tanh",
	COTH: "\\coth",
	LN: "\\ln",
	LOG: "\\log",
	EXP: "\\exp",
	MAX: "\\max",
	MIN: "\\min",
	DET: "\\det",
	DIM: "\\dim",
	KER: "\\ker",
	HOM: "\\hom",
	DEG: "\\deg",
	GCD: "\\gcd",
	ARG: "\\arg",
	MOD: "\\bmod",
};

const SYMBOL_KEYWORDS: Readonly<
	Record<string, { latex: string; kind: SequenceItemKind; commandOp?: boolean }>
> = {
	INF: { latex: "\\infty", kind: "atom" },
	INFTY: { latex: "\\infty", kind: "atom" },
	PARTIAL: { latex: "\\partial", kind: "atom" },
	NABLA: { latex: "\\nabla", kind: "atom" },
	DEL: { latex: "\\nabla", kind: "atom" },
	TIMES: { latex: "\\times", kind: "binary", commandOp: true },
	CDOT: { latex: "\\cdot", kind: "binary", commandOp: true },
	DIV: { latex: "\\div", kind: "binary", commandOp: true },
	DIVIDE: { latex: "\\div", kind: "binary", commandOp: true },
	PM: { latex: "\\pm", kind: "binary", commandOp: true },
	PLUSMINUS: { latex: "\\pm", kind: "binary", commandOp: true },
	MP: { latex: "\\mp", kind: "binary", commandOp: true },
	MINUSPLUS: { latex: "\\mp", kind: "binary", commandOp: true },
	LEQ: { latex: "\\leq", kind: "relation", commandOp: true },
	LE: { latex: "\\leq", kind: "relation", commandOp: true },
	GEQ: { latex: "\\geq", kind: "relation", commandOp: true },
	GE: { latex: "\\geq", kind: "relation", commandOp: true },
	NEQ: { latex: "\\neq", kind: "relation", commandOp: true },
	NE: { latex: "\\neq", kind: "relation", commandOp: true },
	APPROX: { latex: "\\approx", kind: "relation", commandOp: true },
	EQUIV: { latex: "\\equiv", kind: "relation", commandOp: true },
	SIM: { latex: "\\sim", kind: "relation", commandOp: true },
	SIMEQ: { latex: "\\simeq", kind: "relation", commandOp: true },
	CONG: { latex: "\\cong", kind: "relation", commandOp: true },
	PROPTO: { latex: "\\propto", kind: "relation", commandOp: true },
	RARROW: { latex: "\\to", kind: "relation", commandOp: true },
	RIGHTARROW: { latex: "\\to", kind: "relation", commandOp: true },
	LARROW: { latex: "\\leftarrow", kind: "relation", commandOp: true },
	LEFTARROW: { latex: "\\leftarrow", kind: "relation", commandOp: true },
	LRARROW: { latex: "\\leftrightarrow", kind: "relation", commandOp: true },
	LEFTRIGHTARROW: { latex: "\\leftrightarrow", kind: "relation", commandOp: true },
	RRARROW: { latex: "\\Rightarrow", kind: "relation", commandOp: true },
	IMPLIES: { latex: "\\Rightarrow", kind: "relation", commandOp: true },
	LLARROW: { latex: "\\Leftarrow", kind: "relation", commandOp: true },
	IFF: { latex: "\\Leftrightarrow", kind: "relation", commandOp: true },
	UARROW: { latex: "\\uparrow", kind: "relation", commandOp: true },
	UPARROW: { latex: "\\uparrow", kind: "relation", commandOp: true },
	DARROW: { latex: "\\downarrow", kind: "relation", commandOp: true },
	DOWNARROW: { latex: "\\downarrow", kind: "relation", commandOp: true },
	MAPSTO: { latex: "\\mapsto", kind: "relation", commandOp: true },
	PRIME: { latex: "'", kind: "atom" },
	IN: { latex: "\\in", kind: "relation", commandOp: true },
	NOTIN: { latex: "\\notin", kind: "relation", commandOp: true },
	NI: { latex: "\\ni", kind: "relation", commandOp: true },
	OWNS: { latex: "\\ni", kind: "relation", commandOp: true },
	SUBSET: { latex: "\\subset", kind: "relation", commandOp: true },
	SUPSET: { latex: "\\supset", kind: "relation", commandOp: true },
	SUBSETEQ: { latex: "\\subseteq", kind: "relation", commandOp: true },
	SUPSETEQ: { latex: "\\supseteq", kind: "relation", commandOp: true },
	CUP: { latex: "\\cup", kind: "binary", commandOp: true },
	SMALLUNION: { latex: "\\cup", kind: "binary", commandOp: true },
	CAP: { latex: "\\cap", kind: "binary", commandOp: true },
	SMALLINTER: { latex: "\\cap", kind: "binary", commandOp: true },
	EMPTYSET: { latex: "\\emptyset", kind: "atom" },
	NOTHING: { latex: "\\emptyset", kind: "atom" },
	FORALL: { latex: "\\forall", kind: "atom" },
	EXISTS: { latex: "\\exists", kind: "atom" },
	NEG: { latex: "\\neg", kind: "prefix" },
	LNOT: { latex: "\\neg", kind: "prefix" },
	LAND: { latex: "\\land", kind: "binary", commandOp: true },
	WEDGE: { latex: "\\land", kind: "binary", commandOp: true },
	LOR: { latex: "\\lor", kind: "binary", commandOp: true },
	VEE: { latex: "\\lor", kind: "binary", commandOp: true },
	PERP: { latex: "\\perp", kind: "relation", commandOp: true },
	BOT: { latex: "\\perp", kind: "atom" },
	PARALLEL: { latex: "\\parallel", kind: "relation", commandOp: true },
	ANGLE: { latex: "\\angle", kind: "atom" },
	DEGREE: { latex: "^{\\circ}", kind: "atom" },
	CDOTS: { latex: "\\cdots", kind: "atom" },
	LDOTS: { latex: "\\ldots", kind: "atom" },
	DOTS: { latex: "\\ldots", kind: "atom" },
	VDOTS: { latex: "\\vdots", kind: "atom" },
	DDOTS: { latex: "\\ddots", kind: "atom" },
	OPLUS: { latex: "\\oplus", kind: "binary", commandOp: true },
	OTIMES: { latex: "\\otimes", kind: "binary", commandOp: true },
	CIRC: { latex: "\\circ", kind: "binary", commandOp: true },
	SMALLO: { latex: "\\circ", kind: "binary", commandOp: true },
	BULLET: { latex: "\\bullet", kind: "binary", commandOp: true },
	AST: { latex: "\\ast", kind: "binary", commandOp: true },
	STAR: { latex: "\\star", kind: "binary", commandOp: true },
	THEREFORE: { latex: "\\therefore", kind: "relation", commandOp: true },
	BECAUSE: { latex: "\\because", kind: "relation", commandOp: true },
	ALEPH: { latex: "\\aleph", kind: "atom" },
	HBAR: { latex: "\\hbar", kind: "atom" },
	ELL: { latex: "\\ell", kind: "atom" },
	LBRACE: { latex: "\\{", kind: "open" },
	RBRACE: { latex: "\\}", kind: "close" },
	VERT: { latex: "|", kind: "atom" },
	DVERT: { latex: "\\|", kind: "atom" },
	DLINE: { latex: "\\|", kind: "atom" },
	LANGLE: { latex: "\\langle", kind: "open" },
	RANGLE: { latex: "\\rangle", kind: "close" },
	LCEIL: { latex: "\\lceil", kind: "open" },
	RCEIL: { latex: "\\rceil", kind: "close" },
	LFLOOR: { latex: "\\lfloor", kind: "open" },
	RFLOOR: { latex: "\\rfloor", kind: "close" },
	BACKSLASH: { latex: "\\backslash", kind: "binary", commandOp: true },
};

const DELIMITER_KEYWORDS: Readonly<Record<string, string>> = {
	NONE: ".",
	LBRACE: "\\{",
	RBRACE: "\\}",
	VERT: "|",
	LINE: "|",
	DVERT: "\\|",
	DLINE: "\\|",
	LANGLE: "\\langle",
	RANGLE: "\\rangle",
	LCEIL: "\\lceil",
	LCEILING: "\\lceil",
	RCEIL: "\\rceil",
	RCEILING: "\\rceil",
	LFLOOR: "\\lfloor",
	RFLOOR: "\\rfloor",
	BACKSLASH: "\\backslash",
};

const INFIX_FRACTION_KEYWORDS: ReadonlySet<string> = new Set(["OVER", "ATOP", "CHOOSE"]);

const STRUCTURAL_BOUNDARY_KEYWORDS: ReadonlySet<string> = new Set([
	"OVER",
	"ATOP",
	"CHOOSE",
	"RIGHT",
	"FROM",
	"TO",
	"SUP",
	"SUB",
	"OF",
]);

function isAsciiLetter(ch: string): boolean {
	const code = ch.charCodeAt(0);
	return (code >= 65 && code <= 90) || (code >= 97 && code <= 122);
}

function isAsciiDigit(ch: string): boolean {
	const code = ch.charCodeAt(0);
	return code >= 48 && code <= 57;
}

function isWhitespace(ch: string): boolean {
	return ch === " " || ch === "\t" || ch === "\r" || ch === "\n";
}

function tokenizeHwpEquation(input: string): Token[] {
	const tokens: Token[] = [];
	let i = 0;
	const len = input.length;

	while (i < len) {
		let hadSpace = false;
		while (i < len) {
			const ws = input[i];
			if (ws !== undefined && isWhitespace(ws)) {
				hadSpace = true;
				i += 1;
			} else {
				break;
			}
		}
		if (i >= len) {
			break;
		}

		const ch = input[i];
		if (ch === undefined) {
			break;
		}

		// Quoted literal text
		if (ch === '"') {
			i += 1;
			let content = "";
			while (i < len) {
				const curr = input[i];
				if (curr === undefined) {
					break;
				}
				if (curr === "\\" && i + 1 < len && input[i + 1] === '"') {
					content += '"';
					i += 2;
					continue;
				}
				if (curr === '"') {
					i += 1;
					break;
				}
				content += curr;
				i += 1;
			}
			tokens.push({ kind: "STRING", value: content, hadSpace });
			continue;
		}

		// Multi-character symbolic operators (longest match first)
		let matchedMulti: string | null = null;
		for (const op of MULTI_CHAR_OPERATORS) {
			if (input.startsWith(op, i)) {
				matchedMulti = op;
				break;
			}
		}
		if (matchedMulti !== null) {
			tokens.push({ kind: "MULTIOP", value: matchedMulti, hadSpace });
			i += matchedMulti.length;
			continue;
		}

		// Single-character structural tokens
		if (ch === "{") {
			tokens.push({ kind: "LBRACE", value: "{", hadSpace });
			i += 1;
			continue;
		}
		if (ch === "}") {
			tokens.push({ kind: "RBRACE", value: "}", hadSpace });
			i += 1;
			continue;
		}
		if (ch === "#") {
			tokens.push({ kind: "HASH", value: "#", hadSpace });
			i += 1;
			continue;
		}
		if (ch === "&") {
			tokens.push({ kind: "AMP", value: "&", hadSpace });
			i += 1;
			continue;
		}
		if (ch === "~") {
			tokens.push({ kind: "TILDE", value: "~", hadSpace });
			i += 1;
			continue;
		}
		if (ch === "`") {
			tokens.push({ kind: "BACKTICK", value: "`", hadSpace });
			i += 1;
			continue;
		}
		if (ch === "^") {
			tokens.push({ kind: "SUP", value: "^", hadSpace });
			i += 1;
			continue;
		}
		if (ch === "_") {
			tokens.push({ kind: "SUB", value: "_", hadSpace });
			i += 1;
			continue;
		}

		// Numbers
		if (isAsciiDigit(ch)) {
			const start = i;
			i += 1;
			while (i < len) {
				const curr = input[i];
				if (curr !== undefined && isAsciiDigit(curr)) {
					i += 1;
				} else {
					break;
				}
			}
			if (
				i + 1 < len &&
				input[i] === "." &&
				input[i + 1] !== undefined &&
				isAsciiDigit(input[i + 1] as string)
			) {
				i += 1;
				while (i < len) {
					const curr = input[i];
					if (curr !== undefined && isAsciiDigit(curr)) {
						i += 1;
					} else {
						break;
					}
				}
			}
			tokens.push({ kind: "NUMBER", value: input.slice(start, i), hadSpace });
			continue;
		}

		// ASCII alphabetic words (keywords, Greek names, functions, identifiers)
		if (isAsciiLetter(ch)) {
			const start = i;
			i += 1;
			while (i < len) {
				const curr = input[i];
				if (curr !== undefined && isAsciiLetter(curr)) {
					i += 1;
				} else {
					break;
				}
			}
			tokens.push({ kind: "WORD", value: input.slice(start, i), hadSpace });
			continue;
		}

		// Any other single code point (including surrogate pairs)
		const cp = input.codePointAt(i);
		const charLen = cp !== undefined && cp > 0xffff ? 2 : 1;
		tokens.push({ kind: "SYMBOL", value: input.slice(i, i + charLen), hadSpace });
		i += charLen;
	}

	tokens.push({ kind: "EOF", value: "", hadSpace: false });
	return tokens;
}

const ENDS_WITH_COMMAND = /\\[A-Za-z]+$/;
const STARTS_WITH_ALNUM = /^[A-Za-z0-9]/;

function formatSequenceItems(items: readonly SequenceItem[]): string {
	let out = "";
	for (let i = 0; i < items.length; i += 1) {
		const item = items[i];
		if (!item || !item.latex) {
			continue;
		}
		const prev = i > 0 ? items[i - 1] : undefined;
		const next = i + 1 < items.length ? items[i + 1] : undefined;

		if (item.kind === "align") {
			out = out.trimEnd();
			if (out.length > 0) {
				out += " & ";
			} else {
				out += "& ";
			}
			continue;
		}

		if (item.kind === "space") {
			out += item.latex;
			continue;
		}

		if (item.kind === "binary" || item.kind === "relation") {
			const useSpaces =
				item.commandOp === true ||
				item.hadSpace ||
				(next !== undefined && next.hadSpace);
			if (out.length > 0 && !out.endsWith(" ")) {
				if (useSpaces || (ENDS_WITH_COMMAND.test(out) && STARTS_WITH_ALNUM.test(item.latex))) {
					out += " ";
				}
			}
			out += item.latex;
			if (next && next.kind !== "close" && next.kind !== "punct" && next.kind !== "align") {
				if (useSpaces || (ENDS_WITH_COMMAND.test(item.latex) && STARTS_WITH_ALNUM.test(next.latex))) {
					out += " ";
				}
			}
			continue;
		}

		if (item.kind === "punct") {
			out += item.latex;
			if (next && next.kind !== "close" && next.kind !== "punct") {
				out += " ";
			}
			continue;
		}

		// Atoms, bigops, prefixes, open/close delimiters
		if (out.length > 0 && !out.endsWith(" ")) {
			const prevWasTight =
				prev?.kind === "open" ||
				prev?.kind === "prefix" ||
				prev?.kind === "space" ||
				prev?.kind === "align";
			const currIsClose = item.kind === "close";

			if (ENDS_WITH_COMMAND.test(out) && STARTS_WITH_ALNUM.test(item.latex)) {
				out += " ";
			} else if (prev?.kind === "bigop" && !currIsClose && (item.kind !== "open" || item.hadSpace)) {
				out += " ";
			} else if (
				item.hadSpace &&
				!prevWasTight &&
				!currIsClose &&
				prev?.kind !== "binary" &&
				prev?.kind !== "relation"
			) {
				out += " ";
			}
		}
		out += item.latex;
	}
	return out.trim();
}

class HwpEquationParser {
	private readonly tokens: readonly Token[];
	private pos = 0;

	constructor(tokens: readonly Token[]) {
		this.tokens = tokens;
	}

	private peek(offset = 0): Token {
		const idx = this.pos + offset;
		const tok = this.tokens[idx];
		if (tok) {
			return tok;
		}
		return { kind: "EOF", value: "", hadSpace: false };
	}

	private advance(): Token {
		const tok = this.peek(0);
		if (tok.kind !== "EOF") {
			this.pos += 1;
		}
		return tok;
	}

	private isWord(tok: Token, upperKeyword: string): boolean {
		return tok.kind === "WORD" && tok.value.toUpperCase() === upperKeyword;
	}

	private isBoundaryAfterPostfixAccent(tok: Token): boolean {
		if (
			tok.kind === "EOF" ||
			tok.kind === "RBRACE" ||
			tok.kind === "HASH" ||
			tok.kind === "AMP" ||
			tok.kind === "SUP" ||
			tok.kind === "SUB" ||
			tok.kind === "MULTIOP" ||
			tok.kind === "TILDE" ||
			tok.kind === "BACKTICK"
		) {
			return true;
		}
		if (tok.kind === "SYMBOL") {
			return "+-=<>,;:*./)]|!'".includes(tok.value);
		}
		if (tok.kind === "WORD") {
			const upper = tok.value.toUpperCase();
			if (STRUCTURAL_BOUNDARY_KEYWORDS.has(upper) || upper === "PRIME") {
				return true;
			}
			const sym = SYMBOL_KEYWORDS[upper];
			if (sym && (sym.kind === "binary" || sym.kind === "relation")) {
				return true;
			}
		}
		return false;
	}

	parseTopLevel(): string {
		const lines: string[] = [];
		let hasAlignment = false;
		while (this.peek().kind !== "EOF") {
			lines.push(this.parseSequence({
				stopAtHash: true,
				onAlignment: () => { hasAlignment = true; },
			}));
			if (this.peek().kind === "HASH") {
				this.advance();
			} else {
				break;
			}
		}

		// Drop empty trailing line if input ended with a dangling `#`
		while (lines.length > 1 && (lines[lines.length - 1] ?? "").length === 0) {
			lines.pop();
		}

		if (lines.length === 0) {
			return "";
		}
		if (lines.length === 1 && !hasAlignment) {
			return tidyLatexWhitespace(lines[0] ?? "");
		}
		return tidyLatexWhitespace(`\\begin{aligned} ${lines.join(" \\\\ ")} \\end{aligned}`);
	}

	private parseSequence(options: {
		stopAtRBrace?: boolean;
		stopAtHash?: boolean;
		stopAtAmp?: boolean;
		stopAtRight?: boolean;
		onAlignment?: () => void;
	}): string {
		const items: SequenceItem[] = [];

		while (true) {
			const tok = this.peek();
			if (tok.kind === "EOF") {
				break;
			}
			if (options.stopAtRBrace && tok.kind === "RBRACE") {
				break;
			}
			if (options.stopAtHash && tok.kind === "HASH") {
				break;
			}
			if (options.stopAtAmp && tok.kind === "AMP") {
				break;
			}
			if (options.stopAtRight && this.isWord(tok, "RIGHT")) {
				break;
			}

			if (tok.kind === "AMP") {
				this.advance();
				if (options.onAlignment) {
					options.onAlignment();
					items.push({ latex: "&", kind: "align", hadSpace: tok.hadSpace });
				} else {
					items.push({ latex: "\\&", kind: "atom", hadSpace: tok.hadSpace });
				}
				continue;
			}

			if (tok.kind === "HASH") {
				this.advance();
				items.push({ latex: " \\\\ ", kind: "space", hadSpace: false });
				continue;
			}

			if (tok.kind === "TILDE") {
				this.advance();
				items.push({ latex: "\\,", kind: "space", hadSpace: false });
				continue;
			}

			if (tok.kind === "BACKTICK") {
				this.advance();
				items.push({ latex: "\\;", kind: "space", hadSpace: false });
				continue;
			}

			const prevKind = items.length > 0 ? items[items.length - 1]?.kind : undefined;
			const expectUnary =
				prevKind === undefined ||
				prevKind === "binary" ||
				prevKind === "relation" ||
				prevKind === "prefix" ||
				prevKind === "open" ||
				prevKind === "punct" ||
				prevKind === "align";

			const item = this.parseFractionTerm(expectUnary);
			if (item) {
				items.push(item);
			} else {
				// Defensive progress guarantee on unexpected boundary tokens (e.g., stray RIGHT or })
				const stray = this.advance();
				if (stray.value) {
					items.push({
						latex: normalizeMathTextToLatex(stray.value),
						kind: "atom",
						hadSpace: stray.hadSpace,
					});
				}
			}
		}

		return formatSequenceItems(items);
	}

	private parseFractionTerm(expectUnary: boolean): SequenceItem | null {
		const left = this.parseScriptTerm(expectUnary);
		if (!left) {
			return null;
		}

		let current: SequenceItem = left;
		while (this.peek().kind === "WORD") {
			const upper = this.peek().value.toUpperCase();
			if (!INFIX_FRACTION_KEYWORDS.has(upper)) {
				break;
			}
			this.advance();
			const right = this.parseScriptTerm(true);
			const rhsLatex = right ? right.latex : "";

			if (upper === "OVER") {
				current = {
					latex: `\\frac{${current.latex}}{${rhsLatex}}`,
					kind: "atom",
					hadSpace: current.hadSpace,
				};
			} else if (upper === "ATOP") {
				current = {
					latex: `{${current.latex} \\atop ${rhsLatex}}`,
					kind: "atom",
					hadSpace: current.hadSpace,
				};
			} else {
				current = {
					latex: `\\binom{${current.latex}}{${rhsLatex}}`,
					kind: "atom",
					hadSpace: current.hadSpace,
				};
			}
		}

		return current;
	}

	private parseScriptTerm(expectUnary: boolean): SequenceItem | null {
		const primary = this.parsePrimary(expectUnary);
		if (!primary) {
			return null;
		}

		// Operators, relations, punctuation, and open delimiters do not carry scripts or postfix accents.
		if (
			primary.kind === "binary" ||
			primary.kind === "relation" ||
			primary.kind === "prefix" ||
			primary.kind === "punct" ||
			primary.kind === "open"
		) {
			return {
				latex: primary.latex,
				kind: primary.kind,
				hadSpace: primary.hadSpace,
				commandOp: primary.commandOp,
			};
		}

		let base = primary.latex;
		let kind: SequenceItemKind = primary.kind;
		let wasBraced = primary.wasBraced;
		let hasSub = false;
		let hasSup = false;
		let hasFrom = false;
		let subPart = "";
		let supPart = "";
		let primes = "";

		const flushScripts = (): void => {
			if (!hasSub && !hasSup && !primes) {
				return;
			}
			const wrappedBase =
				kind === "bigop" || base.startsWith("\\left") || base.endsWith(")") || base.endsWith("]")
					? base
					: wrapScriptBase(base);
			let built = wrappedBase + primes;
			if (hasSub) {
				built += `_{${subPart}}`;
			}
			if (hasSup) {
				built += `^{${supPart}}`;
			}
			base = built;
			hasSub = false;
			hasSup = false;
			subPart = "";
			supPart = "";
			primes = "";
			wasBraced = false;
		};

		while (true) {
			const next = this.peek();

			// Postfix accents (e.g. `{x} HAT`, `x HAT + y`, `{v} VEC`)
			if (next.kind === "WORD") {
				const upper = next.value.toUpperCase();
				if (POSTFIX_ACCENT_KEYWORDS.has(upper)) {
					const afterAccent = this.peek(1);
					const treatAsPostfix =
						this.isBoundaryAfterPostfixAccent(afterAccent) ||
						(wasBraced && afterAccent.kind !== "LBRACE");
					if (treatAsPostfix) {
						this.advance();
						flushScripts();
						const cmd = ACCENT_COMMANDS[upper] ?? "\\hat";
						base = `${cmd}{${base}}`;
						wasBraced = false;
						continue;
					}
				}
			}

			// Prime suffix (`'` or `PRIME`)
			if ((next.kind === "SYMBOL" && next.value === "'") || this.isWord(next, "PRIME")) {
				this.advance();
				primes += "'";
				continue;
			}

			// Superscript (`^` or `SUP` or `TO` after a big operator / FROM clause)
			if (
				next.kind === "SUP" ||
				this.isWord(next, "SUP") ||
				(this.isWord(next, "TO") && (kind === "bigop" || hasFrom))
			) {
				this.advance();
				const operand = this.parseScriptOperand();
				if (hasSup) {
					flushScripts();
				}
				supPart = operand;
				hasSup = true;
				continue;
			}

			// Subscript (`_` or `SUB` or `FROM`)
			if (next.kind === "SUB" || this.isWord(next, "SUB") || this.isWord(next, "FROM")) {
				const isFrom = this.isWord(next, "FROM");
				this.advance();
				const operand = this.parseScriptOperand();
				if (hasSub) {
					flushScripts();
				}
				subPart = operand;
				hasSub = true;
				if (isFrom) {
					hasFrom = true;
				}
				continue;
			}

			break;
		}

		flushScripts();

		return {
			latex: base,
			kind,
			hadSpace: primary.hadSpace,
		};
	}

	private parseScriptOperand(): string {
		const tok = this.peek();
		if (tok.kind === "LBRACE") {
			this.advance();
			const content = this.parseSequence({ stopAtRBrace: true });
			if (this.peek().kind === "RBRACE") {
				this.advance();
			}
			return content;
		}

		// Handle unary sign directly after ^ or _, e.g., `x^-1` -> `x^{-1}`
		if (tok.kind === "SYMBOL" && (tok.value === "-" || tok.value === "+")) {
			this.advance();
			const inner = this.parsePrimary(true);
			return inner ? `${tok.value}${inner.latex}` : tok.value;
		}

		const atom = this.parsePrimary(true);
		return atom ? atom.latex : "";
	}

	private parseDelimiterToken(): string {
		const tok = this.peek();
		if (tok.kind === "EOF") {
			return ".";
		}
		if (tok.kind === "LBRACE") {
			this.advance();
			return "\\{";
		}
		if (tok.kind === "RBRACE") {
			this.advance();
			return "\\}";
		}
		if (tok.kind === "MULTIOP" && tok.value === "||") {
			this.advance();
			return "\\|";
		}
		if (tok.kind === "WORD") {
			const mapped = DELIMITER_KEYWORDS[tok.value.toUpperCase()];
			if (mapped !== undefined) {
				this.advance();
				return mapped;
			}
			return ".";
		}
		if (tok.kind === "SYMBOL") {
			this.advance();
			switch (tok.value) {
				case "(":
				case ")":
				case "[":
				case "]":
				case "|":
				case "/":
				case ".":
					return tok.value;
				case "<":
					return "\\langle";
				case ">":
					return "\\rangle";
				case "\\":
					return "\\backslash";
				default:
					return normalizeMathTextToLatex(tok.value) || ".";
			}
		}
		return ".";
	}

	private parseMatrixBody(env: string, arraySpec?: string): string {
		let hasBraces = false;
		if (this.peek().kind === "LBRACE") {
			this.advance();
			hasBraces = true;
		}

		const rows: string[][] = [];
		let currentRow: string[] = [];

		while (this.peek().kind !== "EOF") {
			if (hasBraces && this.peek().kind === "RBRACE") {
				break;
			}
			const cell = this.parseSequence({
				stopAtRBrace: hasBraces,
				stopAtHash: true,
				stopAtAmp: true,
			});
			currentRow.push(cell);

			if (this.peek().kind === "AMP") {
				this.advance();
				continue;
			}
			if (this.peek().kind === "HASH") {
				this.advance();
				rows.push(currentRow);
				currentRow = [];
				continue;
			}
			break;
		}

		if (currentRow.length > 0 && !(currentRow.length === 1 && currentRow[0] === "" && rows.length > 0)) {
			rows.push(currentRow);
		}

		if (hasBraces && this.peek().kind === "RBRACE") {
			this.advance();
		}

		const body = rows.map((cells) => cells.join(" & ")).join(" \\\\ ");
		if (arraySpec) {
			return `\\begin{${env}}{${arraySpec}} ${body} \\end{${env}}`;
		}
		return `\\begin{${env}} ${body} \\end{${env}}`;
	}

	private parsePrimary(expectUnary: boolean): ParsedPrimary | null {
		const tok = this.peek();

		if (tok.kind === "EOF" || tok.kind === "RBRACE" || tok.kind === "HASH" || tok.kind === "AMP") {
			return null;
		}

		// Grouped expression `{ ... }`
		if (tok.kind === "LBRACE") {
			this.advance();
			const content = this.parseSequence({ stopAtRBrace: true });
			if (this.peek().kind === "RBRACE") {
				this.advance();
			}
			return {
				latex: content,
				kind: "atom",
				wasBraced: true,
				hadSpace: tok.hadSpace,
			};
		}

		// Quoted text `"..."` -> `\text{...}`
		if (tok.kind === "STRING") {
			this.advance();
			return {
				latex: `\\text{${escapeLatexTextMode(tok.value)}}`,
				kind: "atom",
				wasBraced: false,
				hadSpace: tok.hadSpace,
			};
		}

		// Numbers
		if (tok.kind === "NUMBER") {
			this.advance();
			return {
				latex: tok.value,
				kind: "atom",
				wasBraced: false,
				hadSpace: tok.hadSpace,
			};
		}

		// Multi-character operators
		if (tok.kind === "MULTIOP") {
			this.advance();
			const mapped = MULTI_OP_TO_LATEX[tok.value];
			if (mapped) {
				return {
					latex: mapped.latex,
					kind: mapped.kind,
					wasBraced: false,
					hadSpace: tok.hadSpace,
					commandOp: mapped.kind === "binary" || mapped.kind === "relation",
				};
			}
			return {
				latex: normalizeMathTextToLatex(tok.value),
				kind: "atom",
				wasBraced: false,
				hadSpace: tok.hadSpace,
			};
		}

		// Keywords, Greek letters, functions, and identifiers
		if (tok.kind === "WORD") {
			const word = tok.value;
			const upper = word.toUpperCase();

			// Delimited group: LEFT <delim> ... RIGHT <delim>
			if (upper === "LEFT") {
				this.advance();
				const leftDelim = this.parseDelimiterToken();
				const inner = this.parseSequence({ stopAtRight: true, stopAtRBrace: true });
				let rightDelim = ".";
				if (this.isWord(this.peek(), "RIGHT")) {
					this.advance();
					rightDelim = this.parseDelimiterToken();
				}
				return {
					latex: `\\left${leftDelim} ${inner} \\right${rightDelim}`,
					kind: "atom",
					wasBraced: false,
					hadSpace: tok.hadSpace,
				};
			}

			// Radicals: `SQRT {x}`, `SQRT n OF {x}`, `SQRT {n} {x}`
			if (upper === "SQRT") {
				this.advance();
				const firstStartsBrace = this.peek().kind === "LBRACE";
				const firstArg = this.parseScriptOperand();

				if (this.isWord(this.peek(), "OF")) {
					this.advance();
					const radicand = this.parseScriptOperand();
					return {
						latex: `\\sqrt[${firstArg}]{${radicand}}`,
						kind: "atom",
						wasBraced: false,
						hadSpace: tok.hadSpace,
					};
				}

				if (firstStartsBrace && this.peek().kind === "LBRACE") {
					const radicand = this.parseScriptOperand();
					return {
						latex: `\\sqrt[${firstArg}]{${radicand}}`,
						kind: "atom",
						wasBraced: false,
						hadSpace: tok.hadSpace,
					};
				}

				return {
					latex: `\\sqrt{${firstArg}}`,
					kind: "atom",
					wasBraced: false,
					hadSpace: tok.hadSpace,
				};
			}

			// Matrices, cases, piles
			const matrixDef = MATRIX_ENVIRONMENTS[upper];
			if (matrixDef) {
				this.advance();
				return {
					latex: this.parseMatrixBody(matrixDef.env, matrixDef.arraySpec),
					kind: "atom",
					wasBraced: false,
					hadSpace: tok.hadSpace,
				};
			}

			// Prefix accents & decorations (`HAT x`, `BAR {a+b}`, `BOX {x}`, etc.)
			const accentCmd = ACCENT_COMMANDS[upper];
			if (accentCmd) {
				this.advance();
				const target = this.parseScriptOperand();
				return {
					latex: `${accentCmd}{${target}}`,
					kind: "atom",
					wasBraced: false,
					hadSpace: tok.hadSpace,
				};
			}

			// Font style directives (`RM`, `IT`, `BOLD`, ...)
			const styleCmd = STYLE_COMMANDS[upper];
			if (styleCmd) {
				this.advance();
				let target = this.parseScriptOperand();
				if (upper === "RM" && /^\\[A-Za-z]+$/.test(target)) {
					const bare = target.slice(1);
					if (FUNCTION_KEYWORDS[bare.toUpperCase()] !== undefined) {
						target = bare;
					}
				}
				return {
					latex: `${styleCmd}{${target}}`,
					kind: "atom",
					wasBraced: false,
					hadSpace: tok.hadSpace,
				};
			}

			// SCALE <percent> <expr> — unwrap scale factor cleanly
			if (upper === "SCALE" || upper === "SIZE") {
				this.advance();
				if (this.peek().kind === "NUMBER") {
					this.advance();
				}
				const target = this.parseScriptOperand();
				return {
					latex: target,
					kind: "atom",
					wasBraced: false,
					hadSpace: tok.hadSpace,
				};
			}

			// COLOR {name} {expr} or COLOR name {expr}
			if (upper === "COLOR") {
				this.advance();
				const colorName = this.parseScriptOperand().trim();
				const target = this.parseScriptOperand();
				const safeColor = /^[A-Za-z0-9#]+$/.test(colorName) ? colorName : "inherit";
				return {
					latex: target ? `\\color{${safeColor}}{${target}}` : "",
					kind: "atom",
					wasBraced: false,
					hadSpace: tok.hadSpace,
				};
			}

			// Left superscript/subscript (`LSUP`, `LSUB`)
			if (upper === "LSUP") {
				this.advance();
				const sup = this.parseScriptOperand();
				return {
					latex: `{}^{${sup}}`,
					kind: "atom",
					wasBraced: false,
					hadSpace: tok.hadSpace,
				};
			}
			if (upper === "LSUB") {
				this.advance();
				const sub = this.parseScriptOperand();
				return {
					latex: `{}_{${sub}}`,
					kind: "atom",
					wasBraced: false,
					hadSpace: tok.hadSpace,
				};
			}

			// Dual-role UNION / INTER: big operator when followed by FROM/TO, binary op otherwise
			if (upper === "UNION" || upper === "INTER") {
				this.advance();
				const next = this.peek();
				const isBig =
					this.isWord(next, "FROM") ||
					this.isWord(next, "TO") ||
					next.kind === "SUB" ||
					next.kind === "SUP";
				if (isBig) {
					return {
						latex: upper === "UNION" ? "\\bigcup" : "\\bigcap",
						kind: "bigop",
						wasBraced: false,
						hadSpace: tok.hadSpace,
					};
				}
				return {
					latex: upper === "UNION" ? "\\cup" : "\\cap",
					kind: "binary",
					wasBraced: false,
					hadSpace: tok.hadSpace,
					commandOp: true,
				};
			}

			// Big / n-ary operators (`SUM`, `INT`, `LIM`, `PROD`, ...)
			const bigOp = BIG_OPERATORS[upper];
			if (bigOp) {
				this.advance();
				return {
					latex: bigOp,
					kind: "bigop",
					wasBraced: false,
					hadSpace: tok.hadSpace,
				};
			}

			// Standalone `TO` outside bigop/FROM context -> `\to`
			if (upper === "TO") {
				this.advance();
				return {
					latex: "\\to",
					kind: "relation",
					wasBraced: false,
					hadSpace: tok.hadSpace,
					commandOp: true,
				};
			}

			// Exact-case Greek letters (`alpha` -> `\alpha`, `Delta`/`DELTA` -> `\Delta`, `phi`/`varphi`)
			const greek = GREEK_EXACT_MAP[word];
			if (greek !== undefined) {
				this.advance();
				return {
					latex: greek,
					kind: "atom",
					wasBraced: false,
					hadSpace: tok.hadSpace,
				};
			}

			// Exact-case `Pr`
			if (word === "Pr") {
				this.advance();
				return {
					latex: "\\Pr",
					kind: "atom",
					wasBraced: false,
					hadSpace: tok.hadSpace,
				};
			}

			// Standard functions (`sin`, `cos`, `log`, `ln`, `max`, `min`, ...)
			const fnLatex = FUNCTION_KEYWORDS[upper];
			if (fnLatex) {
				this.advance();
				return {
					latex: fnLatex,
					kind: upper === "MAX" || upper === "MIN" ? "bigop" : "atom",
					wasBraced: false,
					hadSpace: tok.hadSpace,
				};
			}

			// Partial differential operator (`PARTIAL f OVER PARTIAL x` -> `\frac{\partial f}{\partial x}`)
			if (upper === "PARTIAL") {
				this.advance();
				const next = this.peek();
				if (next.kind === "WORD") {
					const nextUpper = next.value.toUpperCase();
					const isPlainOperand =
						!STRUCTURAL_BOUNDARY_KEYWORDS.has(nextUpper) &&
						!POSTFIX_ACCENT_KEYWORDS.has(nextUpper) &&
						BIG_OPERATORS[nextUpper] === undefined &&
						MATRIX_ENVIRONMENTS[nextUpper] === undefined &&
						SYMBOL_KEYWORDS[nextUpper] === undefined &&
						nextUpper !== "LEFT";
					if (isPlainOperand) {
						const operand = this.parsePrimary(true);
						if (operand) {
							return {
								latex: `\\partial ${operand.latex}`,
								kind: "atom",
								wasBraced: false,
								hadSpace: tok.hadSpace,
							};
						}
					}
				}
				return {
					latex: "\\partial",
					kind: "atom",
					wasBraced: false,
					hadSpace: tok.hadSpace,
				};
			}

			// Special Hancom symbol keywords (`INF`, `TIMES`, `CDOT`, `NABLA`, ...)
			const sym = SYMBOL_KEYWORDS[upper];
			if (sym) {
				this.advance();
				return {
					latex: sym.latex,
					kind: sym.kind,
					wasBraced: false,
					hadSpace: tok.hadSpace,
					commandOp: sym.commandOp,
				};
			}

			// Ordinary identifier / variable run (e.g., `x`, `dx`, `ac`)
			this.advance();
			return {
				latex: word,
				kind: "atom",
				wasBraced: false,
				hadSpace: tok.hadSpace,
			};
		}

		// Single symbols and punctuation
		if (tok.kind === "SYMBOL") {
			this.advance();
			const ch = tok.value;

			if (ch === "+" || ch === "-") {
				return {
					latex: ch,
					kind: expectUnary ? "prefix" : "binary",
					wasBraced: false,
					hadSpace: tok.hadSpace,
				};
			}
			if (ch === "=" || ch === "<" || ch === ">") {
				return {
					latex: ch,
					kind: "relation",
					wasBraced: false,
					hadSpace: tok.hadSpace,
				};
			}
			if (ch === "*" || ch === "/") {
				return {
					latex: ch,
					kind: "binary",
					wasBraced: false,
					hadSpace: tok.hadSpace,
				};
			}
			if (ch === "(" || ch === "[") {
				return {
					latex: ch,
					kind: "open",
					wasBraced: false,
					hadSpace: tok.hadSpace,
				};
			}
			if (ch === ")" || ch === "]") {
				return {
					latex: ch,
					kind: "close",
					wasBraced: false,
					hadSpace: tok.hadSpace,
				};
			}
			if (ch === "," || ch === ";") {
				return {
					latex: ch,
					kind: "punct",
					wasBraced: false,
					hadSpace: tok.hadSpace,
				};
			}

			return {
				latex: normalizeMathTextToLatex(ch),
				kind: "atom",
				wasBraced: false,
				hadSpace: tok.hadSpace,
			};
		}

		// Stray `^` or `_` without a preceding base
		if (tok.kind === "SUP" || tok.kind === "SUB") {
			this.advance();
			const operand = this.parseScriptOperand();
			return {
				latex: tok.kind === "SUP" ? `{}^{${operand}}` : `{}_{${operand}}`,
				kind: "atom",
				wasBraced: false,
				hadSpace: tok.hadSpace,
			};
		}

		return null;
	}
}

/**
 * Converts a Hancom HWP / HWPX Equation script into clean LaTeX.
 */
export function hwpEquationToLatex(script: string): string {
	const trimmed = script.trim();
	if (!trimmed) {
		return "";
	}
	const tokens = tokenizeHwpEquation(trimmed);
	const parser = new HwpEquationParser(tokens);
	return parser.parseTopLevel();
}
