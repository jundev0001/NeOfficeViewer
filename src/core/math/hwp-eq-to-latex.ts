import {
	endsWithLatexCommand,
	escapeLatexTextMode,
	isAlnumCode,
	normalizeMathTextToLatex,
	tidyLatexWhitespace,
	wrapScriptBase,
} from "./latex-utils";

const TK = {
	LBRACE: 0, RBRACE: 1, HASH: 2, AMP: 3, TILDE: 4, BACKTICK: 5, SUP: 6, SUB: 7,
	STRING: 8, NUMBER: 9, WORD: 10, MULTIOP: 11, SYMBOL: 12, EOF: 13,
} as const;
type TokenKind = (typeof TK)[keyof typeof TK];

interface Token { kind: TokenKind; value: string; upper: string; hadSpace: boolean; }
type SeqKind = "atom" | "bigop" | "binary" | "relation" | "prefix" | "punct" | "space" | "open" | "close" | "align";
interface SeqItem { latex: string; kind: SeqKind; hadSpace: boolean; commandOp?: boolean; wasBraced?: boolean; }

const EOF_TOKEN: Token = { kind: TK.EOF, value: "", upper: "", hadSpace: false };
const nullObj = <T>(): Record<string, T> => Object.create(null) as Record<string, T>;

const MULTI_OP_MAP: Record<string, { latex: string; kind: SeqKind }> = Object.assign(nullObj<{ latex: string; kind: SeqKind }>(), {
	"<=>": { latex: "\\Leftrightarrow", kind: "relation" }, "<->": { latex: "\\leftrightarrow", kind: "relation" },
	"...": { latex: "\\ldots", kind: "atom" }, "+-": { latex: "\\pm", kind: "binary" }, "-+": { latex: "\\mp", kind: "binary" },
	"!=": { latex: "\\neq", kind: "relation" }, "<=": { latex: "\\leq", kind: "relation" }, ">=": { latex: "\\geq", kind: "relation" },
	"->": { latex: "\\to", kind: "relation" }, "<-": { latex: "\\leftarrow", kind: "relation" }, "=>": { latex: "\\Rightarrow", kind: "relation" },
	"<<": { latex: "\\ll", kind: "relation" }, ">>": { latex: "\\gg", kind: "relation" }, "==": { latex: "\\equiv", kind: "relation" },
	"~=": { latex: "\\cong", kind: "relation" }, "=~": { latex: "\\cong", kind: "relation" },
	"~~": { latex: "\\approx", kind: "relation" }, "||": { latex: "\\|", kind: "atom" },
});

// Unified keyword table tags
const W_SPECIAL = 1, W_MATRIX = 2, W_ACCENT = 3, W_STYLE = 4, W_BIGOP = 5, W_FN = 6, W_SYM = 7, W_GREEK = 8;
interface WordEntry { tag: number; latex: string; kind?: SeqKind; spec?: string; cmd?: boolean; postfix?: boolean; }

const WORDS = nullObj<WordEntry>();
const GREEK = nullObj<string>();
const FUNCTIONS = nullObj<string>();
const DELIMS = nullObj<string>();

GREEK.omicron = "o";
WORDS.OMICRON = { tag: W_GREEK, latex: "" };
for (const g of "alpha beta gamma delta epsilon varepsilon zeta eta theta vartheta iota kappa varkappa lambda mu nu xi pi varpi rho varrho sigma varsigma tau upsilon phi varphi chi psi omega".split(" ")) {
	GREEK[g] = `\\${g}`;
	WORDS[g.toUpperCase()] = { tag: W_GREEK, latex: "" };
}
for (const g of "Gamma Delta Theta Lambda Xi Pi Sigma Upsilon Phi Psi Omega".split(" ")) {
	GREEK[g] = GREEK[g.toUpperCase()] = `\\${g}`;
	WORDS[g.toUpperCase()] = { tag: W_GREEK, latex: "" };
}
for (const p of "Alpha:A Beta:B Epsilon:E Zeta:Z Eta:H Iota:I Kappa:K Mu:M Nu:N Omicron:O Rho:P Tau:T Chi:X".split(" ")) {
	const [k, v] = p.split(":");
	if (k && v) { GREEK[k] = GREEK[k.toUpperCase()] = v; WORDS[k.toUpperCase()] = { tag: W_GREEK, latex: "" }; }
}

const addKV = (spec: string, fn: (k: string, v: string) => void): void => {
	for (const pair of spec.split(" ")) {
		const idx = pair.indexOf(":");
		if (idx > 0) fn(pair.slice(0, idx), pair.slice(idx + 1));
	}
};

addKV(
	"SUM:\\sum SMALLSUM:\\sum PROD:\\prod SMALLPROD:\\prod COPROD:\\coprod INT:\\int SMALLINT:\\int DINT:\\iint TINT:\\iiint OINT:\\oint ODINT:\\oiint OTINT:\\oiiint BIGCUP:\\bigcup BIGUNION:\\bigcup BIGCAP:\\bigcap BIGINTER:\\bigcap BIGVEE:\\bigvee BIGOR:\\bigvee BIGWEDGE:\\bigwedge BIGAND:\\bigwedge BIGOPLUS:\\bigoplus BIGOTIMES:\\bigotimes LIM:\\lim LIMSUP:\\limsup LIMINF:\\liminf",
	(k, v) => { WORDS[k] = { tag: W_BIGOP, latex: v }; }
);
addKV(
	"MATRIX:matrix PMATRIX:pmatrix BMATRIX:bmatrix DMATRIX:vmatrix VMATRIX:vmatrix CASES:cases EQALIGN:aligned PILE:array,c LPILE:array,l CPILE:array,c RPILE:array,r",
	(k, v) => { const [env, spec] = v.split(","); WORDS[k] = { tag: W_MATRIX, latex: env ?? v, spec }; }
);
const POSTFIX_SET = new Set("HAT CHECK TILDE ACUTE GRAVE DOT DDOT BAR VEC DYAD UNDER ARCH".split(" "));
addKV(
	"HAT:\\hat CHECK:\\check TILDE:\\tilde ACUTE:\\acute GRAVE:\\grave DOT:\\dot DDOT:\\ddot BAR:\\bar VEC:\\vec DYAD:\\overleftrightarrow UNDER:\\underline ARCH:\\overset{\\frown} OVERLINE:\\overline UNDERLINE:\\underline OVERBRACE:\\overbrace UNDERBRACE:\\underbrace BOX:\\boxed",
	(k, v) => { WORDS[k] = { tag: W_ACCENT, latex: v, postfix: POSTFIX_SET.has(k) }; }
);
addKV("RM:\\mathrm IT:\\mathit BOLD:\\mathbf SF:\\mathsf TT:\\mathtt CAL:\\mathcal BB:\\mathbb", (k, v) => {
	WORDS[k] = { tag: W_STYLE, latex: v };
});
FUNCTIONS.MOD = "\\bmod";
WORDS.MOD = { tag: W_FN, latex: "\\bmod", kind: "atom" };
for (const f of "SIN COS TAN COT SEC CSC ARCSIN ARCCOS ARCTAN SINH COSH TANH COTH LN LOG EXP MAX MIN DET DIM KER HOM DEG GCD ARG".split(" ")) {
	const l = `\\${f.toLowerCase()}`;
	FUNCTIONS[f] = l;
	WORDS[f] = { tag: W_FN, latex: l, kind: f === "MAX" || f === "MIN" ? "bigop" : "atom" };
}
addKV(
	"INF:\\infty INFTY:\\infty NABLA:\\nabla DEL:\\nabla PRIME:' EMPTYSET:\\emptyset NOTHING:\\emptyset FORALL:\\forall EXISTS:\\exists BOT:\\perp ANGLE:\\angle DEGREE:^{\\circ} CDOTS:\\cdots LDOTS:\\ldots DOTS:\\ldots VDOTS:\\vdots DDOTS:\\ddots ALEPH:\\aleph HBAR:\\hbar ELL:\\ell VERT:| DVERT:\\| DLINE:\\|",
	(k, v) => { WORDS[k] = { tag: W_SYM, latex: v, kind: "atom" }; }
);
addKV(
	"TIMES:\\times CDOT:\\cdot DIV:\\div DIVIDE:\\div PM:\\pm PLUSMINUS:\\pm MP:\\mp MINUSPLUS:\\mp CUP:\\cup SMALLUNION:\\cup CAP:\\cap SMALLINTER:\\cap LAND:\\land WEDGE:\\land LOR:\\lor VEE:\\lor OPLUS:\\oplus OTIMES:\\otimes CIRC:\\circ SMALLO:\\circ BULLET:\\bullet AST:\\ast STAR:\\star BACKSLASH:\\backslash",
	(k, v) => { WORDS[k] = { tag: W_SYM, latex: v, kind: "binary", cmd: true }; }
);
addKV(
	"LEQ:\\leq LE:\\leq GEQ:\\geq GE:\\geq NEQ:\\neq NE:\\neq APPROX:\\approx EQUIV:\\equiv SIM:\\sim SIMEQ:\\simeq CONG:\\cong PROPTO:\\propto RARROW:\\to RIGHTARROW:\\to LARROW:\\leftarrow LEFTARROW:\\leftarrow LRARROW:\\leftrightarrow LEFTRIGHTARROW:\\leftrightarrow RRARROW:\\Rightarrow IMPLIES:\\Rightarrow LLARROW:\\Leftarrow IFF:\\Leftrightarrow UARROW:\\uparrow UPARROW:\\uparrow DARROW:\\downarrow DOWNARROW:\\downarrow MAPSTO:\\mapsto IN:\\in NOTIN:\\notin NI:\\ni OWNS:\\ni SUBSET:\\subset SUPSET:\\supset SUBSETEQ:\\subseteq SUPSETEQ:\\supseteq PERP:\\perp PARALLEL:\\parallel THEREFORE:\\therefore BECAUSE:\\because",
	(k, v) => { WORDS[k] = { tag: W_SYM, latex: v, kind: "relation", cmd: true }; }
);
addKV("NEG:\\neg LNOT:\\neg", (k, v) => { WORDS[k] = { tag: W_SYM, latex: v, kind: "prefix" }; });
addKV("LBRACE:\\{ LANGLE:\\langle LCEIL:\\lceil LFLOOR:\\lfloor", (k, v) => { WORDS[k] = { tag: W_SYM, latex: v, kind: "open" }; });
addKV("RBRACE:\\} RANGLE:\\rangle RCEIL:\\rceil RFLOOR:\\rfloor", (k, v) => { WORDS[k] = { tag: W_SYM, latex: v, kind: "close" }; });
for (const s of "LEFT SQRT SCALE SIZE COLOR LSUP LSUB UNION INTER TO PARTIAL PR".split(" ")) {
	WORDS[s] = { tag: W_SPECIAL, latex: s };
}
addKV(
	"NONE:. LBRACE:\\{ RBRACE:\\} VERT:| LINE:| DVERT:\\| DLINE:\\| LANGLE:\\langle RANGLE:\\rangle LCEIL:\\lceil LCEILING:\\lceil RCEIL:\\rceil RCEILING:\\rceil LFLOOR:\\lfloor RFLOOR:\\rfloor BACKSLASH:\\backslash",
	(k, v) => { DELIMS[k] = v; }
);

const BOUNDARY_KW = new Set("OVER ATOP CHOOSE RIGHT FROM TO SUP SUB OF".split(" "));
const SCRIPT_KW = new Set([...POSTFIX_SET, "PRIME", "SUP", "SUB", "FROM", "TO"]);

function matchMultiOp(s: string, i: number, c: number): string | null {
	const c1 = s.charCodeAt(i + 1);
	if (c === 60) return c1 === 61 ? (s.charCodeAt(i + 2) === 62 ? "<=>" : "<=") : c1 === 45 ? (s.charCodeAt(i + 2) === 62 ? "<->" : "<-") : c1 === 60 ? "<<" : null;
	if (c === 62) return c1 === 61 ? ">=" : c1 === 62 ? ">>" : null;
	if (c === 43) return c1 === 45 ? "+-" : null;
	if (c === 45) return c1 === 43 ? "-+" : c1 === 62 ? "->" : null;
	if (c === 61) return c1 === 62 ? "=>" : c1 === 61 ? "==" : c1 === 126 ? "=~" : null;
	if (c === 33) return c1 === 61 ? "!=" : null;
	if (c === 126) return c1 === 61 ? "~=" : c1 === 126 ? "~~" : null;
	if (c === 124) return c1 === 124 ? "||" : null;
	if (c === 46) return c1 === 46 && s.charCodeAt(i + 2) === 46 ? "..." : null;
	return null;
}

const SINGLE_TK: Readonly<Record<number, TokenKind>> = {
	123: TK.LBRACE, 125: TK.RBRACE, 35: TK.HASH, 38: TK.AMP,
	126: TK.TILDE, 96: TK.BACKTICK, 94: TK.SUP, 95: TK.SUB,
};

function tokenize(input: string): Token[] {
	const tokens: Token[] = [];
	const len = input.length;
	let i = 0;
	while (i < len) {
		let hadSpace = false;
		while (i < len) {
			const w = input.charCodeAt(i);
			if (w === 32 || w === 9 || w === 10 || w === 13) { hadSpace = true; i += 1; } else break;
		}
		if (i >= len) break;
		const c = input.charCodeAt(i);
		if ((c >= 65 && c <= 90) || (c >= 97 && c <= 122)) {
			const start = i;
			i += 1;
			while (i < len) {
				const k = input.charCodeAt(i);
				if ((k >= 65 && k <= 90) || (k >= 97 && k <= 122)) i += 1;
				else break;
			}
			const val = input.slice(start, i);
			tokens.push({ kind: TK.WORD, value: val, upper: val.length > 1 ? val.toUpperCase() : val, hadSpace });
			continue;
		}
		if (c >= 48 && c <= 57) {
			const start = i;
			i += 1;
			while (i < len && input.charCodeAt(i) >= 48 && input.charCodeAt(i) <= 57) i += 1;
			if (i + 1 < len && input.charCodeAt(i) === 46 && input.charCodeAt(i + 1) >= 48 && input.charCodeAt(i + 1) <= 57) {
				i += 1;
				while (i < len && input.charCodeAt(i) >= 48 && input.charCodeAt(i) <= 57) i += 1;
			}
			tokens.push({ kind: TK.NUMBER, value: input.slice(start, i), upper: "", hadSpace });
			continue;
		}
		if (c === 34) {
			i += 1;
			let content = "";
			while (i < len) {
				const cur = input.charCodeAt(i);
				if (cur === 92 && i + 1 < len && input.charCodeAt(i + 1) === 34) { content += '"'; i += 2; }
				else if (cur === 34) { i += 1; break; }
				else { content += input[i] ?? ""; i += 1; }
			}
			tokens.push({ kind: TK.STRING, value: content, upper: "", hadSpace });
			continue;
		}
		const multi = matchMultiOp(input, i, c);
		if (multi !== null) {
			tokens.push({ kind: TK.MULTIOP, value: multi, upper: "", hadSpace });
			i += multi.length;
			continue;
		}
		const sk = SINGLE_TK[c];
		if (sk !== undefined) {
			tokens.push({ kind: sk, value: input[i] ?? "", upper: "", hadSpace });
			i += 1;
			continue;
		}
		const charLen = c >= 0xd800 && c <= 0xdbff && i + 1 < len ? 2 : 1;
		tokens.push({ kind: TK.SYMBOL, value: input.slice(i, i + charLen), upper: "", hadSpace });
		i += charLen;
	}
	tokens.push(EOF_TOKEN);
	return tokens;
}

function formatSeq(items: readonly SeqItem[]): string {
	let out = "";
	for (let i = 0; i < items.length; i += 1) {
		const item = items[i];
		if (!item || !item.latex) continue;
		const prev = i > 0 ? items[i - 1] : undefined;
		const next = i + 1 < items.length ? items[i + 1] : undefined;
		if (item.kind === "align") {
			out = out.trimEnd();
			out += out.length > 0 ? " & " : "& ";
			continue;
		}
		if (item.kind === "space") { out += item.latex; continue; }
		if (item.kind === "binary" || item.kind === "relation") {
			const spaced = item.commandOp === true || item.hadSpace || next?.hadSpace === true;
			if (out.length > 0 && out.charCodeAt(out.length - 1) !== 32 && (spaced || (isAlnumCode(item.latex.charCodeAt(0)) && endsWithLatexCommand(out)))) out += " ";
			out += item.latex;
			if (next && next.kind !== "close" && next.kind !== "punct" && next.kind !== "align" && (spaced || (next.latex.length > 0 && isAlnumCode(next.latex.charCodeAt(0)) && endsWithLatexCommand(item.latex)))) out += " ";
			continue;
		}
		if (item.kind === "punct") {
			out += item.latex;
			if (next && next.kind !== "close" && next.kind !== "punct") out += " ";
			continue;
		}
		if (out.length > 0 && out.charCodeAt(out.length - 1) !== 32) {
			const prevTight = prev?.kind === "open" || prev?.kind === "prefix" || prev?.kind === "space" || prev?.kind === "align";
			const currClose = item.kind === "close";
			if (
				(isAlnumCode(item.latex.charCodeAt(0)) && endsWithLatexCommand(out)) ||
				(prev?.kind === "bigop" && !currClose && (item.kind !== "open" || item.hadSpace)) ||
				(item.hadSpace && !prevTight && !currClose && prev?.kind !== "binary" && prev?.kind !== "relation")
			) out += " ";
		}
		out += item.latex;
	}
	return out.trim();
}

function attachScripts(base: string, kind: SeqKind, primes: string, sub: string, hasSub: boolean, sup: string, hasSup: boolean): string {
	const wb = kind === "bigop" || base.startsWith("\\left") || base.endsWith(")") || base.endsWith("]") ? base : wrapScriptBase(base);
	return wb + primes + (hasSub ? `_{${sub}}` : "") + (hasSup ? `^{${sup}}` : "");
}

const MAX_HWP_PARSE_DEPTH = 150;

class HwpEqParser {
	private pos = 0;
	private depth = 0;
	private hasAlign = false;
	constructor(private readonly tokens: readonly Token[]) {}

	private peek(offset = 0): Token { return this.tokens[this.pos + offset] ?? EOF_TOKEN; }
	private next(): Token { const t = this.tokens[this.pos] ?? EOF_TOKEN; if (t.kind !== TK.EOF) this.pos += 1; return t; }
	private isWord(t: Token, upper: string): boolean { return t.kind === TK.WORD && t.upper === upper; }

	private isPostfixBoundary(t: Token): boolean {
		if (t.kind !== TK.WORD && t.kind !== TK.SYMBOL && t.kind !== TK.LBRACE && t.kind !== TK.STRING && t.kind !== TK.NUMBER) return true;
		if (t.kind === TK.SYMBOL) return "+-=<>,;:*./)]|!'".includes(t.value);
		if (t.kind === TK.WORD) {
			if (BOUNDARY_KW.has(t.upper) || t.upper === "PRIME") return true;
			const w = WORDS[t.upper];
			return w?.tag === W_SYM && (w.kind === "binary" || w.kind === "relation");
		}
		return false;
	}

	parseTopLevel(): string {
		const lines: string[] = [];
		while (this.peek().kind !== TK.EOF) {
			lines.push(this.parseSeq(false, true, false, false, true));
			if (this.peek().kind === TK.HASH) this.next(); else break;
		}
		while (lines.length > 1 && !lines[lines.length - 1]) lines.pop();
		if (lines.length === 0) return "";
		if (lines.length === 1 && !this.hasAlign) return tidyLatexWhitespace(lines[0] ?? "");
		return tidyLatexWhitespace(`\\begin{aligned} ${lines.join(" \\\\ ")} \\end{aligned}`);
	}

	private parseSeq(stopRBrace: boolean, stopHash: boolean, stopAmp: boolean, stopRight: boolean, trackAlign: boolean): string {
		const items: SeqItem[] = [];
		while (true) {
			const tok = this.peek();
			if (
				tok.kind === TK.EOF ||
				(stopRBrace && tok.kind === TK.RBRACE) ||
				(stopHash && tok.kind === TK.HASH) ||
				(stopAmp && tok.kind === TK.AMP) ||
				(stopRight && tok.kind === TK.WORD && tok.upper === "RIGHT")
			) break;
			if (tok.kind === TK.AMP) {
				this.next();
				if (trackAlign) { this.hasAlign = true; items.push({ latex: "&", kind: "align", hadSpace: tok.hadSpace }); }
				else items.push({ latex: "\\&", kind: "atom", hadSpace: tok.hadSpace });
				continue;
			}
			if (tok.kind === TK.HASH) { this.next(); items.push({ latex: " \\\\ ", kind: "space", hadSpace: false }); continue; }
			if (tok.kind === TK.TILDE) { this.next(); items.push({ latex: "\\,", kind: "space", hadSpace: false }); continue; }
			if (tok.kind === TK.BACKTICK) { this.next(); items.push({ latex: "\\;", kind: "space", hadSpace: false }); continue; }

			const pk = items[items.length - 1]?.kind;
			const unary = !pk || pk === "binary" || pk === "relation" || pk === "prefix" || pk === "open" || pk === "punct" || pk === "align";
			const item = this.parseFrac(unary);
			if (item) items.push(item);
			else {
				const stray = this.next();
				if (stray.value) items.push({ latex: normalizeMathTextToLatex(stray.value), kind: "atom", hadSpace: stray.hadSpace });
			}
		}
		return formatSeq(items);
	}

	private parseFrac(unary: boolean): SeqItem | null {
		let cur: SeqItem | null = this.parseScript(unary);
		if (!cur) return null;
		while (this.peek().kind === TK.WORD) {
			const u = this.peek().upper;
			if (u !== "OVER" && u !== "ATOP" && u !== "CHOOSE") break;
			this.next();
			const rhs = this.parseScript(true)?.latex ?? "";
			const latex: string = u === "OVER" ? `\\frac{${cur.latex}}{${rhs}}` : u === "ATOP" ? `{${cur.latex} \\atop ${rhs}}` : `\\binom{${cur.latex}}{${rhs}}`;
			cur = { latex, kind: "atom", hadSpace: cur.hadSpace };
		}
		return cur;
	}

	private parseScript(unary: boolean): SeqItem | null {
		const p = this.parsePrimary(unary);
		if (!p) return null;
		if (p.kind === "binary" || p.kind === "relation" || p.kind === "prefix" || p.kind === "punct" || p.kind === "open") return p;
		const firstNext = this.peek();
		if (
			firstNext.kind !== TK.SUP && firstNext.kind !== TK.SUB &&
			!(firstNext.kind === TK.SYMBOL && firstNext.value === "'") &&
			!(firstNext.kind === TK.WORD && SCRIPT_KW.has(firstNext.upper))
		) return p;

		let base = p.latex;
		let braced = Boolean(p.wasBraced);
		let hasSub = false, hasSup = false, hasFrom = false;
		let sub = "", sup = "", primes = "";

		while (true) {
			const nxt = this.peek();
			if (nxt.kind === TK.WORD && POSTFIX_SET.has(nxt.upper)) {
				const after = this.peek(1);
				if (this.isPostfixBoundary(after) || (braced && after.kind !== TK.LBRACE)) {
					this.next();
					if (hasSub || hasSup || primes) {
						base = attachScripts(base, p.kind, primes, sub, hasSub, sup, hasSup);
						hasSub = hasSup = false; sub = sup = primes = "";
					}
					base = `${WORDS[nxt.upper]?.latex ?? "\\hat"}{${base}}`;
					braced = false;
					continue;
				}
			}
			if ((nxt.kind === TK.SYMBOL && nxt.value === "'") || this.isWord(nxt, "PRIME")) {
				this.next(); primes += "'"; continue;
			}
			if (nxt.kind === TK.SUP || this.isWord(nxt, "SUP") || (this.isWord(nxt, "TO") && (p.kind === "bigop" || hasFrom))) {
				this.next();
				const op = this.parseOperand();
				if (hasSup) { base = attachScripts(base, p.kind, primes, sub, hasSub, sup, hasSup); hasSub = hasSup = braced = false; sub = sup = primes = ""; }
				sup = op; hasSup = true; continue;
			}
			if (nxt.kind === TK.SUB || this.isWord(nxt, "SUB") || this.isWord(nxt, "FROM")) {
				const isFrom = this.isWord(nxt, "FROM");
				this.next();
				const op = this.parseOperand();
				if (hasSub) { base = attachScripts(base, p.kind, primes, sub, hasSub, sup, hasSup); hasSub = hasSup = braced = false; sub = sup = primes = ""; }
				sub = op; hasSub = true; if (isFrom) hasFrom = true; continue;
			}
			break;
		}
		if (hasSub || hasSup || primes) base = attachScripts(base, p.kind, primes, sub, hasSub, sup, hasSup);
		p.latex = base;
		return p;
	}

	private parseOperand(): string {
		if (this.depth >= MAX_HWP_PARSE_DEPTH) return "";
		const tok = this.peek();
		if (tok.kind === TK.LBRACE) {
			this.next();
			const content = this.parseSeq(true, false, false, false, false);
			if (this.peek().kind === TK.RBRACE) this.next();
			return content;
		}
		if (tok.kind === TK.SYMBOL && (tok.value === "-" || tok.value === "+")) {
			this.next();
			const inner = this.parsePrimary(true);
			return inner ? `${tok.value}${inner.latex}` : tok.value;
		}
		return this.parsePrimary(true)?.latex ?? "";
	}

	private parseDelim(): string {
		const tok = this.peek();
		if (tok.kind === TK.LBRACE) { this.next(); return "\\{"; }
		if (tok.kind === TK.RBRACE) { this.next(); return "\\}"; }
		if (tok.kind === TK.MULTIOP && tok.value === "||") { this.next(); return "\\|"; }
		if (tok.kind === TK.WORD) {
			const m = DELIMS[tok.upper];
			if (m !== undefined) { this.next(); return m; }
			return ".";
		}
		if (tok.kind === TK.SYMBOL) {
			this.next();
			const v = tok.value;
			if ("()[]|/.".includes(v)) return v;
			if (v === "<") return "\\langle";
			if (v === ">") return "\\rangle";
			if (v === "\\") return "\\backslash";
			return normalizeMathTextToLatex(v) || ".";
		}
		return ".";
	}

	private parseMatrix(env: string, spec?: string): string {
		if (this.depth >= MAX_HWP_PARSE_DEPTH) return "";
		const braced = this.peek().kind === TK.LBRACE;
		if (braced) this.next();
		const rows: string[][] = [];
		let row: string[] = [];
		while (this.peek().kind !== TK.EOF && !(braced && this.peek().kind === TK.RBRACE)) {
			row.push(this.parseSeq(braced, true, true, false, false));
			if (this.peek().kind === TK.AMP) { this.next(); continue; }
			if (this.peek().kind === TK.HASH) { this.next(); rows.push(row); row = []; continue; }
			break;
		}
		if (row.length > 0 && !(row.length === 1 && row[0] === "" && rows.length > 0)) rows.push(row);
		if (braced && this.peek().kind === TK.RBRACE) this.next();
		const body = rows.map((r) => r.join(" & ")).join(" \\\\ ");
		return spec ? `\\begin{${env}}{${spec}} ${body} \\end{${env}}` : `\\begin{${env}} ${body} \\end{${env}}`;
	}

	private parsePrimary(unary: boolean): SeqItem | null {
		if (this.depth >= MAX_HWP_PARSE_DEPTH) return null;
		this.depth += 1;
		try {
			return this.parsePrimaryInner(unary);
		} finally {
			this.depth -= 1;
		}
	}

	private parsePrimaryInner(unary: boolean): SeqItem | null {
		const tok = this.peek();
		const k = tok.kind;
		if (k === TK.EOF || k === TK.RBRACE || k === TK.HASH || k === TK.AMP) return null;
		const sp = tok.hadSpace;

		if (k === TK.WORD) {
			this.next();
			const w = tok.value;
			if (w.length === 1) return { latex: w, kind: "atom", hadSpace: sp };
			const u = tok.upper;
			const def = WORDS[u];
			if (!def) return { latex: w, kind: "atom", hadSpace: sp };
			if (def.tag === W_GREEK) return { latex: GREEK[w] ?? w, kind: "atom", hadSpace: sp };
			if (def.tag === W_BIGOP) return { latex: def.latex, kind: "bigop", hadSpace: sp };
			if (def.tag === W_FN) return { latex: def.latex, kind: def.kind ?? "atom", hadSpace: sp };
			if (def.tag === W_SYM) return { latex: def.latex, kind: def.kind ?? "atom", hadSpace: sp, commandOp: def.cmd };
			if (def.tag === W_MATRIX) return { latex: this.parseMatrix(def.latex, def.spec), kind: "atom", hadSpace: sp };
			if (def.tag === W_ACCENT) return { latex: `${def.latex}{${this.parseOperand()}}`, kind: "atom", hadSpace: sp };
			if (def.tag === W_STYLE) {
				let target = this.parseOperand();
				if (u === "RM" && target.charCodeAt(0) === 92 && FUNCTIONS[target.slice(1).toUpperCase()] !== undefined) target = target.slice(1);
				return { latex: `${def.latex}{${target}}`, kind: "atom", hadSpace: sp };
			}
			// Special keywords
			if (u === "LEFT") {
				const l = this.parseDelim();
				const inner = this.parseSeq(true, false, false, true, false);
				let r = ".";
				if (this.isWord(this.peek(), "RIGHT")) { this.next(); r = this.parseDelim(); }
				return { latex: `\\left${l} ${inner} \\right${r}`, kind: "atom", hadSpace: sp };
			}
			if (u === "SQRT") {
				const bracedFirst = this.peek().kind === TK.LBRACE;
				const first = this.parseOperand();
				if (this.isWord(this.peek(), "OF")) { this.next(); return { latex: `\\sqrt[${first}]{${this.parseOperand()}}`, kind: "atom", hadSpace: sp }; }
				if (bracedFirst && this.peek().kind === TK.LBRACE) return { latex: `\\sqrt[${first}]{${this.parseOperand()}}`, kind: "atom", hadSpace: sp };
				return { latex: `\\sqrt{${first}}`, kind: "atom", hadSpace: sp };
			}
			if (u === "SCALE" || u === "SIZE") { if (this.peek().kind === TK.NUMBER) this.next(); return { latex: this.parseOperand(), kind: "atom", hadSpace: sp }; }
			if (u === "COLOR") {
				const name = this.parseOperand().trim();
				const target = this.parseOperand();
				return { latex: target ? `\\color{${/^[A-Za-z0-9#]+$/.test(name) ? name : "inherit"}}{${target}}` : "", kind: "atom", hadSpace: sp };
			}
			if (u === "LSUP") return { latex: `{}^{${this.parseOperand()}}`, kind: "atom", hadSpace: sp };
			if (u === "LSUB") return { latex: `{}_{${this.parseOperand()}}`, kind: "atom", hadSpace: sp };
			if (u === "UNION" || u === "INTER") {
				const nxt = this.peek();
				const big = this.isWord(nxt, "FROM") || this.isWord(nxt, "TO") || nxt.kind === TK.SUB || nxt.kind === TK.SUP;
				return big
					? { latex: u === "UNION" ? "\\bigcup" : "\\bigcap", kind: "bigop", hadSpace: sp }
					: { latex: u === "UNION" ? "\\cup" : "\\cap", kind: "binary", hadSpace: sp, commandOp: true };
			}
			if (u === "TO") return { latex: "\\to", kind: "relation", hadSpace: sp, commandOp: true };
			if (u === "PR") return { latex: w === "Pr" ? "\\Pr" : w, kind: "atom", hadSpace: sp };
			if (u === "PARTIAL") {
				const nxt = this.peek();
				if (nxt.kind === TK.WORD && !BOUNDARY_KW.has(nxt.upper) && !POSTFIX_SET.has(nxt.upper)) {
					const nw = WORDS[nxt.upper];
					if ((!nw || nw.tag === W_GREEK || nw.tag === W_FN) && nxt.upper !== "LEFT") {
						const op = this.parsePrimary(true);
						if (op) return { latex: `\\partial ${op.latex}`, kind: "atom", hadSpace: sp };
					}
				}
				return { latex: "\\partial", kind: "atom", hadSpace: sp };
			}
			return { latex: w, kind: "atom", hadSpace: sp };
		}
		if (k === TK.LBRACE) {
			this.next();
			const content = this.parseSeq(true, false, false, false, false);
			if (this.peek().kind === TK.RBRACE) this.next();
			return { latex: content, kind: "atom", hadSpace: sp, wasBraced: true };
		}
		if (k === TK.NUMBER) { this.next(); return { latex: tok.value, kind: "atom", hadSpace: sp }; }
		if (k === TK.STRING) { this.next(); return { latex: `\\text{${escapeLatexTextMode(tok.value)}}`, kind: "atom", hadSpace: sp }; }
		if (k === TK.MULTIOP) {
			this.next();
			const m = MULTI_OP_MAP[tok.value];
			return m ? { latex: m.latex, kind: m.kind, hadSpace: sp, commandOp: m.kind === "binary" || m.kind === "relation" } : { latex: normalizeMathTextToLatex(tok.value), kind: "atom", hadSpace: sp };
		}
		if (k === TK.SYMBOL) {
			this.next();
			const ch = tok.value;
			if (ch === "+" || ch === "-") return { latex: ch, kind: unary ? "prefix" : "binary", hadSpace: sp };
			if (ch === "=" || ch === "<" || ch === ">") return { latex: ch, kind: "relation", hadSpace: sp };
			if (ch === "*" || ch === "/") return { latex: ch, kind: "binary", hadSpace: sp };
			if (ch === "(" || ch === "[") return { latex: ch, kind: "open", hadSpace: sp };
			if (ch === ")" || ch === "]") return { latex: ch, kind: "close", hadSpace: sp };
			if (ch === "," || ch === ";") return { latex: ch, kind: "punct", hadSpace: sp };
			return { latex: normalizeMathTextToLatex(ch), kind: "atom", hadSpace: sp };
		}
		if (k === TK.SUP || k === TK.SUB) {
			this.next();
			return { latex: k === TK.SUP ? `{}^{${this.parseOperand()}}` : `{}_{${this.parseOperand()}}`, kind: "atom", hadSpace: sp };
		}
		return null;
	}
}

export function hwpEquationToLatex(script: string): string {
	const trimmed = script.trim();
	return trimmed ? new HwpEqParser(tokenize(trimmed)).parseTopLevel() : "";
}
