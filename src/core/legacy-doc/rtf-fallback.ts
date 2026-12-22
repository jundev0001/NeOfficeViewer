import { decodeCompressedWordBytes } from "./piece-table";
import type {
	LegacyDocAlignment,
	LegacyDocBlock,
	LegacyDocParagraphBlock,
	LegacyDocRun,
	LegacyDocRunStyle,
	LegacyDocTableCell,
	LegacyDocTableRow,
} from "./types";

const IGNORABLE_DEST = new Set(
	"fonttbl colortbl stylesheet info pict object header footer headerl headerr headerf footerl footerr footerf listtable listoverridetable revtbl rsidtbl mmathPr themedata colorschememapping datastore latentstyles pgdsctbl fldinst xe tc rxe bkmkstart bkmkend xmlnstbl generator".split(" ")
);

const CODEPAGE_MAP: Readonly<Record<number, string>> = {
	949: "euc-kr", 932: "shift_jis", 936: "gbk", 950: "big5",
	65001: "utf-8", 1250: "windows-1250", 1251: "windows-1251", 1252: "windows-1252",
};

interface RtfState {
	alignment?: LegacyDocAlignment; headingLevel?: number; inTable: boolean;
	bold: boolean; italic: boolean; underline: boolean; strike: boolean;
	script?: "sup" | "sub"; fontSizePt?: number; uc: number; skip: boolean;
}

const defaultState = (): RtfState => ({ inTable: false, bold: false, italic: false, underline: false, strike: false, uc: 1, skip: false });

export function isRtfDocument(bytes: Uint8Array): boolean {
	let i = bytes.byteLength >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf ? 3 : 0;
	while (i < bytes.byteLength && (bytes[i] === 0x20 || bytes[i] === 0x09 || bytes[i] === 0x0d || bytes[i] === 0x0a)) i += 1;
	return i + 5 <= bytes.byteLength && bytes[i] === 0x7b && bytes[i + 1] === 0x5c && bytes[i + 2] === 0x72 && bytes[i + 3] === 0x74 && bytes[i + 4] === 0x66;
}

function decodeHex(hexBytes: number[], cp: number): string {
	const arr = new Uint8Array(hexBytes);
	const enc = CODEPAGE_MAP[cp];
	if (enc) { try { return new TextDecoder(enc).decode(arr); } catch { /* fallback */ } }
	return decodeCompressedWordBytes(arr);
}

function appendRun(runs: LegacyDocRun[], text: string, st: RtfState): void {
	if (!text) return;
	const style: LegacyDocRunStyle = {};
	if (st.bold) style.bold = true;
	if (st.italic) style.italic = true;
	if (st.underline) style.underline = true;
	if (st.strike) style.strike = true;
	if (st.script) style.script = st.script;
	if (st.fontSizePt !== undefined) style.fontSizePt = st.fontSizePt;
	const last = runs[runs.length - 1];
	if (
		last && !last.imageId &&
		Boolean(last.style.bold) === Boolean(style.bold) && Boolean(last.style.italic) === Boolean(style.italic) &&
		Boolean(last.style.underline) === Boolean(style.underline) && Boolean(last.style.strike) === Boolean(style.strike) &&
		last.style.script === style.script && last.style.fontSizePt === style.fontSizePt && last.style.color === style.color
	) last.text += text;
	else runs.push({ text, style });
}

export function parseRtfBlocks(bytes: Uint8Array): LegacyDocBlock[] {
	const src = decodeCompressedWordBytes(bytes);
	const len = src.length;
	const stack: RtfState[] = [];
	let state = defaultState();
	let codepage = 1252;
	const blocks: LegacyDocBlock[] = [];
	let runs: LegacyDocRun[] = [], rows: LegacyDocTableRow[] = [], cells: LegacyDocTableCell[] = [], cellParas: LegacyDocParagraphBlock[] = [];
	let hexBuf: number[] = [];

	const flushHex = (): void => {
		if (hexBuf.length === 0) return;
		if (!state.skip) appendRun(runs, decodeHex(hexBuf, codepage), state);
		hexBuf = [];
	};
	const flushTable = (): void => { if (rows.length > 0) { blocks.push({ kind: "table", rows }); rows = []; } };
	const pushPara = (): void => {
		if (!runs.some((r) => r.text.trim().length > 0)) { runs = []; return; }
		if (state.inTable) { cellParas.push({ kind: "paragraph", alignment: state.alignment, runs }); runs = []; return; }
		flushTable();
		if (state.headingLevel && state.headingLevel >= 1 && state.headingLevel <= 6) {
			blocks.push({ kind: "heading", id: "", level: state.headingLevel as 1 | 2 | 3 | 4 | 5 | 6, alignment: state.alignment, runs });
		} else {
			blocks.push({ kind: "paragraph", alignment: state.alignment, runs });
		}
		runs = [];
	};
	const finishCell = (): void => {
		if (runs.some((r) => r.text.length > 0)) { cellParas.push({ kind: "paragraph", alignment: state.alignment, runs }); runs = []; }
		if (cellParas.length === 0) cellParas.push({ kind: "paragraph", runs: [{ text: "", style: {} }] });
		cells.push({ paragraphs: cellParas }); cellParas = [];
	};
	const finishRow = (): void => {
		if (runs.some((r) => r.text.trim().length > 0) || cellParas.length > 0) finishCell();
		if (cells.length > 0) { rows.push({ cells, isHeader: rows.length === 0 }); cells = []; }
	};
	const finishDoc = (): void => {
		if (cells.length > 0 || cellParas.length > 0) finishRow();
		pushPara(); flushTable();
	};

	let i = 0, skipAfterU = 0;
	while (i < len) {
		const ch = src.charAt(i);
		if (ch === "{") { flushHex(); stack.push({ ...state }); i += 1; continue; }
		if (ch === "}") {
			flushHex();
			if (stack.length === 1) finishDoc();
			state = stack.pop() ?? defaultState();
			i += 1; continue;
		}
		if (ch === "\r" || ch === "\n") { i += 1; continue; }
		if (ch === "\\") {
			if (i + 1 >= len) break;
			const next = src.charAt(i + 1);
			if (next === "'") {
				const hex = src.slice(i + 2, i + 4);
				if (/^[0-9a-fA-F]{2}$/.test(hex)) {
					if (skipAfterU > 0) skipAfterU -= 1; else hexBuf.push(Number.parseInt(hex, 16));
					i += 4; continue;
				}
			}
			flushHex();
			if (next === "*") { state.skip = true; i += 2; continue; }
			if (next === "\\" || next === "{" || next === "}") {
				if (!state.skip) { if (skipAfterU > 0) skipAfterU -= 1; else appendRun(runs, next, state); }
				i += 2; continue;
			}
			if (next === "~" || next === "_") { if (!state.skip) appendRun(runs, next === "~" ? "\u00a0" : "-", state); i += 2; continue; }
			if (next === "-") { i += 2; continue; }
			if (next === "\r" || next === "\n") { if (!state.skip) pushPara(); i += 2; continue; }

			if (/[a-zA-Z]/.test(next)) {
				let j = i + 1;
				while (j < len && /[a-zA-Z]/.test(src.charAt(j))) j += 1;
				const word = src.slice(i + 1, j);
				let paramStr = "";
				if (j < len && (src.charAt(j) === "-" || /[0-9]/.test(src.charAt(j)))) {
					const ns = j;
					if (src.charAt(j) === "-") j += 1;
					while (j < len && /[0-9]/.test(src.charAt(j))) j += 1;
					paramStr = src.slice(ns, j);
				}
				if (j < len && src.charAt(j) === " ") j += 1;
				const param = paramStr.length > 0 && paramStr !== "-" ? Number.parseInt(paramStr, 10) : undefined;
				i = j;
				if (word === "ansicpg" && param !== undefined && param > 0) { codepage = param; continue; }
				if (IGNORABLE_DEST.has(word)) { state.skip = true; continue; }
				if (state.skip) continue;

				switch (word) {
					case "uc": state.uc = param !== undefined && param >= 0 ? param : 1; break;
					case "u": if (param !== undefined) { appendRun(runs, String.fromCharCode(param < 0 ? param + 65536 : param), state); skipAfterU = state.uc; } break;
					case "par": pushPara(); break;
					case "line": appendRun(runs, "\n", state); break;
					case "tab": appendRun(runs, "\t", state); break;
					case "page": pushPara(); flushTable(); blocks.push({ kind: "page-break" }); break;
					case "pard": state.alignment = undefined; state.headingLevel = undefined; state.inTable = false; break;
					case "plain": state.bold = state.italic = state.underline = state.strike = false; delete state.script; delete state.fontSizePt; break;
					case "b": state.bold = param !== 0; break;
					case "i": state.italic = param !== 0; break;
					case "ul": state.underline = param !== 0; break;
					case "ulnone": state.underline = false; break;
					case "strike": state.strike = param !== 0; break;
					case "super": state.script = "sup"; break;
					case "sub": state.script = "sub"; break;
					case "nosupersub": delete state.script; break;
					case "fs": if (param !== undefined && param > 0) state.fontSizePt = param / 2; break;
					case "qc": state.alignment = "center"; break;
					case "qr": state.alignment = "right"; break;
					case "qj": state.alignment = "justify"; break;
					case "ql": state.alignment = "left"; break;
					case "s": state.headingLevel = param !== undefined && param >= 1 && param <= 6 ? param : undefined; break;
					case "trowd": case "intbl": state.inTable = true; break;
					case "cell": state.inTable = true; finishCell(); break;
					case "row": state.inTable = true; finishRow(); break;
					default: break;
				}
				continue;
			}
			i += 2; continue;
		}
		flushHex();
		if (!state.skip) { if (skipAfterU > 0) skipAfterU -= 1; else appendRun(runs, ch, state); }
		i += 1;
	}
	flushHex();
	finishDoc();
	return blocks;
}

function isReadableCode(c: number): boolean {
	return c === 0x09 || c === 0x0a || c === 0x0d || (c >= 0x20 && c <= 0x7e) ||
		(c >= 0xac00 && c <= 0xd7a3) || (c >= 0x3131 && c <= 0x318e) || (c >= 0x1100 && c <= 0x11ff) ||
		(c >= 0x4e00 && c <= 0x9fff) || (c >= 0x3000 && c <= 0x303f) ||
		(c >= 0x00a0 && c <= 0x00ff) || (c >= 0x2010 && c <= 0x203b);
}

export function extractFallbackBlocksFromBinary(bytes: Uint8Array): LegacyDocBlock[] {
	const chunks: string[] = [];
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	let buf: string[] = [];
	const flush = (minLen: number, re: RegExp): void => {
		if (buf.length >= minLen) {
			const text = buf.join("").replace(/\r\n?/g, "\n").trim();
			if (text.length >= minLen && re.test(text)) chunks.push(text);
		}
		buf = [];
	};
	for (let off = 0; off + 1 < bytes.byteLength; off += 2) {
		const code = view.getUint16(off, true);
		if (isReadableCode(code)) buf.push(String.fromCharCode(code)); else flush(4, /[A-Za-z0-9\uac00-\ud7a3\u4e00-\u9fff]/);
	}
	flush(4, /[A-Za-z0-9\uac00-\ud7a3\u4e00-\u9fff]/);

	if (chunks.join("").length < 16) {
		for (let i = 0; i < bytes.byteLength; i += 1) {
			const b = bytes[i] ?? 0;
			if (b === 0x09 || b === 0x0a || b === 0x0d || (b >= 0x20 && b <= 0x7e)) buf.push(String.fromCharCode(b));
			else flush(6, /[A-Za-z0-9]{3,}/);
		}
		flush(6, /[A-Za-z0-9]{3,}/);
	}

	const blocks: LegacyDocBlock[] = [];
	const seen = new Set<string>();
	for (const chunk of chunks) {
		for (const line of chunk.split(/\n+/)) {
			const cleaned = line.replace(/\s+/g, " ").trim();
			if (cleaned.length >= 2 && !seen.has(cleaned)) {
				seen.add(cleaned);
				blocks.push({ kind: "paragraph", runs: [{ text: cleaned, style: {} }] });
			}
		}
	}
	return blocks;
}
