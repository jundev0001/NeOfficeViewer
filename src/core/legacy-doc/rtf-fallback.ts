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

const IGNORABLE_RTF_DESTINATIONS = new Set<string>([
	"fonttbl",
	"colortbl",
	"stylesheet",
	"info",
	"pict",
	"object",
	"header",
	"footer",
	"headerl",
	"headerr",
	"headerf",
	"footerl",
	"footerr",
	"footerf",
	"listtable",
	"listoverridetable",
	"revtbl",
	"rsidtbl",
	"mmathPr",
	"themedata",
	"colorschememapping",
	"datastore",
	"latentstyles",
	"pgdsctbl",
	"fldinst",
	"xe",
	"tc",
	"rxe",
	"bkmkstart",
	"bkmkend",
	"xmlnstbl",
	"generator",
]);

interface RtfState {
	bold: boolean;
	italic: boolean;
	underline: boolean;
	strike: boolean;
	script?: "sup" | "sub";
	fontSizePt?: number;
	uc: number;
	skip: boolean;
}

function createDefaultRtfState(): RtfState {
	return {
		bold: false,
		italic: false,
		underline: false,
		strike: false,
		uc: 1,
		skip: false,
	};
}

/**
 * Checks whether a binary buffer starts with an RTF magic header (`{\rtf`),
 * which is very common in exported `.doc` files disguised with a `.doc` extension.
 */
export function isRtfDocument(bytes: Uint8Array): boolean {
	let offset = 0;
	// Skip optional UTF-8 BOM
	if (
		bytes.byteLength >= 3 &&
		bytes[0] === 0xef &&
		bytes[1] === 0xbb &&
		bytes[2] === 0xbf
	) {
		offset = 3;
	}
	// Skip leading ASCII whitespace
	while (offset < bytes.byteLength) {
		const b = bytes[offset] ?? 0;
		if (b === 0x20 || b === 0x09 || b === 0x0d || b === 0x0a) {
			offset += 1;
		} else {
			break;
		}
	}
	if (offset + 5 > bytes.byteLength) {
		return false;
	}
	return (
		bytes[offset] === 0x7b && // '{'
		bytes[offset + 1] === 0x5c && // '\'
		bytes[offset + 2] === 0x72 && // 'r'
		bytes[offset + 3] === 0x74 && // 't'
		bytes[offset + 4] === 0x66 // 'f'
	);
}

function decodeHexBuffer(hexBytes: number[], codepage: number): string {
	if (hexBytes.length === 0) {
		return "";
	}
	const arr = new Uint8Array(hexBytes);
	const encodingMap: Readonly<Record<number, string>> = {
		949: "euc-kr",
		932: "shift_jis",
		936: "gbk",
		950: "big5",
		65001: "utf-8",
		1250: "windows-1250",
		1251: "windows-1251",
		1252: "windows-1252",
	};
	const encoding = encodingMap[codepage];
	if (encoding) {
		try {
			return new TextDecoder(encoding).decode(arr);
		} catch {
			// Fall back to CP1252 if browser/runtime lacks the specific codepage
		}
	}
	return decodeCompressedWordBytes(arr);
}

function cloneRunStyle(state: RtfState): LegacyDocRunStyle {
	const style: LegacyDocRunStyle = {};
	if (state.bold) {
		style.bold = true;
	}
	if (state.italic) {
		style.italic = true;
	}
	if (state.underline) {
		style.underline = true;
	}
	if (state.strike) {
		style.strike = true;
	}
	if (state.script) {
		style.script = state.script;
	}
	if (state.fontSizePt !== undefined) {
		style.fontSizePt = state.fontSizePt;
	}
	return style;
}

function sameRunStyle(a: LegacyDocRunStyle, b: LegacyDocRunStyle): boolean {
	return (
		Boolean(a.bold) === Boolean(b.bold) &&
		Boolean(a.italic) === Boolean(b.italic) &&
		Boolean(a.underline) === Boolean(b.underline) &&
		Boolean(a.strike) === Boolean(b.strike) &&
		a.script === b.script &&
		a.fontSizePt === b.fontSizePt &&
		a.color === b.color
	);
}

function appendRunText(runs: LegacyDocRun[], text: string, state: RtfState): void {
	if (!text) {
		return;
	}
	const style = cloneRunStyle(state);
	const last = runs[runs.length - 1];
	if (last && !last.imageId && sameRunStyle(last.style, style)) {
		last.text += text;
	} else {
		runs.push({ text, style });
	}
}

/**
 * Parses an RTF document (often saved with a `.doc` extension) into structured
 * paragraphs, headings, tables, and page breaks.
 */
export function parseRtfBlocks(bytes: Uint8Array): LegacyDocBlock[] {
	// RTF source syntax itself is 7-bit ASCII with hex/Unicode escapes.
	const src = decodeCompressedWordBytes(bytes);
	const len = src.length;

	const stack: Array<{
		state: RtfState;
		currentAlignment: LegacyDocAlignment | undefined;
		currentHeadingLevel: number | undefined;
		inTable: boolean;
	}> = [];
	let state: RtfState = createDefaultRtfState();
	let codepage = 1252;

	const blocks: LegacyDocBlock[] = [];
	let currentRuns: LegacyDocRun[] = [];
	let currentAlignment: LegacyDocAlignment | undefined;
	let currentHeadingLevel: number | undefined;
	let inTable = false;

	let pendingTableRows: LegacyDocTableRow[] = [];
	let currentRowCells: LegacyDocTableCell[] = [];
	let currentCellParagraphs: LegacyDocParagraphBlock[] = [];

	let pendingHexBytes: number[] = [];

	const flushHexBytes = (): void => {
		if (pendingHexBytes.length === 0) {
			return;
		}
		if (!state.skip) {
			appendRunText(currentRuns, decodeHexBuffer(pendingHexBytes, codepage), state);
		}
		pendingHexBytes = [];
	};

	const flushTableIfOpen = (): void => {
		if (pendingTableRows.length > 0) {
			blocks.push({ kind: "table", rows: pendingTableRows });
			pendingTableRows = [];
		}
	};

	const pushParagraphBlock = (): void => {
		const hasContent = currentRuns.some((r) => r.text.trim().length > 0);
		if (!hasContent) {
			currentRuns = [];
			return;
		}

		if (inTable) {
			currentCellParagraphs.push({
				kind: "paragraph",
				alignment: currentAlignment,
				runs: currentRuns,
			});
			currentRuns = [];
			return;
		}

		flushTableIfOpen();
		if (currentHeadingLevel && currentHeadingLevel >= 1 && currentHeadingLevel <= 6) {
			blocks.push({
				kind: "heading",
				id: "",
				level: currentHeadingLevel as 1 | 2 | 3 | 4 | 5 | 6,
				alignment: currentAlignment,
				runs: currentRuns,
			});
		} else {
			blocks.push({
				kind: "paragraph",
				alignment: currentAlignment,
				runs: currentRuns,
			});
		}
		currentRuns = [];
	};

	const finishCell = (): void => {
		if (currentRuns.some((r) => r.text.length > 0)) {
			currentCellParagraphs.push({
				kind: "paragraph",
				alignment: currentAlignment,
				runs: currentRuns,
			});
			currentRuns = [];
		}
		if (currentCellParagraphs.length === 0) {
			currentCellParagraphs.push({ kind: "paragraph", runs: [{ text: "", style: {} }] });
		}
		currentRowCells.push({ paragraphs: currentCellParagraphs });
		currentCellParagraphs = [];
	};

	const finishRow = (): void => {
		if (currentRuns.some((r) => r.text.trim().length > 0) || currentCellParagraphs.length > 0) {
			finishCell();
		}
		if (currentRowCells.length > 0) {
			pendingTableRows.push({
				cells: currentRowCells,
				isHeader: pendingTableRows.length === 0,
			});
			currentRowCells = [];
		}
	};

	let i = 0;
	let skipCharsAfterUnicode = 0;

	while (i < len) {
		const ch = src.charAt(i);

		if (ch === "{") {
			flushHexBytes();
			stack.push({ state: { ...state }, currentAlignment, currentHeadingLevel, inTable });
			i += 1;
			continue;
		}

		if (ch === "}") {
			flushHexBytes();
			const popped = stack.pop();
			if (popped) {
				if (stack.length === 0) {
					// The document group may end without an explicit paragraph break.
					pushParagraphBlock();
				}
				({ state, currentAlignment, currentHeadingLevel, inTable } = popped);
			} else {
				state = createDefaultRtfState();
			}
			i += 1;
			continue;
		}

		if (ch === "\r" || ch === "\n") {
			i += 1;
			continue;
		}

		if (ch === "\\") {
			if (i + 1 >= len) {
				break;
			}
			const next = src.charAt(i + 1);

			// Hex byte escape: \'hh
			if (next === "'") {
				const hex = src.slice(i + 2, i + 4);
				if (/^[0-9a-fA-F]{2}$/.test(hex)) {
					if (skipCharsAfterUnicode > 0) {
						skipCharsAfterUnicode -= 1;
					} else {
						pendingHexBytes.push(Number.parseInt(hex, 16));
					}
					i += 4;
					continue;
				}
			}

			flushHexBytes();

			// Ignorable destination marker \*
			if (next === "*") {
				state.skip = true;
				i += 2;
				continue;
			}

			// Control symbols
			if (next === "\\" || next === "{" || next === "}") {
				if (!state.skip) {
					if (skipCharsAfterUnicode > 0) {
						skipCharsAfterUnicode -= 1;
					} else {
						appendRunText(currentRuns, next, state);
					}
				}
				i += 2;
				continue;
			}
			if (next === "~") {
				if (!state.skip) {
					appendRunText(currentRuns, "\u00a0", state);
				}
				i += 2;
				continue;
			}
			if (next === "_") {
				if (!state.skip) {
					appendRunText(currentRuns, "-", state);
				}
				i += 2;
				continue;
			}
			if (next === "-") {
				i += 2;
				continue;
			}
			if (next === "\r" || next === "\n") {
				if (!state.skip) {
					pushParagraphBlock();
				}
				i += 2;
				continue;
			}

			// Control word: \[a-zA-Z]+(-?\d+)?[ ]?
			if (/[a-zA-Z]/.test(next)) {
				let j = i + 1;
				while (j < len && /[a-zA-Z]/.test(src.charAt(j))) {
					j += 1;
				}
				const word = src.slice(i + 1, j);
				let paramStr = "";
				if (j < len && (src.charAt(j) === "-" || /[0-9]/.test(src.charAt(j)))) {
					const numStart = j;
					if (src.charAt(j) === "-") {
						j += 1;
					}
					while (j < len && /[0-9]/.test(src.charAt(j))) {
						j += 1;
					}
					paramStr = src.slice(numStart, j);
				}
				if (j < len && src.charAt(j) === " ") {
					j += 1;
				}
				const hasParam = paramStr.length > 0 && paramStr !== "-";
				const param = hasParam ? Number.parseInt(paramStr, 10) : undefined;
				i = j;

				if (word === "ansicpg" && param !== undefined && param > 0) {
					codepage = param;
					continue;
				}

				if (IGNORABLE_RTF_DESTINATIONS.has(word)) {
					state.skip = true;
					continue;
				}

				if (state.skip) {
					continue;
				}

				switch (word) {
					case "uc":
						state.uc = param !== undefined && param >= 0 ? param : 1;
						break;
					case "u": {
						if (param !== undefined) {
							const codeUnit = param < 0 ? param + 65536 : param;
							appendRunText(currentRuns, String.fromCharCode(codeUnit), state);
							skipCharsAfterUnicode = state.uc;
						}
						break;
					}
					case "par":
						pushParagraphBlock();
						break;
					case "line":
						appendRunText(currentRuns, "\n", state);
						break;
					case "tab":
						appendRunText(currentRuns, "\t", state);
						break;
					case "page":
						pushParagraphBlock();
						flushTableIfOpen();
						blocks.push({ kind: "page-break" });
						break;
					case "pard":
						currentAlignment = undefined;
						currentHeadingLevel = undefined;
						inTable = false;
						break;
					case "plain":
						state.bold = false;
						state.italic = false;
						state.underline = false;
						state.strike = false;
						delete state.script;
						delete state.fontSizePt;
						break;
					case "b":
						state.bold = param !== 0;
						break;
					case "i":
						state.italic = param !== 0;
						break;
					case "ul":
						state.underline = param !== 0;
						break;
					case "ulnone":
						state.underline = false;
						break;
					case "strike":
						state.strike = param !== 0;
						break;
					case "super":
						state.script = "sup";
						break;
					case "sub":
						state.script = "sub";
						break;
					case "nosupersub":
						delete state.script;
						break;
					case "fs":
						if (param !== undefined && param > 0) {
							state.fontSizePt = param / 2;
						}
						break;
					case "qc":
						currentAlignment = "center";
						break;
					case "qr":
						currentAlignment = "right";
						break;
					case "qj":
						currentAlignment = "justify";
						break;
					case "ql":
						currentAlignment = "left";
						break;
					case "s":
						if (param !== undefined && param >= 1 && param <= 6) {
							currentHeadingLevel = param;
						} else {
							currentHeadingLevel = undefined;
						}
						break;
					case "trowd":
					case "intbl":
						inTable = true;
						break;
					case "cell":
						inTable = true;
						finishCell();
						break;
					case "row":
						inTable = true;
						finishRow();
						break;
					default:
						break;
				}
				continue;
			}

			i += 2;
			continue;
		}

		flushHexBytes();

		if (!state.skip) {
			if (skipCharsAfterUnicode > 0) {
				skipCharsAfterUnicode -= 1;
			} else {
				appendRunText(currentRuns, ch, state);
			}
		}
		i += 1;
	}

	flushHexBytes();
	if (currentRowCells.length > 0 || currentCellParagraphs.length > 0) {
		finishRow();
	}
	pushParagraphBlock();
	flushTableIfOpen();

	return blocks;
}

function isReadableUnicodeCodeUnit(code: number): boolean {
	if (code === 0x09 || code === 0x0a || code === 0x0d || (code >= 0x20 && code <= 0x7e)) {
		return true;
	}
	// Hangul Syllables, Jamo, Compatibility Jamo
	if (
		(code >= 0xac00 && code <= 0xd7a3) ||
		(code >= 0x3131 && code <= 0x318e) ||
		(code >= 0x1100 && code <= 0x11ff)
	) {
		return true;
	}
	// CJK Unified Ideographs & common CJK punctuation
	if ((code >= 0x4e00 && code <= 0x9fff) || (code >= 0x3000 && code <= 0x303f)) {
		return true;
	}
	// Latin-1 Supplement & general punctuation
	if ((code >= 0x00a0 && code <= 0x00ff) || (code >= 0x2010 && code <= 0x203b)) {
		return true;
	}
	return false;
}

/**
 * Graceful fallback text scanner for corrupted or non-standard `.doc` streams lacking
 * a valid `Clx` Piece Table. Scans UTF-16LE and ASCII runs into clean paragraphs.
 */
export function extractFallbackBlocksFromBinary(bytes: Uint8Array): LegacyDocBlock[] {
	const chunks: string[] = [];

	// Pass 1: Scan UTF-16LE text runs (even-aligned)
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	let currentChars: string[] = [];
	const flushUtf16 = (): void => {
		if (currentChars.length >= 4) {
			const text = currentChars.join("").replace(/\r\n?/g, "\n").trim();
			if (text.length >= 4 && /[A-Za-z0-9\uac00-\ud7a3\u4e00-\u9fff]/.test(text)) {
				chunks.push(text);
			}
		}
		currentChars = [];
	};

	for (let offset = 0; offset + 1 < bytes.byteLength; offset += 2) {
		const code = view.getUint16(offset, true);
		if (isReadableUnicodeCodeUnit(code)) {
			currentChars.push(String.fromCharCode(code));
		} else {
			flushUtf16();
		}
	}
	flushUtf16();

	// Pass 2: If UTF-16LE scan yielded very little, also scan printable CP1252/ASCII runs.
	if (chunks.join("").length < 16) {
		let asciiChars: string[] = [];
		const flushAscii = (): void => {
			if (asciiChars.length >= 6) {
				const text = asciiChars.join("").replace(/\r\n?/g, "\n").trim();
				if (text.length >= 6 && /[A-Za-z0-9]{3,}/.test(text)) {
					chunks.push(text);
				}
			}
			asciiChars = [];
		};
		for (let i = 0; i < bytes.byteLength; i += 1) {
			const b = bytes[i] ?? 0;
			if (b === 0x09 || b === 0x0a || b === 0x0d || (b >= 0x20 && b <= 0x7e)) {
				asciiChars.push(String.fromCharCode(b));
			} else {
				flushAscii();
			}
		}
		flushAscii();
	}

	const blocks: LegacyDocBlock[] = [];
	const seen = new Set<string>();
	for (const chunk of chunks) {
		for (const line of chunk.split(/\n+/)) {
			const cleaned = line.replace(/\s+/g, " ").trim();
			if (cleaned.length < 2 || seen.has(cleaned)) {
				continue;
			}
			seen.add(cleaned);
			blocks.push({
				kind: "paragraph",
				runs: [{ text: cleaned, style: {} }],
			});
		}
	}

	return blocks;
}
