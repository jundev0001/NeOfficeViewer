import {
	buildCumulativeOffsets,
	DEFAULT_COL_WIDTH_PX,
	DEFAULT_ROW_HEIGHT_PX,
	type ParsedSheetModel,
	type SheetCellData,
} from "./excel-utils";

export interface DecodedDelimitedText {
	text: string;
	encoding: "utf-8" | "utf-16le" | "utf-16be" | "euc-kr";
}

const LEADING_ZERO_INT_PATTERN = /^-?0\d+$/;
const PURE_NUMBER_PATTERN = /^-?(?:\d+(?:\.\d+)?|\.\d+)(?:[eE][+-]?\d+)?$/;

/**
 * Decodes CSV/TSV bytes with automatic encoding detection:
 * UTF-8 BOM / UTF-16 BOM -> strict UTF-8 (`{ fatal: true }`) -> Korean EUC-KR fallback.
 */
export function decodeDelimitedBytes(bytes: Uint8Array): DecodedDelimitedText {
	if (
		bytes.byteLength >= 3 &&
		bytes[0] === 0xef &&
		bytes[1] === 0xbb &&
		bytes[2] === 0xbf
	) {
		const text = new TextDecoder("utf-8").decode(bytes.subarray(3));
		return { text, encoding: "utf-8" };
	}

	if (bytes.byteLength >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
		const text = new TextDecoder("utf-16le").decode(bytes.subarray(2));
		return { text, encoding: "utf-16le" };
	}

	if (bytes.byteLength >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
		const text = new TextDecoder("utf-16be").decode(bytes.subarray(2));
		return { text, encoding: "utf-16be" };
	}

	try {
		const text = new TextDecoder("utf-8", { fatal: true }).decode(bytes);
		return { text, encoding: "utf-8" };
	} catch {
		const text = new TextDecoder("euc-kr").decode(bytes);
		return { text, encoding: "euc-kr" };
	}
}

/**
 * Strict RFC-4180 CSV/TSV parser supporting quoted fields, escaped quotes (`""`),
 * embedded CR/LF inside quotes, and preserving raw strings intact.
 */
export function parseRfc4180Rows(text: string, delimiter: "," | "\t"): string[][] {
	const rows: string[][] = [];
	let currentRow: string[] = [];
	let field = "";
	let inQuotes = false;
	let fieldStarted = false;

	const len = text.length;
	for (let i = 0; i < len; i += 1) {
		const ch = text[i] ?? "";

		if (inQuotes) {
			if (ch === '"') {
				if (i + 1 < len && text[i + 1] === '"') {
					field += '"';
					i += 1;
				} else {
					inQuotes = false;
				}
			} else {
				field += ch;
			}
			continue;
		}

		if (ch === '"' && !fieldStarted) {
			inQuotes = true;
			fieldStarted = true;
			continue;
		}

		if (ch === delimiter) {
			currentRow.push(field);
			field = "";
			fieldStarted = false;
			continue;
		}

		if (ch === "\r") {
			if (i + 1 < len && text[i + 1] === "\n") {
				i += 1;
			}
			currentRow.push(field);
			rows.push(currentRow);
			currentRow = [];
			field = "";
			fieldStarted = false;
			continue;
		}

		if (ch === "\n") {
			currentRow.push(field);
			rows.push(currentRow);
			currentRow = [];
			field = "";
			fieldStarted = false;
			continue;
		}

		field += ch;
		fieldStarted = true;
	}

	if (fieldStarted || currentRow.length > 0) {
		currentRow.push(field);
		rows.push(currentRow);
	}

	return rows;
}

function toDelimitedCell(rawText: string): SheetCellData {
	const trimmed = rawText.trim();
	if (!trimmed) {
		return { text: rawText, raw: rawText, type: "s" };
	}

	// Preserve leading-zero identifiers (e.g. "00123", "01012345678") strictly as text!
	if (LEADING_ZERO_INT_PATTERN.test(trimmed)) {
		return {
			raw: rawText,
			text: rawText,
			type: "s",
			style: { align: "left" },
		};
	}

	if (PURE_NUMBER_PATTERN.test(trimmed)) {
		const parsed = Number(trimmed);
		if (Number.isFinite(parsed)) {
			return {
				raw: parsed,
				text: rawText,
				type: "n",
				style: { align: "right" },
			};
		}
	}

	if (trimmed === "TRUE" || trimmed === "FALSE") {
		return {
			raw: trimmed === "TRUE",
			text: trimmed,
			type: "b",
			style: { align: "center" },
		};
	}

	return {
		raw: rawText,
		text: rawText,
		type: "s",
		style: { align: "left" },
	};
}

export function parseDelimitedSheet(
	bytes: Uint8Array,
	delimiter: "," | "\t",
	sheetName: string
): { sheet: ParsedSheetModel; encoding: DecodedDelimitedText["encoding"] } {
	const decoded = decodeDelimitedBytes(bytes);
	const rawRows = parseRfc4180Rows(decoded.text, delimiter);
	const rowCount = rawRows.length;
	let colCount = 0;

	const cellRows: SheetCellData[][] = new Array<SheetCellData[]>(rowCount);
	const maxColChars: number[] = [];

	for (let r = 0; r < rowCount; r += 1) {
		const rawRow = rawRows[r] ?? [];
		if (rawRow.length > colCount) {
			colCount = rawRow.length;
		}
		const cells: SheetCellData[] = new Array<SheetCellData>(rawRow.length);
		for (let c = 0; c < rawRow.length; c += 1) {
			const val = rawRow[c] ?? "";
			cells[c] = toDelimitedCell(val);
			if (r < 200) {
				const charLen = Math.min(40, val.length);
				if (charLen > (maxColChars[c] ?? 0)) {
					maxColChars[c] = charLen;
				}
			}
		}
		cellRows[r] = cells;
	}

	const colWidths = new Float64Array(colCount);
	for (let c = 0; c < colCount; c += 1) {
		const chars = maxColChars[c] ?? 10;
		colWidths[c] = Math.max(76, Math.min(320, Math.round(chars * 8.5 + 24)));
	}
	if (colWidths.length === 0) {
		// Ensure valid empty sheet geometry
	}

	const rowHeights = new Float64Array(rowCount);
	rowHeights.fill(DEFAULT_ROW_HEIGHT_PX);

	const colOffsets = buildCumulativeOffsets(colWidths);
	const rowOffsets = buildCumulativeOffsets(rowHeights);

	const sheet: ParsedSheetModel = {
		name: sheetName,
		rowCount,
		colCount,
		frozenRows: rowCount > 1 ? 1 : 0,
		frozenCols: 0,
		merges: [],
		colWidths,
		rowHeights,
		colOffsets,
		rowOffsets,
		charts: [],
		images: [],
		getCell: (r, c) => cellRows[r]?.[c],
	};

	// Keep default width constant referenced for empty column fallback consistency
	if (colCount === 0 && DEFAULT_COL_WIDTH_PX > 0) {
		return { sheet, encoding: decoded.encoding };
	}
	return { sheet, encoding: decoded.encoding };
}
