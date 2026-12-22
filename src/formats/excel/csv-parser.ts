import {
	buildCumulativeOffsets,
	DEFAULT_COL_WIDTH_PX,
	DEFAULT_ROW_HEIGHT_PX,
	type CellStyleMeta,
	type ParsedSheetModel,
	type SheetCellData,
} from "./excel-utils";

export interface DecodedDelimitedText {
	text: string;
	encoding: "utf-8" | "utf-16le" | "utf-16be" | "euc-kr";
}

const LEADING_ZERO_INT_RE = /^-?0\d+$/;
const PURE_NUMBER_RE = /^-?(?:\d+(?:\.\d+)?|\.\d+)(?:[eE][+-]?\d+)?$/;
const LEFT_STYLE: CellStyleMeta = { align: "left" };
const RIGHT_STYLE: CellStyleMeta = { align: "right" };
const CENTER_STYLE: CellStyleMeta = { align: "center" };

export function decodeDelimitedBytes(bytes: Uint8Array): DecodedDelimitedText {
	if (bytes.byteLength >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
		return { text: new TextDecoder("utf-8").decode(bytes.subarray(3)), encoding: "utf-8" };
	}
	if (bytes.byteLength >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
		return { text: new TextDecoder("utf-16le").decode(bytes.subarray(2)), encoding: "utf-16le" };
	}
	if (bytes.byteLength >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
		return { text: new TextDecoder("utf-16be").decode(bytes.subarray(2)), encoding: "utf-16be" };
	}
	try {
		return { text: new TextDecoder("utf-8", { fatal: true }).decode(bytes), encoding: "utf-8" };
	} catch {
		return { text: new TextDecoder("euc-kr").decode(bytes), encoding: "euc-kr" };
	}
}

export function parseRfc4180Rows(text: string, delimiter: "," | "\t"): string[][] {
	const len = text.length;
	if (len === 0) return [];
	const rows: string[][] = [];
	const delimCode = delimiter.charCodeAt(0);
	let i = 0;
	let nextDelim = text.indexOf(delimiter);
	let nextNl = text.indexOf("\n");
	let nextCr = text.indexOf("\r");
	let nextQuote = text.indexOf('"');

	const advanceLineBreak = (): void => {
		i += text.charCodeAt(i) === 13 && i + 1 < len && text.charCodeAt(i + 1) === 10 ? 2 : 1;
	};

	const findUnquotedEnd = (from: number): number => {
		if (nextDelim >= 0 && nextDelim < from) nextDelim = text.indexOf(delimiter, from);
		if (nextNl >= 0 && nextNl < from) nextNl = text.indexOf("\n", from);
		if (nextCr >= 0 && nextCr < from) nextCr = text.indexOf("\r", from);
		let end = len;
		if (nextDelim >= 0 && nextDelim < end) end = nextDelim;
		if (nextNl >= 0 && nextNl < end) end = nextNl;
		if (nextCr >= 0 && nextCr < end) end = nextCr;
		return end;
	};

	while (i < len) {
		if (nextNl >= 0 && nextNl < i) nextNl = text.indexOf("\n", i);
		if (nextCr >= 0 && nextCr < i) nextCr = text.indexOf("\r", i);
		if (nextQuote >= 0 && nextQuote < i) nextQuote = text.indexOf('"', i);

		const lineEnd =
			nextNl < 0
				? nextCr < 0
					? len
					: nextCr
				: nextCr < 0
					? nextNl
					: nextNl < nextCr
						? nextNl
						: nextCr;

		if (nextQuote < 0 || nextQuote >= lineEnd) {
			const row: string[] = [];
			let s = i;
			while (true) {
				if (nextDelim >= 0 && nextDelim < s) nextDelim = text.indexOf(delimiter, s);
				if (nextDelim < 0 || nextDelim >= lineEnd) {
					row.push(text.slice(s, lineEnd));
					break;
				}
				row.push(text.slice(s, nextDelim));
				s = nextDelim + 1;
			}
			rows.push(row);
			i = lineEnd;
			if (i < len) advanceLineBreak();
			continue;
		}

		const row: string[] = [];
		let rowOpen = true;
		while (rowOpen) {
			if (i < len && text.charCodeAt(i) === 34) {
				let start = i + 1;
				let q = text.indexOf('"', start);
				let val = "";
				while (q >= 0 && q + 1 < len && text.charCodeAt(q + 1) === 34) {
					val += text.slice(start, q + 1);
					start = q + 2;
					q = text.indexOf('"', start);
				}
				if (q < 0) {
					row.push(val + text.slice(start));
					i = len;
					rowOpen = false;
				} else {
					val += text.slice(start, q);
					i = q + 1;
					const code = i < len ? text.charCodeAt(i) : -1;
					if (code === delimCode) {
						row.push(val);
						i += 1;
					} else if (code === 10 || code === 13) {
						row.push(val);
						advanceLineBreak();
						rowOpen = false;
					} else if (code < 0) {
						row.push(val);
						rowOpen = false;
					} else {
						const end = findUnquotedEnd(i);
						row.push(val + text.slice(i, end));
						i = end;
						if (i < len && text.charCodeAt(i) === delimCode) {
							i += 1;
						} else {
							if (i < len) advanceLineBreak();
							rowOpen = false;
						}
					}
				}
			} else {
				const end = findUnquotedEnd(i);
				row.push(text.slice(i, end));
				i = end;
				if (i < len && text.charCodeAt(i) === delimCode) {
					i += 1;
				} else {
					if (i < len) advanceLineBreak();
					rowOpen = false;
				}
			}
		}
		rows.push(row);
	}
	return rows;
}

function toDelimitedCell(rawText: string): SheetCellData {
	const trimmed = rawText.trim();
	if (!trimmed) return { text: rawText, raw: rawText, type: "s" };
	if (LEADING_ZERO_INT_RE.test(trimmed)) return { raw: rawText, text: rawText, type: "s", style: LEFT_STYLE };
	if (PURE_NUMBER_RE.test(trimmed)) {
		const parsed = Number(trimmed);
		if (Number.isFinite(parsed)) return { raw: parsed, text: rawText, type: "n", style: RIGHT_STYLE };
	}
	if (trimmed === "TRUE" || trimmed === "FALSE") {
		return { raw: trimmed === "TRUE", text: trimmed, type: "b", style: CENTER_STYLE };
	}
	return { raw: rawText, text: rawText, type: "s", style: LEFT_STYLE };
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
	const maxColChars: number[] = [];

	for (let r = 0; r < rowCount; r += 1) {
		const rawRow = rawRows[r]!;
		if (rawRow.length > colCount) colCount = rawRow.length;
		if (r < 200) {
			for (let c = 0; c < rawRow.length; c += 1) {
				const charLen = Math.min(40, (rawRow[c] ?? "").length);
				if (charLen > (maxColChars[c] ?? 0)) maxColChars[c] = charLen;
			}
		}
	}

	const colWidths = new Float64Array(colCount);
	for (let c = 0; c < colCount; c += 1) {
		colWidths[c] = Math.max(76, Math.min(320, Math.round((maxColChars[c] ?? 10) * 8.5 + 24)));
	}
	const rowHeights = new Float64Array(rowCount);
	rowHeights.fill(DEFAULT_ROW_HEIGHT_PX);

	const stride = Math.max(1, colCount);
	const cellCache = new Map<number, SheetCellData>();
	const getCell = (r: number, c: number): SheetCellData | undefined => {
		const val = rawRows[r]?.[c];
		if (val === undefined) return undefined;
		const key = r * stride + c;
		const cached = cellCache.get(key);
		if (cached) return cached;
		const cell = toDelimitedCell(val);
		if (cellCache.size > 20_000) cellCache.clear();
		cellCache.set(key, cell);
		return cell;
	};

	const sheet: ParsedSheetModel = {
		name: sheetName,
		rowCount,
		colCount,
		frozenRows: rowCount > 1 ? 1 : 0,
		frozenCols: 0,
		merges: [],
		colWidths,
		rowHeights,
		colOffsets: buildCumulativeOffsets(colWidths),
		rowOffsets: buildCumulativeOffsets(rowHeights),
		charts: [],
		images: [],
		getCell,
	};

	void DEFAULT_COL_WIDTH_PX;
	return { sheet, encoding: decoded.encoding };
}
