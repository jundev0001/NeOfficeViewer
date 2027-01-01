import { formatEmbedSubpath } from "../../contracts/types";
import { clamp, escapeMarkdownTableCell } from "../../utils/dom";

export interface CellCoord {
	r: number;
	c: number;
}
export interface CellRange {
	s: CellCoord;
	e: CellCoord;
}
export type CellBorderStyle = "thin" | "medium" | "thick" | "dashed" | "dotted" | "double";
export interface CellBorderEdge {
	style: CellBorderStyle;
	color?: string;
}
export interface CellBorders {
	top?: CellBorderEdge;
	right?: CellBorderEdge;
	bottom?: CellBorderEdge;
	left?: CellBorderEdge;
}
export interface CellStyleMeta {
	bold?: boolean;
	italic?: boolean;
	underline?: boolean;
	strike?: boolean;
	textColor?: string;
	bgColor?: string;
	align?: "left" | "center" | "right";
	valign?: "top" | "middle" | "bottom";
	wrapText?: boolean;
	borders?: CellBorders;
}
export interface CellHyperlink {
	target: string;
	tooltip?: string;
	internal?: boolean;
}
export interface SheetCellData {
	raw?: string | number | boolean | Date;
	text: string;
	type: "s" | "n" | "b" | "d" | "e" | "z";
	formula?: string;
	numFmt?: string;
	style?: CellStyleMeta;
	hyperlink?: CellHyperlink;
}
export interface SheetChartAsset {
	id: string;
	title: string;
	chartXml: string;
}
export interface SheetImageAsset {
	id: string;
	name: string;
	mimeType: string;
	bytes: Uint8Array;
}
export interface ParsedSheetModel {
	name: string;
	rowCount: number;
	colCount: number;
	frozenRows: number;
	frozenCols: number;
	merges: CellRange[];
	colWidths: Float64Array;
	rowHeights: Float64Array;
	colOffsets: Float64Array;
	rowOffsets: Float64Array;
	charts: SheetChartAsset[];
	images: SheetImageAsset[];
	getCell: (r: number, c: number) => SheetCellData | undefined;
}
export interface SelectionStats {
	count: number;
	numericCount: number;
	sum: number;
	avg: number;
	min: number;
	max: number;
}
export type ExcelSortDirection = "asc" | "desc";
export interface ExcelSortState {
	col: number | null;
	dir: ExcelSortDirection | null;
}

export const DEFAULT_COL_WIDTH_PX = 104;
export const DEFAULT_ROW_HEIGHT_PX = 26;

export function colIndexToLetter(colIndex: number): string {
	let n = colIndex + 1;
	let out = "";
	while (n > 0) {
		const rem = (n - 1) % 26;
		out = String.fromCharCode(65 + rem) + out;
		n = Math.floor((n - 1) / 26);
	}
	return out;
}

export function letterToColIndex(letters: string): number {
	const upper = letters.trim().toUpperCase();
	let result = 0;
	for (let i = 0; i < upper.length; i += 1) {
		const code = upper.charCodeAt(i);
		if (code < 65 || code > 90) return -1;
		result = result * 26 + (code - 64);
	}
	return result - 1;
}

export const formatCellAddress = (r: number, c: number): string => `${colIndexToLetter(c)}${r + 1}`;

export const normalizeRange = (range: CellRange): CellRange => ({
	s: { r: Math.min(range.s.r, range.e.r), c: Math.min(range.s.c, range.e.c) },
	e: { r: Math.max(range.s.r, range.e.r), c: Math.max(range.s.c, range.e.c) },
});

export function formatRangeAddress(range: CellRange): string {
	const norm = normalizeRange(range);
	const start = formatCellAddress(norm.s.r, norm.s.c);
	return norm.s.r === norm.e.r && norm.s.c === norm.e.c
		? start
		: `${start}:${formatCellAddress(norm.e.r, norm.e.c)}`;
}

const SINGLE_CELL_RE = /^\$?([A-Za-z]{1,3})\$?(\d+)$/;
const COL_RANGE_RE = /^\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})$/;
const ROW_RANGE_RE = /^\$?(\d+):\$?(\d+)$/;

function parseCellPart(part: string): CellCoord | null {
	const m = SINGLE_CELL_RE.exec(part.trim());
	if (!m) return null;
	const c = letterToColIndex(m[1] ?? "");
	const r = Number.parseInt(m[2] ?? "0", 10) - 1;
	return c >= 0 && Number.isSafeInteger(r) && r >= 0 ? { r, c } : null;
}

export function parseA1Range(ref: string, maxRows = 1_048_576, maxCols = 16_384): CellRange | null {
	const cleaned = ref.trim();
	if (!cleaned) return null;
	const parts = cleaned.split(":");
	if (parts.length === 1) {
		const coord = parseCellPart(parts[0] ?? "");
		return coord ? { s: coord, e: coord } : null;
	}
	if (parts.length !== 2) return null;

	const colM = COL_RANGE_RE.exec(cleaned);
	if (colM) {
		const c1 = letterToColIndex(colM[1] ?? "");
		const c2 = letterToColIndex(colM[2] ?? "");
		if (c1 >= 0 && c2 >= 0) {
			return normalizeRange({ s: { r: 0, c: c1 }, e: { r: Math.max(0, maxRows - 1), c: c2 } });
		}
	}
	const rowM = ROW_RANGE_RE.exec(cleaned);
	if (rowM) {
		const r1 = Number.parseInt(rowM[1] ?? "0", 10) - 1;
		const r2 = Number.parseInt(rowM[2] ?? "0", 10) - 1;
		if (Number.isSafeInteger(r1) && Number.isSafeInteger(r2) && r1 >= 0 && r2 >= 0) {
			return normalizeRange({ s: { r: r1, c: 0 }, e: { r: r2, c: Math.max(0, maxCols - 1) } });
		}
	}
	const p1 = parseCellPart(parts[0] ?? "");
	const p2 = parseCellPart(parts[1] ?? "");
	return p1 && p2 ? normalizeRange({ s: p1, e: p2 }) : null;
}

export function buildCumulativeOffsets(sizes: Float64Array): Float64Array {
	const offsets = new Float64Array(sizes.length + 1);
	let acc = 0;
	for (let i = 0; i < sizes.length; i += 1) {
		offsets[i] = acc;
		acc += sizes[i] ?? 0;
	}
	offsets[sizes.length] = acc;
	return offsets;
}

export function findOffsetIndex(offsets: Float64Array, target: number): number {
	const count = offsets.length - 1;
	if (count <= 0 || target <= 0) return 0;
	if (target >= (offsets[count] ?? 0)) return count - 1;
	let lo = 0;
	let hi = count - 1;
	while (lo <= hi) {
		const mid = (lo + hi) >>> 1;
		const start = offsets[mid] ?? 0;
		const end = offsets[mid + 1] ?? start;
		if (target < start) hi = mid - 1;
		else if (target >= end) lo = mid + 1;
		else return mid;
	}
	return clamp(lo, 0, count - 1);
}

function clampRangeBounds(
	sheet: ParsedSheetModel,
	range: CellRange,
	rowMap?: readonly number[] | null
) {
	const norm = normalizeRange(range);
	const rowCount = rowMap ? rowMap.length : sheet.rowCount;
	return {
		startR: Math.max(0, norm.s.r),
		endR: Math.min(rowCount - 1, norm.e.r),
		startC: Math.max(0, norm.s.c),
		endC: Math.min(sheet.colCount - 1, norm.e.c),
	};
}

export function getSheetHeaderRowCount(sheet: ParsedSheetModel): number {
	if (sheet.rowCount <= 0) return 0;
	return sheet.frozenRows > 0
		? Math.min(sheet.frozenRows, sheet.rowCount)
		: sheet.rowCount > 1
			? 1
			: 0;
}

const EXCEL_SORT_COLLATOR = new Intl.Collator(undefined, { sensitivity: "base" });
const EXCEL_FILTER_VALUE_COLLATOR = new Intl.Collator(undefined, { sensitivity: "base", numeric: true });
const CSV_NEEDS_QUOTE_RE = /[",\r\n]/;

interface RowSortEntry {
	row: number;
	blank: boolean;
	num: number | null;
	text: string;
}

function toRowSortEntry(row: number, cell: SheetCellData | undefined): RowSortEntry {
	if (!cell) return { row, blank: true, num: null, text: "" };
	if (typeof cell.raw === "number" && Number.isFinite(cell.raw)) {
		return { row, blank: false, num: cell.raw, text: cell.text };
	}
	const trimmed = cell.text.trim();
	if (trimmed.length === 0 && !(cell.raw instanceof Date) && typeof cell.raw !== "boolean") {
		return { row, blank: true, num: null, text: "" };
	}
	return { row, blank: false, num: null, text: trimmed || cell.text };
}

export function buildProjectedRowIndices(
	sheet: ParsedSheetModel,
	sortCol: number | null,
	sortDir: ExcelSortDirection | null,
	filterNeedle: string,
	columnFilters?: ReadonlyMap<number, ReadonlySet<string>> | null
): number[] | null {
	const hasSort =
		sortCol !== null &&
		sortDir !== null &&
		sortCol >= 0 &&
		sortCol < sheet.colCount;
	const hasFilter = filterNeedle.length > 0;
	const activeColumnFilters: Array<[number, ReadonlySet<string>]> = [];
	if (columnFilters && columnFilters.size > 0) {
		for (const [col, allowed] of columnFilters.entries()) {
			if (col >= 0 && col < sheet.colCount) {
				activeColumnFilters.push([col, allowed]);
			}
		}
	}
	const hasColumnFilters = activeColumnFilters.length > 0;
	if ((!hasSort && !hasFilter && !hasColumnFilters) || sheet.rowCount === 0) return null;

	const headerRows = getSheetHeaderRowCount(sheet);
	const projected: number[] = [];
	for (let r = 0; r < headerRows; r += 1) projected.push(r);

	const dataRows: number[] = [];
	for (let r = headerRows; r < sheet.rowCount; r += 1) {
		if (hasColumnFilters) {
			let colMatch = true;
			for (let i = 0; i < activeColumnFilters.length; i += 1) {
				const [col, allowed] = activeColumnFilters[i]!;
				const cellText = (sheet.getCell(r, col)?.text ?? "").trim();
				if (!allowed.has(cellText)) {
					colMatch = false;
					break;
				}
			}
			if (!colMatch) continue;
		}
		if (!hasFilter) {
			dataRows.push(r);
			continue;
		}
		for (let c = 0; c < sheet.colCount; c += 1) {
			const cell = sheet.getCell(r, c);
			if (cell && cell.text.toLowerCase().includes(filterNeedle)) {
				dataRows.push(r);
				break;
			}
		}
	}

	if (hasSort && dataRows.length > 1) {
		const entries: RowSortEntry[] = new Array<RowSortEntry>(dataRows.length);
		for (let i = 0; i < dataRows.length; i += 1) {
			const rowIdx = dataRows[i]!;
			entries[i] = toRowSortEntry(rowIdx, sheet.getCell(rowIdx, sortCol));
		}
		const mul = sortDir === "asc" ? 1 : -1;
		entries.sort((a, b) => {
			if (a.blank !== b.blank) return a.blank ? 1 : -1;
			if (a.blank && b.blank) return a.row - b.row;
			if (a.num !== null && b.num !== null) {
				const diff = a.num - b.num;
				if (diff !== 0) return diff * mul;
				return a.row - b.row;
			}
			if (a.num !== null || b.num !== null) {
				return (a.num !== null ? -1 : 1) * mul;
			}
			const cmp = EXCEL_SORT_COLLATOR.compare(a.text, b.text);
			if (cmp !== 0) return cmp * mul;
			return a.row - b.row;
		});
		for (let i = 0; i < entries.length; i += 1) {
			projected.push(entries[i]!.row);
		}
		return projected;
	}

	for (let i = 0; i < dataRows.length; i += 1) projected.push(dataRows[i]!);
	return projected;
}

export function computeSelectionStats(
	sheet: ParsedSheetModel,
	range: CellRange,
	maxCells = 200_000,
	rowMap?: readonly number[] | null
): SelectionStats {
	const { startR, endR, startC, endC } = clampRangeBounds(sheet, range, rowMap);
	let count = 0;
	let numericCount = 0;
	let sum = 0;
	let min = Number.POSITIVE_INFINITY;
	let max = Number.NEGATIVE_INFINITY;
	let visited = 0;

	outer: for (let r = startR; r <= endR; r += 1) {
		const actualR = rowMap ? rowMap[r] : r;
		if (actualR === undefined) continue;
		for (let c = startC; c <= endC; c += 1) {
			if (++visited > maxCells) break outer;
			const cell = sheet.getCell(actualR, c);
			if (!cell || cell.text.trim() === "") continue;
			count += 1;
			if (cell.type === "n" && typeof cell.raw === "number" && Number.isFinite(cell.raw)) {
				numericCount += 1;
				sum += cell.raw;
				if (cell.raw < min) min = cell.raw;
				if (cell.raw > max) max = cell.raw;
			}
		}
	}
	return {
		count,
		numericCount,
		sum,
		avg: numericCount > 0 ? sum / numericCount : 0,
		min: numericCount > 0 ? min : 0,
		max: numericCount > 0 ? max : 0,
	};
}

export function rangeToMarkdownTable(
	sheet: ParsedSheetModel,
	range: CellRange,
	rowMap?: readonly number[] | null
): string {
	const { startR, endR, startC, endC } = clampRangeBounds(sheet, range, rowMap);
	if (endR < startR || endC < startC) return "";
	const colCount = endC - startC + 1;
	const lines: string[] = [];
	for (let r = startR; r <= endR; r += 1) {
		const actualR = rowMap ? rowMap[r] : r;
		if (actualR === undefined) continue;
		const rowCells: string[] = [];
		for (let c = startC; c <= endC; c += 1) {
			rowCells.push(escapeMarkdownTableCell(sheet.getCell(actualR, c)?.text ?? ""));
		}
		lines.push(`| ${rowCells.join(" | ")} |`);
		if (r === startR) lines.push(`| ${Array<string>(colCount).fill("---").join(" | ")} |`);
	}
	return lines.join("\n");
}

export function rangeToTsv(
	sheet: ParsedSheetModel,
	range: CellRange,
	rowMap?: readonly number[] | null
): string {
	const { startR, endR, startC, endC } = clampRangeBounds(sheet, range, rowMap);
	if (endR < startR || endC < startC) return "";
	const lines: string[] = [];
	for (let r = startR; r <= endR; r += 1) {
		const actualR = rowMap ? rowMap[r] : r;
		if (actualR === undefined) continue;
		const cols: string[] = [];
		for (let c = startC; c <= endC; c += 1) {
			cols.push((sheet.getCell(actualR, c)?.text ?? "").replace(/\t|\r?\n/g, " "));
		}
		lines.push(cols.join("\t"));
	}
	return lines.join("\n");
}

export function escapeCsvField(value: string): string {
	if (CSV_NEEDS_QUOTE_RE.test(value)) {
		return `"${value.replace(/"/g, '""')}"`;
	}
	return value;
}

export function sheetRowsToCsv(
	sheet: ParsedSheetModel,
	visibleRows?: readonly number[] | null,
	maxRows = 50_000
): string {
	if (sheet.colCount <= 0 || maxRows <= 0) return "";
	const lines: string[] = [];
	if (visibleRows !== null && visibleRows !== undefined) {
		const rowLimit = Math.min(visibleRows.length, maxRows);
		for (let i = 0; i < rowLimit; i += 1) {
			const actualR = visibleRows[i];
			if (actualR === undefined || actualR < 0 || actualR >= sheet.rowCount) continue;
			const cols: string[] = [];
			for (let c = 0; c < sheet.colCount; c += 1) {
				cols.push(escapeCsvField(sheet.getCell(actualR, c)?.text ?? ""));
			}
			lines.push(cols.join(","));
		}
		return lines.join("\n");
	}
	const rowLimit = Math.min(sheet.rowCount, maxRows);
	for (let r = 0; r < rowLimit; r += 1) {
		const cols: string[] = [];
		for (let c = 0; c < sheet.colCount; c += 1) {
			cols.push(escapeCsvField(sheet.getCell(r, c)?.text ?? ""));
		}
		lines.push(cols.join(","));
	}
	return lines.join("\n");
}

export function collectUniqueColumnValues(
	sheet: ParsedSheetModel,
	colIndex: number,
	headerRowCount: number,
	maxDistinct = 200
): { values: string[]; truncated: boolean } {
	const startRow = Math.max(0, headerRowCount);
	if (colIndex < 0 || colIndex >= sheet.colCount || startRow >= sheet.rowCount || maxDistinct <= 0) {
		return { values: [], truncated: false };
	}
	const seen = new Set<string>();
	let truncated = false;
	for (let r = startRow; r < sheet.rowCount; r += 1) {
		const val = (sheet.getCell(r, colIndex)?.text ?? "").trim();
		if (seen.has(val)) continue;
		if (seen.size >= maxDistinct) {
			truncated = true;
			break;
		}
		seen.add(val);
	}
	const values = Array.from(seen);
	values.sort((a, b) => {
		if (a === "" && b !== "") return 1;
		if (b === "" && a !== "") return -1;
		const cmp = EXCEL_FILTER_VALUE_COLLATOR.compare(a, b);
		return cmp !== 0 ? cmp : a < b ? -1 : a > b ? 1 : 0;
	});
	return { values, truncated };
}

export const formatRangeEmbedLink = (filePath: string, sheetName: string, range: CellRange): string =>
	`![[${filePath}${formatEmbedSubpath({ kind: "sheet-range", sheet: sheetName, range: formatRangeAddress(range) })}]]`;

export function formatStatNumber(value: number): string {
	if (!Number.isFinite(value)) return "0";
	return (Number.isInteger(value) ? value : Number(value.toFixed(4))).toLocaleString("en-US");
}
