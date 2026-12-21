import { formatEmbedSubpath } from "../../contracts/types";

export interface CellCoord {
	r: number;
	c: number;
}

export interface CellRange {
	s: CellCoord;
	e: CellCoord;
}

export interface CellStyleMeta {
	bold?: boolean;
	italic?: boolean;
	textColor?: string;
	bgColor?: string;
	align?: "left" | "center" | "right";
}

export interface SheetCellData {
	raw?: string | number | boolean | Date;
	text: string;
	type: "s" | "n" | "b" | "d" | "e" | "z";
	formula?: string;
	numFmt?: string;
	style?: CellStyleMeta;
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
		if (code < 65 || code > 90) {
			return -1;
		}
		result = result * 26 + (code - 64);
	}
	return result - 1;
}

export function formatCellAddress(r: number, c: number): string {
	return `${colIndexToLetter(c)}${r + 1}`;
}

export function normalizeRange(range: CellRange): CellRange {
	return {
		s: {
			r: Math.min(range.s.r, range.e.r),
			c: Math.min(range.s.c, range.e.c),
		},
		e: {
			r: Math.max(range.s.r, range.e.r),
			c: Math.max(range.s.c, range.e.c),
		},
	};
}

export function formatRangeAddress(range: CellRange): string {
	const norm = normalizeRange(range);
	const start = formatCellAddress(norm.s.r, norm.s.c);
	if (norm.s.r === norm.e.r && norm.s.c === norm.e.c) {
		return start;
	}
	return `${start}:${formatCellAddress(norm.e.r, norm.e.c)}`;
}

const SINGLE_CELL_PATTERN = /^\$?([A-Za-z]{1,3})\$?(\d+)$/;
const COL_RANGE_PATTERN = /^\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})$/;
const ROW_RANGE_PATTERN = /^\$?(\d+):\$?(\d+)$/;

export function parseA1Range(
	ref: string,
	maxRows = 1_048_576,
	maxCols = 16_384
): CellRange | null {
	const cleaned = ref.trim();
	if (!cleaned) {
		return null;
	}

	const parts = cleaned.split(":");
	if (parts.length === 1) {
		const match = SINGLE_CELL_PATTERN.exec(parts[0] ?? "");
		if (!match) {
			return null;
		}
		const c = letterToColIndex(match[1] ?? "");
		const r = Number.parseInt(match[2] ?? "0", 10) - 1;
		if (c < 0 || r < 0) {
			return null;
		}
		return { s: { r, c }, e: { r, c } };
	}

	if (parts.length === 2) {
		const colOnly = COL_RANGE_PATTERN.exec(cleaned);
		if (colOnly) {
			const c1 = letterToColIndex(colOnly[1] ?? "");
			const c2 = letterToColIndex(colOnly[2] ?? "");
			if (c1 >= 0 && c2 >= 0) {
				return normalizeRange({
					s: { r: 0, c: c1 },
					e: { r: Math.max(0, maxRows - 1), c: c2 },
				});
			}
		}

		const rowOnly = ROW_RANGE_PATTERN.exec(cleaned);
		if (rowOnly) {
			const r1 = Number.parseInt(rowOnly[1] ?? "0", 10) - 1;
			const r2 = Number.parseInt(rowOnly[2] ?? "0", 10) - 1;
			if (r1 >= 0 && r2 >= 0) {
				return normalizeRange({
					s: { r: r1, c: 0 },
					e: { r: r2, c: Math.max(0, maxCols - 1) },
				});
			}
		}

		const m1 = SINGLE_CELL_PATTERN.exec((parts[0] ?? "").trim());
		const m2 = SINGLE_CELL_PATTERN.exec((parts[1] ?? "").trim());
		if (!m1 || !m2) {
			return null;
		}
		const c1 = letterToColIndex(m1[1] ?? "");
		const r1 = Number.parseInt(m1[2] ?? "0", 10) - 1;
		const c2 = letterToColIndex(m2[1] ?? "");
		const r2 = Number.parseInt(m2[2] ?? "0", 10) - 1;
		if (c1 < 0 || r1 < 0 || c2 < 0 || r2 < 0) {
			return null;
		}
		return normalizeRange({
			s: { r: r1, c: c1 },
			e: { r: r2, c: c2 },
		});
	}

	return null;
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

/**
 * Binary searches a monotonically non-decreasing cumulative offsets array of length N+1
 * to find the index `i` in `[0, N-1]` such that `offsets[i] <= target < offsets[i+1]`.
 */
export function findOffsetIndex(offsets: Float64Array, target: number): number {
	const count = offsets.length - 1;
	if (count <= 0) {
		return 0;
	}
	if (target <= 0) {
		return 0;
	}
	const total = offsets[count] ?? 0;
	if (target >= total) {
		return count - 1;
	}

	let lo = 0;
	let hi = count - 1;
	while (lo <= hi) {
		const mid = (lo + hi) >>> 1;
		const start = offsets[mid] ?? 0;
		const end = offsets[mid + 1] ?? start;
		if (target < start) {
			hi = mid - 1;
		} else if (target >= end) {
			lo = mid + 1;
		} else {
			return mid;
		}
	}
	return Math.max(0, Math.min(count - 1, lo));
}

export function computeSelectionStats(
	sheet: ParsedSheetModel,
	range: CellRange,
	maxCells = 200_000
): SelectionStats {
	const norm = normalizeRange(range);
	const startR = Math.max(0, norm.s.r);
	const endR = Math.min(sheet.rowCount - 1, norm.e.r);
	const startC = Math.max(0, norm.s.c);
	const endC = Math.min(sheet.colCount - 1, norm.e.c);

	let count = 0;
	let numericCount = 0;
	let sum = 0;
	let min = Number.POSITIVE_INFINITY;
	let max = Number.NEGATIVE_INFINITY;
	let visited = 0;

	for (let r = startR; r <= endR; r += 1) {
		for (let c = startC; c <= endC; c += 1) {
			visited += 1;
			if (visited > maxCells) {
				break;
			}
			const cell = sheet.getCell(r, c);
			if (!cell || cell.text.trim() === "") {
				continue;
			}
			count += 1;
			if (cell.type === "n" && typeof cell.raw === "number" && Number.isFinite(cell.raw)) {
				numericCount += 1;
				sum += cell.raw;
				if (cell.raw < min) {
					min = cell.raw;
				}
				if (cell.raw > max) {
					max = cell.raw;
				}
			}
		}
		if (visited > maxCells) {
			break;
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

function escapeMarkdownTableCell(text: string): string {
	return text.replace(/\|/g, "\\|").replace(/\r?\n/g, "<br>").trim();
}

export function rangeToMarkdownTable(sheet: ParsedSheetModel, range: CellRange): string {
	const norm = normalizeRange(range);
	const startR = Math.max(0, norm.s.r);
	const endR = Math.min(sheet.rowCount - 1, norm.e.r);
	const startC = Math.max(0, norm.s.c);
	const endC = Math.min(sheet.colCount - 1, norm.e.c);

	if (endR < startR || endC < startC) {
		return "";
	}

	const colCount = endC - startC + 1;
	const lines: string[] = [];

	for (let r = startR; r <= endR; r += 1) {
		const rowCells: string[] = [];
		for (let c = startC; c <= endC; c += 1) {
			const cell = sheet.getCell(r, c);
			rowCells.push(escapeMarkdownTableCell(cell?.text ?? ""));
		}
		lines.push(`| ${rowCells.join(" | ")} |`);
		if (r === startR) {
			lines.push(`| ${Array<string>(colCount).fill("---").join(" | ")} |`);
		}
	}

	return lines.join("\n");
}

export function rangeToTsv(sheet: ParsedSheetModel, range: CellRange): string {
	const norm = normalizeRange(range);
	const startR = Math.max(0, norm.s.r);
	const endR = Math.min(sheet.rowCount - 1, norm.e.r);
	const startC = Math.max(0, norm.s.c);
	const endC = Math.min(sheet.colCount - 1, norm.e.c);

	if (endR < startR || endC < startC) {
		return "";
	}

	const lines: string[] = [];
	for (let r = startR; r <= endR; r += 1) {
		const cols: string[] = [];
		for (let c = startC; c <= endC; c += 1) {
			const val = (sheet.getCell(r, c)?.text ?? "").replace(/\t/g, " ").replace(/\r?\n/g, " ");
			cols.push(val);
		}
		lines.push(cols.join("\t"));
	}
	return lines.join("\n");
}

export function formatRangeEmbedLink(
	filePath: string,
	sheetName: string,
	range: CellRange
): string {
	const subpath = formatEmbedSubpath({
		kind: "sheet-range",
		sheet: sheetName,
		range: formatRangeAddress(range),
	});
	return `![[${filePath}${subpath}]]`;
}

export function formatStatNumber(value: number): string {
	if (!Number.isFinite(value)) {
		return "0";
	}
	if (Number.isInteger(value)) {
		return value.toLocaleString("en-US");
	}
	return Number(value.toFixed(4)).toLocaleString("en-US");
}
