import {
	formatEmbedSubpath,
	type EmbedSubpathTarget,
	type ExcelExtension,
	type FormatRenderContext,
	type FormatRendererAdapter,
	type FormatRendererCapabilities,
	type FormatRenderSession,
	type IndexedDocumentRecord,
	type IndexedDocumentSection,
	type OfficeExtension,
	type ViewerThemeMode,
} from "../../contracts/types";
import { detectOfficeEncryption } from "../../core/ooxml";
import {
	buildDocumentCacheKey,
	SharedDocumentCache,
	type CachedDocumentLease,
} from "../../utils/document-cache";
import { clearElement, getFileTitle, makeEl } from "../../utils/dom";
import { ExcelRenderSession } from "./excel-session";
import {
	formatRangeAddress,
	normalizeRange,
	parseA1Range,
	rangeToMarkdownTable,
	type CellRange,
	type ParsedSheetModel,
} from "./excel-utils";
import { loadExcelWorkbook, type ParsedWorkbookModel } from "./workbook-loader";

const EXCEL_EXTENSIONS: readonly ExcelExtension[] = ["xlsx", "xlsm", "xltx", "xltm", "xls", "ods", "csv", "tsv"];
const EMBED_MAX_ROWS = 50;
const EMBED_MAX_COLS = 20;
const INDEX_MAX_ROWS = 5000;

const excelWorkbookCache = new SharedDocumentCache<ParsedWorkbookModel>({
	maxIdleEntries: 3,
	maxIdleBytes: 64 * 1024 * 1024,
	estimateBytes: (wb) =>
		wb.sheets.reduce((sum, s) => sum + s.rowCount * Math.min(s.colCount, 64) * 32, 65_536),
});

function acquireExcelWorkbook(context: FormatRenderContext): Promise<CachedDocumentLease<ParsedWorkbookModel>> {
	const cacheable =
		context.password === undefined &&
		!detectOfficeEncryption(new Uint8Array(context.data)).isEncrypted;
	const cacheKey = buildDocumentCacheKey(context.extension, context.filePath, context.data);
	return excelWorkbookCache.acquire(
		cacheKey,
		context.filePath,
		() => loadExcelWorkbook(context.data, context),
		cacheable,
		context.data.byteLength
	);
}

function findSheetByName(sheets: readonly ParsedSheetModel[], name: string): ParsedSheetModel | undefined {
	return sheets.find((s) => s.name === name) ?? sheets.find((s) => s.name.trim().toLowerCase() === name.trim().toLowerCase());
}

function renderCompactRangeTable(
	containerEl: HTMLElement,
	sheet: ParsedSheetModel,
	range: CellRange,
	themeMode: ViewerThemeMode
): HTMLElement {
	const doc = containerEl.ownerDocument;
	clearElement(containerEl);
	const rootEl = makeEl(doc, "div", themeMode === "smart-dark" ? "ne-excel-embed-root ne-office-smart-dark" : "ne-excel-embed-root");

	const norm = normalizeRange(range);
	const startR = Math.max(0, norm.s.r);
	const endR = Math.min(sheet.rowCount - 1, norm.e.r);
	const startC = Math.max(0, norm.s.c);
	const endC = Math.min(sheet.colCount - 1, norm.e.c);

	const captionText = `${sheet.name}!${formatRangeAddress({ s: { r: startR, c: startC }, e: { r: Math.max(startR, endR), c: Math.max(startC, endC) } })}`;
	const tableWrap = makeEl(doc, "div", "ne-excel-embed-table-wrap ne-office-paper");
	const table = makeEl(doc, "table", "ne-excel-embed-table");
	const tbody = createEl("tbody");

	const covered = new Set<string>();
	const mergeMap = new Map<string, CellRange>();
	for (const rawMerge of sheet.merges) {
		const m = normalizeRange(rawMerge);
		if (m.e.r < startR || m.s.r > endR || m.e.c < startC || m.s.c > endC) continue;
		const clipped: CellRange = {
			s: { r: Math.max(startR, m.s.r), c: Math.max(startC, m.s.c) },
			e: { r: Math.min(endR, m.e.r), c: Math.min(endC, m.e.c) },
		};
		mergeMap.set(`${clipped.s.r}:${clipped.s.c}`, clipped);
		for (let mr = clipped.s.r; mr <= clipped.e.r; mr += 1) {
			for (let mc = clipped.s.c; mc <= clipped.e.c; mc += 1) {
				if (mr !== clipped.s.r || mc !== clipped.s.c) covered.add(`${mr}:${mc}`);
			}
		}
	}

	for (let r = startR; r <= endR; r += 1) {
		const tr = createEl("tr");
		for (let c = startC; c <= endC; c += 1) {
			const key = `${r}:${c}`;
			if (covered.has(key)) continue;
			const cell = sheet.getCell(r, c);
			const td = makeEl(doc, r === startR ? "th" : "td", "ne-excel-embed-cell", cell?.text ?? "", {
				"data-r": String(r),
				"data-c": String(c),
			});
			const merge = mergeMap.get(key);
			if (merge) {
				const rs = merge.e.r - merge.s.r + 1;
				const cs = merge.e.c - merge.s.c + 1;
				if (rs > 1) td.rowSpan = rs;
				if (cs > 1) td.colSpan = cs;
			}
			if (cell?.style?.align === "right" || cell?.style?.align === "center") {
				td.classList.add(`ne-excel-cell--${cell.style.align}`);
			}
			if (cell?.style?.bold) td.classList.add("ne-excel-cell--bold");
			tr.appendChild(td);
		}
		tbody.appendChild(tr);
	}

	table.appendChild(tbody);
	tableWrap.appendChild(table);
	rootEl.append(makeEl(doc, "div", "ne-excel-embed-caption", captionText), tableWrap);
	containerEl.appendChild(rootEl);
	return rootEl;
}

export class ExcelFormatAdapter implements FormatRendererAdapter {
	readonly id = "excel";
	readonly family = "excel" as const;
	readonly extensions: readonly OfficeExtension[] = EXCEL_EXTENSIONS;
	readonly capabilities: FormatRendererCapabilities = {
		supportsLayoutToggle: false,
		supportsSpeakerNotes: false,
		supportsOutline: true,
		supportsSearch: true,
		supportsMarkdownExport: true,
		supportsZoom: true,
	};

	async render(context: FormatRenderContext): Promise<FormatRenderSession> {
		const lease = await acquireExcelWorkbook(context);
		try {
			const workbook = lease.value;
			context.onSanitizationReport?.(workbook.sanitizationReport);
			const session = new ExcelRenderSession({
				containerEl: context.containerEl,
				filePath: context.filePath,
				workbook,
				themeMode: context.themeMode,
				onOutlineChange: context.onOutlineChange,
			});
			if (context.initialTarget && context.initialTarget.kind !== "none") session.navigateTo(context.initialTarget);
			const destroySession = session.destroy.bind(session);
			session.destroy = () => {
				try {
					destroySession();
				} finally {
					lease.release();
				}
			};
			return session;
		} catch (error) {
			lease.release();
			throw error;
		}
	}

	async renderEmbed(context: FormatRenderContext & { target: EmbedSubpathTarget }): Promise<FormatRenderSession> {
		const lease = await acquireExcelWorkbook(context);
		try {
			const workbook = lease.value;
			context.onSanitizationReport?.(workbook.sanitizationReport);

			let targetSheet = workbook.sheets[0];
			if (context.target.kind === "sheet" || context.target.kind === "sheet-range") {
				targetSheet = findSheetByName(workbook.sheets, context.target.sheet) ?? targetSheet;
			}
			let targetRange: CellRange = {
				s: { r: 0, c: 0 },
				e: {
					r: Math.max(0, Math.min((targetSheet?.rowCount ?? 1) - 1, EMBED_MAX_ROWS - 1)),
					c: Math.max(0, Math.min((targetSheet?.colCount ?? 1) - 1, EMBED_MAX_COLS - 1)),
				},
			};
			if (context.target.kind === "sheet-range" && targetSheet) {
				targetRange = parseA1Range(context.target.range, targetSheet.rowCount, targetSheet.colCount) ?? targetRange;
			}

			const rootEl = targetSheet
				? renderCompactRangeTable(context.containerEl, targetSheet, targetRange, context.themeMode)
				: context.containerEl;
			const markdown = targetSheet ? rangeToMarkdownTable(targetSheet, targetRange) : "";

			return {
				family: "excel",
				sanitizationReport: workbook.sanitizationReport,
				getOutline: () =>
					targetSheet
						? [
								{
									id: "sheet-embed",
									title: targetSheet.name,
									level: 1,
									subpath: formatEmbedSubpath({
										kind: "sheet-range",
										sheet: targetSheet.name,
										range: formatRangeAddress(targetRange),
									}),
								},
							]
						: [],
				navigateTo: () => false,
				search: () => [],
				highlightMatch: () => {},
				clearSearch: () => {},
				setThemeMode: (mode) => rootEl.classList.toggle("ne-office-smart-dark", mode === "smart-dark"),
				toMarkdown: () => markdown,
				destroy: () => {
					try {
						if (rootEl !== context.containerEl) rootEl.remove();
					} finally {
						lease.release();
					}
				},
			};
		} catch (error) {
			lease.release();
			throw error;
		}
	}

	async extractIndexData(
		data: ArrayBuffer,
		filePath: string,
		extension: OfficeExtension,
		mtime: number,
		size: number
	): Promise<IndexedDocumentRecord | null> {
		try {
			const workbook = await loadExcelWorkbook(data, { extension, fileName: filePath.split("/").pop() ?? filePath });
			const sections: IndexedDocumentSection[] = workbook.sheets.map((sheet) => {
				const lines: string[] = [];
				const maxRows = Math.min(sheet.rowCount, INDEX_MAX_ROWS);
				for (let r = 0; r < maxRows; r += 1) {
					const rowParts: string[] = [];
					for (let c = 0; c < sheet.colCount; c += 1) {
						const t = sheet.getCell(r, c)?.text.trim();
						if (t) rowParts.push(t);
					}
					if (rowParts.length > 0) lines.push(rowParts.join("\t"));
				}
				return {
					locationLabel: sheet.name,
					subpath: formatEmbedSubpath({ kind: "sheet", sheet: sheet.name }),
					text: lines.join("\n"),
				};
			});
			return { path: filePath, mtime, size, family: "excel", title: getFileTitle(filePath), sections };
		} catch {
			return null;
		}
	}
}

export const excelFormatAdapter = new ExcelFormatAdapter();

export { decodeDelimitedBytes, parseDelimitedSheet, parseRfc4180Rows } from "./csv-parser";
export { ExcelRenderSession, type ExcelSessionInit } from "./excel-session";
export {
	buildCumulativeOffsets,
	colIndexToLetter,
	computeSelectionStats,
	findOffsetIndex,
	formatCellAddress,
	formatRangeAddress,
	formatRangeEmbedLink,
	letterToColIndex,
	normalizeRange,
	parseA1Range,
	rangeToMarkdownTable,
	rangeToTsv,
	type CellCoord,
	type CellRange,
	type CellStyleMeta,
	type ParsedSheetModel,
	type SelectionStats,
	type SheetCellData,
	type SheetChartAsset,
	type SheetImageAsset,
} from "./excel-utils";
export { loadOdsWorkbook } from "./ods-loader";
export { VirtualExcelGrid, type VirtualGridCallbacks } from "./virtual-grid";
export {
	decryptExcelBytesIfNeeded,
	loadExcelWorkbook,
	type ExcelLoadOptions,
	type ParsedWorkbookModel,
} from "./workbook-loader";
