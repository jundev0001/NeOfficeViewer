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
import { ExcelRenderSession } from "./excel-session";
import {
	formatRangeAddress,
	normalizeRange,
	parseA1Range,
	rangeToMarkdownTable,
	type CellRange,
	type ParsedSheetModel,
} from "./excel-utils";
import { loadExcelWorkbook } from "./workbook-loader";

const EXCEL_EXTENSIONS: readonly ExcelExtension[] = [
	"xlsx",
	"xlsm",
	"xltx",
	"xltm",
	"xls",
	"csv",
	"tsv",
];

const EMBED_DEFAULT_MAX_ROWS = 50;
const EMBED_DEFAULT_MAX_COLS = 20;
const INDEX_MAX_ROWS_PER_SHEET = 5000;

function clearElement(el: HTMLElement): void {
	while (el.firstChild) {
		el.removeChild(el.firstChild);
	}
}

function findSheetByName(
	sheets: readonly ParsedSheetModel[],
	name: string
): ParsedSheetModel | undefined {
	const exact = sheets.find((s) => s.name === name);
	if (exact) {
		return exact;
	}
	const lower = name.trim().toLowerCase();
	return sheets.find((s) => s.name.trim().toLowerCase() === lower);
}

function renderCompactRangeTable(
	containerEl: HTMLElement,
	sheet: ParsedSheetModel,
	range: CellRange,
	themeMode: ViewerThemeMode
): HTMLElement {
	const doc = containerEl.ownerDocument;
	clearElement(containerEl);

	const rootEl = doc.createElement("div");
	rootEl.classList.add("ne-excel-embed-root");
	if (themeMode === "smart-dark") {
		rootEl.classList.add("ne-office-smart-dark");
	}

	const norm = normalizeRange(range);
	const startR = Math.max(0, norm.s.r);
	const endR = Math.min(sheet.rowCount - 1, norm.e.r);
	const startC = Math.max(0, norm.s.c);
	const endC = Math.min(sheet.colCount - 1, norm.e.c);

	const captionBar = doc.createElement("div");
	captionBar.classList.add("ne-excel-embed-caption");
	captionBar.textContent = `${sheet.name}!${formatRangeAddress({ s: { r: startR, c: startC }, e: { r: Math.max(startR, endR), c: Math.max(startC, endC) } })}`;
	rootEl.appendChild(captionBar);

	const tableWrap = doc.createElement("div");
	tableWrap.classList.add("ne-excel-embed-table-wrap", "ne-office-paper");

	const table = doc.createElement("table");
	table.classList.add("ne-excel-embed-table");
	const tbody = doc.createElement("tbody");

	const covered = new Set<string>();
	const mergeMap = new Map<string, CellRange>();
	for (const rawMerge of sheet.merges) {
		const m = normalizeRange(rawMerge);
		if (m.e.r < startR || m.s.r > endR || m.e.c < startC || m.s.c > endC) {
			continue;
		}
		const clipped: CellRange = {
			s: { r: Math.max(startR, m.s.r), c: Math.max(startC, m.s.c) },
			e: { r: Math.min(endR, m.e.r), c: Math.min(endC, m.e.c) },
		};
		mergeMap.set(`${clipped.s.r}:${clipped.s.c}`, clipped);
		for (let mr = clipped.s.r; mr <= clipped.e.r; mr += 1) {
			for (let mc = clipped.s.c; mc <= clipped.e.c; mc += 1) {
				if (mr === clipped.s.r && mc === clipped.s.c) {
					continue;
				}
				covered.add(`${mr}:${mc}`);
			}
		}
	}

	for (let r = startR; r <= endR; r += 1) {
		const tr = doc.createElement("tr");
		for (let c = startC; c <= endC; c += 1) {
			const key = `${r}:${c}`;
			if (covered.has(key)) {
				continue;
			}
			const cell = sheet.getCell(r, c);
			const td = doc.createElement(r === startR ? "th" : "td");
			td.classList.add("ne-excel-embed-cell");
			td.setAttribute("data-r", String(r));
			td.setAttribute("data-c", String(c));

			const merge = mergeMap.get(key);
			if (merge) {
				const rowSpan = merge.e.r - merge.s.r + 1;
				const colSpan = merge.e.c - merge.s.c + 1;
				if (rowSpan > 1) {
					td.rowSpan = rowSpan;
				}
				if (colSpan > 1) {
					td.colSpan = colSpan;
				}
			}

			if (cell?.style?.align === "right") {
				td.classList.add("ne-excel-cell--right");
			} else if (cell?.style?.align === "center") {
				td.classList.add("ne-excel-cell--center");
			}
			if (cell?.style?.bold) {
				td.classList.add("ne-excel-cell--bold");
			}

			td.textContent = cell?.text ?? "";
			tr.appendChild(td);
		}
		tbody.appendChild(tr);
	}

	table.appendChild(tbody);
	tableWrap.appendChild(table);
	rootEl.appendChild(tableWrap);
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
		const workbook = await loadExcelWorkbook(context.data, {
			extension: context.extension,
			fileName: context.fileName,
			password: context.password,
			requestPassword: context.requestPassword,
		});

		context.onSanitizationReport?.(workbook.sanitizationReport);

		const session = new ExcelRenderSession({
			containerEl: context.containerEl,
			filePath: context.filePath,
			workbook,
			themeMode: context.themeMode,
			onOutlineChange: context.onOutlineChange,
		});

		if (context.initialTarget && context.initialTarget.kind !== "none") {
			session.navigateTo(context.initialTarget);
		}

		return session;
	}

	async renderEmbed(
		context: FormatRenderContext & { target: EmbedSubpathTarget }
	): Promise<FormatRenderSession> {
		const workbook = await loadExcelWorkbook(context.data, {
			extension: context.extension,
			fileName: context.fileName,
			password: context.password,
			requestPassword: context.requestPassword,
		});

		context.onSanitizationReport?.(workbook.sanitizationReport);

		let targetSheet = workbook.sheets[0];
		let targetRange: CellRange = {
			s: { r: 0, c: 0 },
			e: {
				r: Math.max(0, Math.min((targetSheet?.rowCount ?? 1) - 1, EMBED_DEFAULT_MAX_ROWS - 1)),
				c: Math.max(0, Math.min((targetSheet?.colCount ?? 1) - 1, EMBED_DEFAULT_MAX_COLS - 1)),
			},
		};

		if (context.target.kind === "sheet") {
			targetSheet = findSheetByName(workbook.sheets, context.target.sheet) ?? targetSheet;
			if (targetSheet) {
				targetRange = {
					s: { r: 0, c: 0 },
					e: {
						r: Math.max(0, Math.min(targetSheet.rowCount - 1, EMBED_DEFAULT_MAX_ROWS - 1)),
						c: Math.max(0, Math.min(targetSheet.colCount - 1, EMBED_DEFAULT_MAX_COLS - 1)),
					},
				};
			}
		} else if (context.target.kind === "sheet-range") {
			targetSheet = findSheetByName(workbook.sheets, context.target.sheet) ?? targetSheet;
			if (targetSheet) {
				const parsed = parseA1Range(
					context.target.range,
					targetSheet.rowCount,
					targetSheet.colCount
				);
				if (parsed) {
					targetRange = parsed;
				}
			}
		}

		const rootEl = targetSheet
			? renderCompactRangeTable(
					context.containerEl,
					targetSheet,
					targetRange,
					context.themeMode
				)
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
			setThemeMode: (mode) => {
				rootEl.classList.toggle("ne-office-smart-dark", mode === "smart-dark");
			},
			toMarkdown: () => markdown,
			destroy: () => {
				if (rootEl !== context.containerEl) {
					rootEl.remove();
				}
			},
		};
	}

	async extractIndexData(
		data: ArrayBuffer,
		filePath: string,
		extension: OfficeExtension,
		mtime: number,
		size: number
	): Promise<IndexedDocumentRecord | null> {
		const fileName = filePath.split("/").pop() ?? filePath;
		try {
			const workbook = await loadExcelWorkbook(data, {
				extension,
				fileName,
			});
			const sections: IndexedDocumentSection[] = workbook.sheets.map((sheet) => {
				const lines: string[] = [];
				const maxRows = Math.min(sheet.rowCount, INDEX_MAX_ROWS_PER_SHEET);
				for (let r = 0; r < maxRows; r += 1) {
					const rowParts: string[] = [];
					for (let c = 0; c < sheet.colCount; c += 1) {
						const cell = sheet.getCell(r, c);
						if (cell?.text.trim()) {
							rowParts.push(cell.text.trim());
						}
					}
					if (rowParts.length > 0) {
						lines.push(rowParts.join("\t"));
					}
				}
				return {
					locationLabel: sheet.name,
					subpath: formatEmbedSubpath({ kind: "sheet", sheet: sheet.name }),
					text: lines.join("\n"),
				};
			});

			return {
				path: filePath,
				mtime,
				size,
				family: "excel",
				title: fileName.replace(/\.[^.]+$/, ""),
				sections,
			};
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
export { VirtualExcelGrid, type VirtualGridCallbacks } from "./virtual-grid";
export {
	decryptExcelBytesIfNeeded,
	loadExcelWorkbook,
	type ExcelLoadOptions,
	type ParsedWorkbookModel,
} from "./workbook-loader";
