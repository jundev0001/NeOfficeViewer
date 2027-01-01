import {
	formatEmbedSubpath,
	parseEmbedSubpath,
	type DocumentOutlineItem,
	type DocumentSearchMatch,
	type EmbedSubpathTarget,
	type FormatRenderSession,
	type SanitizationReport,
	type SessionLocationInfo,
	type SessionQuoteExcerpt,
	type ViewerThemeMode,
} from "../../contracts/types";
import { renderOoxmlChartToSvg } from "../../core/ooxml-charts";
import { t } from "../../i18n";
import { clamp, clearElement, copyTextToClipboard, createSafeMediaUrl, makeBtn, makeEl, revokeBlobUrls, setCssVars, showNotice } from "../../utils/dom";
import {
	collectUniqueColumnValues,
	colIndexToLetter,
	computeSelectionStats,
	formatCellAddress,
	formatRangeAddress,
	formatRangeEmbedLink,
	formatStatNumber,
	getSheetHeaderRowCount,
	normalizeRange,
	parseA1Range,
	rangeToMarkdownTable,
	rangeToTsv,
	sheetRowsToCsv,
	type CellCoord,
	type CellRange,
	type ParsedSheetModel,
	type SelectionStats,
} from "./excel-utils";
import { VirtualExcelGrid } from "./virtual-grid";
import type { ParsedWorkbookModel } from "./workbook-loader";

const MAX_MD_ROWS = 200;
const MAX_MD_COLS = 30;
const MAX_PRINT_ROWS = 2000;
const MAX_PRINT_COLS = 50;
const MAX_QUOTE_ROWS = 50;
const MAX_QUOTE_COLS = 20;
const MAX_SEARCH_MATCHES = 2000;

function getSelectedTextWithin(rootEl: HTMLElement): string {
	const win = rootEl.ownerDocument.defaultView ?? (typeof window !== "undefined" ? window : null);
	if (!win || typeof win.getSelection !== "function") return "";
	const sel = win.getSelection();
	if (!sel || sel.isCollapsed || !sel.anchorNode || !rootEl.contains(sel.anchorNode)) return "";
	return sel.toString().replace(/\r\n?/g, "\n").trim();
}

const SHEET_LOCAL_RANGE_RE = /^(?:\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d+:\$?\d+)$/;

export interface ExcelSessionInit {
	containerEl: HTMLElement;
	filePath: string;
	workbook: ParsedWorkbookModel;
	themeMode: ViewerThemeMode;
	onOutlineChange?: (items: DocumentOutlineItem[]) => void;
}
interface InternalExcelSearchHit { match: DocumentSearchMatch; sheetIndex: number; r: number; c: number }

export class ExcelRenderSession implements FormatRenderSession {
	readonly family = "excel" as const;
	readonly sanitizationReport: SanitizationReport;
	private readonly filePath: string;
	private readonly workbook: ParsedWorkbookModel;
	private readonly outline: DocumentOutlineItem[];
	private readonly rootEl: HTMLElement;
	private readonly addressBadgeEl: HTMLElement;
	private readonly formulaValueEl: HTMLElement;
	private readonly filterInputEl: HTMLInputElement;
	private readonly filterCountEl: HTMLElement;
	private readonly figuresToggleBtnEl: HTMLButtonElement;
	private readonly figuresDrawerEl: HTMLElement;
	private readonly figuresBodyEl: HTMLElement;
	private readonly tabsBarEl: HTMLElement;
	private readonly statusStatsEl: HTMLElement;
	private readonly grid: VirtualExcelGrid | null;
	private activeSheetIndex = 0;
	private currentAnchor: CellCoord = { r: 0, c: 0 };
	private currentSelection: CellRange = { s: { r: 0, c: 0 }, e: { r: 0, c: 0 } };
	private currentStats: SelectionStats = { count: 0, numericCount: 0, sum: 0, avg: 0, min: 0, max: 0 };
	private figuresOpen = false;
	private zoom = 1;
	private printSheetEl: HTMLElement | null = null;
	private filterPopoverEl: HTMLElement | null = null;
	private filterPopoverCol: number | null = null;
	private filterOutsideClickListener: ((evt: MouseEvent) => void) | null = null;
	private filterKeydownListener: ((evt: KeyboardEvent) => void) | null = null;
	private searchHits: InternalExcelSearchHit[] = [];
	private blobUrls: string[] = [];
	private destroyed = false;

	constructor(init: ExcelSessionInit) {
		this.filePath = init.filePath;
		this.workbook = {
			...init.workbook,
			sheets: init.workbook.sheets.map(sheet => ({
				...sheet,
				colWidths: sheet.colWidths.slice(),
				colOffsets: sheet.colOffsets.slice(),
			})),
		};
		this.sanitizationReport = init.workbook.sanitizationReport;
		this.outline = init.workbook.sheets.map((sheet, idx) => ({
			id: `sheet-${idx}`, title: sheet.name, level: 1,
			subpath: formatEmbedSubpath({ kind: "sheet", sheet: sheet.name }),
			target: { kind: "sheet", sheet: sheet.name },
		}));

		const doc = init.containerEl.ownerDocument;
		clearElement(init.containerEl);
		this.rootEl = makeEl(doc, "div", "ne-excel-root");

		const topBar = makeEl(doc, "div", "ne-excel-formula-bar");
		this.addressBadgeEl = makeEl(doc, "span", "ne-excel-address-badge", "A1");
		this.formulaValueEl = makeEl(doc, "div", "ne-excel-formula-value");
		const actionsGroup = makeEl(doc, "div", "ne-excel-actions");
		const filterWrap = makeEl(doc, "div", "ne-excel-filter-wrap");
		this.filterInputEl = makeEl(doc, "input", "ne-excel-filter-input", undefined, {
			type: "search",
			placeholder: t("excel.filterPlaceholder"),
			"aria-label": t("excel.filterAria"),
		});
		this.filterCountEl = makeEl(doc, "span", "ne-excel-filter-count ne-excel-hidden", undefined, {
			"aria-live": "polite",
		});
		filterWrap.append(this.filterInputEl, this.filterCountEl);
		const onFilterInput = (): void => {
			if (this.destroyed) return;
			this.grid?.setRowFilter(this.filterInputEl.value);
			this.updateFilterCountBadge();
		};
		this.filterInputEl.addEventListener("input", onFilterInput);
		this.filterInputEl.addEventListener("search", onFilterInput);
		this.filterInputEl.addEventListener("keydown", (evt: KeyboardEvent) => {
			if (evt.key === "Escape" && this.filterInputEl.value) {
				evt.preventDefault();
				this.filterInputEl.value = "";
				onFilterInput();
			}
		});
		this.figuresToggleBtnEl = makeBtn(doc, "ne-excel-btn ne-excel-figures-btn ne-excel-hidden", t("excel.figures"), () => {
			this.figuresOpen = !this.figuresOpen;
			this.figuresDrawerEl.classList.toggle("ne-excel-hidden", !this.figuresOpen);
			this.figuresToggleBtnEl.classList.toggle("is-active", this.figuresOpen);
		});
		const copySel = (fn: (s: ParsedSheetModel, r: CellRange, rowMap: readonly number[] | null) => string | null, msg: string) => () => {
			const sheet = this.getActiveSheet();
			if (!sheet) return;
			if (this.grid && this.grid.getVisibleRowCount() === 0) return;
			const text = fn(sheet, this.currentSelection, this.grid?.getVisibleRows() ?? null);
			if (text !== null) void copyTextToClipboard(text, msg);
		};
		actionsGroup.append(
			filterWrap,
			makeBtn(doc, "ne-excel-btn ne-excel-copy-md-btn", t("excel.copyMarkdown"), copySel(rangeToMarkdownTable, t("excel.copiedMarkdown"))),
			makeBtn(doc, "ne-excel-btn ne-excel-copy-tsv-btn", t("excel.copyTsv"), copySel(rangeToTsv, t("excel.copiedTsv"))),
			makeBtn(doc, "ne-excel-btn ne-excel-copy-csv-btn", t("excel.copyFilteredCsv"), () => {
				const sheet = this.getActiveSheet();
				if (!sheet || this.destroyed) return;
				if (this.grid && this.grid.getVisibleRowCount() === 0) return;
				const csv = sheetRowsToCsv(sheet, this.grid?.getVisibleRows() ?? null);
				void copyTextToClipboard(csv, t("excel.copiedFilteredCsv"));
			}),
			makeBtn(doc, "ne-excel-btn ne-excel-copy-embed-btn", t("excel.copyEmbedLink"), copySel((s, r) => {
				const projected = this.getProjectedSelectionRange(r);
				return projected ? formatRangeEmbedLink(this.filePath, s.name, projected) : null;
			}, t("excel.copiedEmbedLink"))),
			this.figuresToggleBtnEl
		);
		topBar.append(this.addressBadgeEl, makeEl(doc, "span", "ne-excel-fx-label", "Fx"), this.formulaValueEl, actionsGroup);

		// Create footer elements before VirtualExcelGrid because init synchronously emits onSelectionChange.
		const footerBar = makeEl(doc, "div", "ne-excel-footer-bar");
		this.tabsBarEl = makeEl(doc, "div", "ne-excel-sheet-tabs", undefined, { role: "tablist" });
		this.statusStatsEl = makeEl(doc, "div", "ne-excel-status-stats");
		footerBar.append(this.tabsBarEl, this.statusStatsEl);

		const mainArea = makeEl(doc, "div", "ne-excel-main-area");
		const firstSheet = this.workbook.sheets[0];
		if (firstSheet) {
			this.grid = new VirtualExcelGrid(mainArea, firstSheet, {
				onSelectionChange: (a, r) => this.handleSelectionChange(a, r),
				onViewChange: () => this.updateFilterCountBadge(),
				onOpenColumnFilter: (col, anchorEl) => this.openColumnFilterPopover(col, anchorEl),
				onNavigateHyperlink: (target) => {
					const stripped = target.trim().replace(/^#/, "").trim();
					const activeSheet = this.getActiveSheet();
					if (
						activeSheet &&
						!stripped.includes("!") &&
						SHEET_LOCAL_RANGE_RE.test(stripped) &&
						!this.workbook.sheets.some((s) => s.name.toLowerCase() === stripped.toLowerCase())
					) {
						this.navigateTo({ kind: "sheet-range", sheet: activeSheet.name, range: stripped, raw: target });
						return;
					}
					this.navigateTo(parseEmbedSubpath(target, "excel"));
				},
			});
		} else {
			this.grid = null;
			this.filterInputEl.disabled = true;
			mainArea.appendChild(makeEl(doc, "div", "ne-excel-empty", t("excel.noSheets")));
		}

		this.figuresDrawerEl = makeEl(doc, "aside", "ne-excel-figures-drawer ne-excel-hidden");
		this.figuresBodyEl = makeEl(doc, "div", "ne-excel-figures-body");
		this.figuresDrawerEl.append(makeEl(doc, "div", "ne-excel-figures-header", t("excel.figures")), this.figuresBodyEl);
		mainArea.appendChild(this.figuresDrawerEl);

		this.rootEl.append(topBar, mainArea, footerBar);
		init.containerEl.appendChild(this.rootEl);
		this.renderSheetTabs();
		this.refreshFiguresDrawer();
		this.setThemeMode(init.themeMode);
		init.onOutlineChange?.(this.getOutline());
	}

	getActiveSheet(): ParsedSheetModel | null { return this.workbook.sheets[this.activeSheetIndex] ?? null; }
	getActiveSheetIndex(): number { return this.activeSheetIndex; }
	getSelectionStats(): SelectionStats { return { ...this.currentStats }; }
	selectRange(range: CellRange): void { this.grid?.selectRange(range, true); }

	switchSheet(index: number): boolean {
		if (index < 0 || index >= this.workbook.sheets.length || this.destroyed) return false;
		this.closeColumnFilterPopover();
		this.activeSheetIndex = index;
		this.filterInputEl.value = "";
		const sheet = this.workbook.sheets[index];
		if (sheet && this.grid) this.grid.setSheet(sheet);
		this.updateFilterCountBadge();
		this.renderSheetTabs();
		this.refreshFiguresDrawer();
		return true;
	}

	private closeColumnFilterPopover(): void {
		const doc = this.rootEl.ownerDocument;
		if (this.filterOutsideClickListener) {
			doc.removeEventListener("mousedown", this.filterOutsideClickListener);
			doc.removeEventListener("click", this.filterOutsideClickListener);
			this.filterOutsideClickListener = null;
		}
		if (this.filterKeydownListener) {
			doc.removeEventListener("keydown", this.filterKeydownListener);
			this.filterKeydownListener = null;
		}
		if (this.filterPopoverEl) {
			this.filterPopoverEl.remove();
			this.filterPopoverEl = null;
		}
		this.filterPopoverCol = null;
	}

	private openColumnFilterPopover(colIndex: number, anchorEl: HTMLElement): void {
		if (this.destroyed || !this.grid) return;
		if (this.filterPopoverEl !== null && this.filterPopoverCol === colIndex) {
			this.closeColumnFilterPopover();
			return;
		}
		this.closeColumnFilterPopover();

		const sheet = this.getActiveSheet();
		if (!sheet || colIndex < 0 || colIndex >= sheet.colCount) return;

		const doc = this.rootEl.ownerDocument;
		const headerRowCount = getSheetHeaderRowCount(sheet);
		const { values, truncated } = collectUniqueColumnValues(sheet, colIndex, headerRowCount);
		const currentFilter = this.grid.getColumnFilter(colIndex);
		const selected = currentFilter ? new Set<string>(currentFilter) : new Set<string>(values);

		const popover = makeEl(doc, "div", "ne-excel-col-filter-popover", undefined, {
			role: "dialog",
			"aria-label": t("excel.columnFilterAria"),
			"data-col": String(colIndex),
		});

		const rootRect = this.rootEl.getBoundingClientRect();
		const anchorRect = anchorEl.getBoundingClientRect();
		const popoverWidth = 220;
		const rawX = anchorRect.left - rootRect.left;
		const maxX = rootRect.width > 0 ? Math.max(8, rootRect.width - popoverWidth - 8) : Math.max(8, rawX);
		const x = Math.round(clamp(rawX, 8, maxX));
		const y = Math.round(Math.max(8, anchorRect.bottom - rootRect.top + 4));
		setCssVars(popover, {
			"--ne-filter-x": `${x}px`,
			"--ne-filter-y": `${y}px`,
		});

		const colLetter = colIndexToLetter(colIndex);
		const headerText = headerRowCount > 0 ? (sheet.getCell(0, colIndex)?.text ?? "").trim() : "";
		const titleText = headerText ? `${colLetter} — ${headerText}` : colLetter;

		const checkboxes: HTMLInputElement[] = [];
		const applySelection = (): void => {
			if (this.destroyed || !this.grid) return;
			const allSelected = !truncated && values.every((v) => selected.has(v));
			if (allSelected) {
				this.grid.setColumnFilter(colIndex, null);
			} else {
				this.grid.setColumnFilter(colIndex, selected);
			}
		};

		const headerEl = makeEl(doc, "div", "ne-excel-col-filter-header");
		const titleEl = makeEl(doc, "span", "ne-excel-col-filter-title", titleText);
		const actionsEl = makeEl(doc, "div", "ne-excel-col-filter-actions");
		const selectAllBtn = makeBtn(
			doc,
			"ne-excel-col-filter-action ne-excel-col-filter-select-all",
			t("excel.filterSelectAll"),
			() => {
				if (this.destroyed || !this.grid) return;
				selected.clear();
				for (const v of values) selected.add(v);
				for (const cb of checkboxes) cb.checked = true;
				this.grid.setColumnFilter(colIndex, null);
			}
		);
		const clearBtn = makeBtn(
			doc,
			"ne-excel-col-filter-action ne-excel-col-filter-clear",
			t("excel.filterClear"),
			() => {
				if (this.destroyed || !this.grid || values.length === 0) return;
				selected.clear();
				for (const cb of checkboxes) cb.checked = false;
				this.grid.setColumnFilter(colIndex, selected);
			}
		);
		if (values.length === 0) {
			selectAllBtn.disabled = true;
			clearBtn.disabled = true;
		}
		actionsEl.append(selectAllBtn, clearBtn);
		headerEl.append(titleEl, actionsEl);

		const listAttrs: Record<string, string> | undefined = truncated ? { "data-truncated": "true" } : undefined;
		const listEl = makeEl(doc, "div", "ne-excel-col-filter-list", undefined, listAttrs);
		const frag = createFragment();
		for (const val of values) {
			const itemEl = makeEl(doc, "label", "ne-excel-col-filter-item", undefined, { "data-value": val });
			const checkbox = makeEl(doc, "input", "ne-excel-col-filter-checkbox", undefined, { type: "checkbox" });
			checkbox.checked = selected.has(val);
			checkbox.addEventListener("change", () => {
				if (checkbox.checked) selected.add(val);
				else selected.delete(val);
				applySelection();
			});
			checkboxes.push(checkbox);
			const labelText = val === "" ? t("excel.filterBlank") : val;
			itemEl.append(checkbox, makeEl(doc, "span", "ne-excel-col-filter-label", labelText));
			frag.appendChild(itemEl);
		}
		listEl.appendChild(frag);
		popover.append(headerEl, listEl);
		this.rootEl.appendChild(popover);
		this.filterPopoverEl = popover;
		this.filterPopoverCol = colIndex;

		this.filterOutsideClickListener = (evt: MouseEvent) => {
			if (!this.filterPopoverEl) return;
			const target = evt.target as Node | null;
			if (target && this.filterPopoverEl.contains(target)) return;
			this.closeColumnFilterPopover();
		};
		this.filterKeydownListener = (evt: KeyboardEvent) => {
			if (evt.key === "Escape") {
				evt.preventDefault();
				evt.stopPropagation();
				this.closeColumnFilterPopover();
			}
		};
		doc.addEventListener("mousedown", this.filterOutsideClickListener);
		doc.addEventListener("click", this.filterOutsideClickListener);
		doc.addEventListener("keydown", this.filterKeydownListener);
	}

	private updateFilterCountBadge(): void {
		const counts = this.grid?.getFilterCounts();
		if (!counts || !counts.active) {
			this.filterCountEl.textContent = "";
			this.filterCountEl.classList.add("ne-excel-hidden");
			this.filterCountEl.classList.remove("is-empty");
			return;
		}
		this.filterCountEl.textContent = `${counts.matched} / ${counts.total}`;
		this.filterCountEl.classList.remove("ne-excel-hidden");
		this.filterCountEl.classList.toggle("is-empty", counts.matched === 0);
	}

	private getProjectedSelectionRange(range: CellRange = this.currentSelection): CellRange | null {
		const rowMap = this.grid?.getVisibleRows() ?? null;
		if (!rowMap) return range;
		const norm = normalizeRange(range);
		const startV = norm.s.r;
		const endV = norm.e.r;
		if (startV < 0 || endV >= rowMap.length) return null;
		let minR = rowMap[startV];
		if (minR === undefined) return null;
		let maxR = minR;
		for (let vr = startV + 1; vr <= endV; vr += 1) {
			const actual = rowMap[vr];
			if (actual === undefined) return null;
			if (actual < minR) minR = actual;
			if (actual > maxR) maxR = actual;
		}
		// Only emit a single range when mapped source rows form one contiguous block.
		if (maxR - minR !== endV - startV) return null;
		return {
			s: { r: minR, c: norm.s.c },
			e: { r: maxR, c: norm.e.c },
		};
	}

	private renderSheetTabs(): void {
		clearElement(this.tabsBarEl);
		const doc = this.tabsBarEl.ownerDocument;
		this.workbook.sheets.forEach((sheet, i) => {
			const active = i === this.activeSheetIndex;
			this.tabsBarEl.appendChild(makeBtn(doc, active ? "ne-excel-sheet-tab is-active" : "ne-excel-sheet-tab", sheet.name, () => this.switchSheet(i), { role: "tab", "aria-selected": String(active) }));
		});
	}

	private handleSelectionChange(anchor: CellCoord, range: CellRange): void {
		const sheet = this.getActiveSheet();
		this.currentAnchor = anchor;
		this.currentSelection = range;
		if (!sheet || (this.grid && this.grid.getVisibleRowCount() === 0)) {
			this.addressBadgeEl.textContent = sheet ? "—" : formatRangeAddress(range);
			this.formulaValueEl.textContent = "";
			this.formulaValueEl.removeAttribute("data-formula");
			this.formulaValueEl.removeAttribute("data-cell-address");
			this.currentStats = { count: 0, numericCount: 0, sum: 0, avg: 0, min: 0, max: 0 };
			this.statusStatsEl.textContent = sheet ? "Count: 0" : "";
			return;
		}
		const rowMap = this.grid?.getVisibleRows() ?? null;
		const actualAnchorR = rowMap ? (rowMap[anchor.r] ?? anchor.r) : anchor.r;
		const projected = this.getProjectedSelectionRange(range);
		this.addressBadgeEl.textContent = projected ? formatRangeAddress(projected) : "—";
		const cell = sheet.getCell(actualAnchorR, anchor.c);
		if (cell?.formula) {
			this.formulaValueEl.textContent = cell.text ? `${cell.formula}   →   ${cell.text}` : cell.formula;
			this.formulaValueEl.setAttribute("data-formula", cell.formula);
		} else {
			this.formulaValueEl.textContent = cell?.text ?? "";
			this.formulaValueEl.removeAttribute("data-formula");
		}
		this.formulaValueEl.setAttribute("data-cell-address", formatCellAddress(actualAnchorR, anchor.c));
		this.currentStats = computeSelectionStats(sheet, range, 200_000, rowMap);
		const s = this.currentStats;
		const parts = [`Count: ${s.count}`];
		if (s.numericCount > 0) parts.push(`Sum: ${formatStatNumber(s.sum)}`, `Avg: ${formatStatNumber(s.avg)}`, `Min: ${formatStatNumber(s.min)}`, `Max: ${formatStatNumber(s.max)}`);
		this.statusStatsEl.textContent = parts.join("  |  ");
	}

	private refreshFiguresDrawer(): void {
		clearElement(this.figuresBodyEl);
		const sheet = this.getActiveSheet();
		const totalCount = (sheet?.charts.length ?? 0) + (sheet?.images.length ?? 0);
		if (!sheet || totalCount === 0) {
			this.figuresToggleBtnEl.classList.add("ne-excel-hidden");
			this.figuresDrawerEl.classList.add("ne-excel-hidden");
			this.figuresOpen = false;
			return;
		}
		this.figuresToggleBtnEl.classList.remove("ne-excel-hidden");
		this.figuresToggleBtnEl.textContent = t("excel.figuresCount", { count: totalCount });
		const doc = this.figuresBodyEl.ownerDocument;
		for (const chart of sheet.charts) {
			const card = makeEl(doc, "figure", "ne-excel-figure-card ne-office-paper");
			const svg = renderOoxmlChartToSvg(chart.chartXml, { theme: this.workbook.theme, doc });
			if (svg) { svg.classList.add("ne-chart", "ne-preserve-color"); card.appendChild(svg); }
			card.appendChild(makeEl(doc, "figcaption", "ne-excel-figure-caption", chart.title));
			this.figuresBodyEl.appendChild(card);
		}
		for (const image of sheet.images) {
			const card = makeEl(doc, "figure", "ne-excel-figure-card ne-office-paper");
			card.append(
				makeEl(doc, "img", "ne-excel-figure-img ne-preserve-color", undefined, { src: createSafeMediaUrl(image.bytes, image.mimeType, this.blobUrls), alt: image.name }),
				makeEl(doc, "figcaption", "ne-excel-figure-caption", image.name)
			);
			this.figuresBodyEl.appendChild(card);
		}
	}

	getOutline(): DocumentOutlineItem[] { return this.outline.map((item) => ({ ...item })); }

	getCurrentLocation(): SessionLocationInfo | null {
		if (this.destroyed) return null;
		const sheet = this.getActiveSheet();
		if (!sheet) return null;
		if (this.grid && this.grid.getVisibleRowCount() > 0) {
			const projected = this.getProjectedSelectionRange();
			if (!projected) return null;
			const range = formatRangeAddress(projected);
			return {
				target: { kind: "sheet-range", sheet: sheet.name, range },
				label: `${sheet.name}!${range}`,
			};
		}
		return {
			target: { kind: "sheet", sheet: sheet.name },
			label: sheet.name,
		};
	}

	getQuoteExcerpt(): SessionQuoteExcerpt | null {
		const loc = this.getCurrentLocation();
		const sheet = this.getActiveSheet();
		if (!loc || !sheet) return null;
		if (this.grid && this.grid.getVisibleRowCount() === 0) return null;

		const rowMap = this.grid?.getVisibleRows() ?? null;
		const rowLimit = rowMap ? rowMap.length : sheet.rowCount;
		const norm = normalizeRange(this.currentSelection);
		const cappedRange: CellRange = {
			s: norm.s,
			e: {
				r: Math.min(norm.e.r, norm.s.r + MAX_QUOTE_ROWS - 1),
				c: Math.min(norm.e.c, norm.s.c + MAX_QUOTE_COLS - 1),
			},
		};

		let hasNonEmptyCell = false;
		const endR = Math.min(rowLimit - 1, cappedRange.e.r);
		const endC = Math.min(sheet.colCount - 1, cappedRange.e.c);
		outer: for (let r = Math.max(0, cappedRange.s.r); r <= endR; r += 1) {
			const actualR = rowMap ? rowMap[r] : r;
			if (actualR === undefined) continue;
			for (let c = Math.max(0, cappedRange.s.c); c <= endC; c += 1) {
				if ((sheet.getCell(actualR, c)?.text ?? "").trim()) {
					hasNonEmptyCell = true;
					break outer;
				}
			}
		}

		if (hasNonEmptyCell) {
			const table = rangeToMarkdownTable(sheet, cappedRange, rowMap).trim();
			if (table) {
				return { text: table, target: loc.target, label: loc.label };
			}
		}

		const actualAnchorR = rowMap ? (rowMap[this.currentAnchor.r] ?? this.currentAnchor.r) : this.currentAnchor.r;
		const actualStartR = rowMap ? (rowMap[norm.s.r] ?? norm.s.r) : norm.s.r;
		const activeCell =
			sheet.getCell(actualAnchorR, this.currentAnchor.c) ??
			sheet.getCell(actualStartR, norm.s.c);
		const fallbackText =
			(activeCell?.text || activeCell?.formula || "").trim() || getSelectedTextWithin(this.rootEl);
		if (!fallbackText) return null;
		return { text: fallbackText, target: loc.target, label: loc.label };
	}

	navigateTo(target: EmbedSubpathTarget): boolean {
		if (this.destroyed || (target.kind !== "sheet" && target.kind !== "sheet-range")) return false;
		const rawSheet = target.sheet.trim();
		const unquotedSheet =
			rawSheet.startsWith("'") && rawSheet.endsWith("'") && rawSheet.length >= 2
				? rawSheet.slice(1, -1).replace(/''/g, "'").trim()
				: rawSheet;
		const exact = this.workbook.sheets.findIndex((s) => s.name === unquotedSheet);
		const idx = exact >= 0 ? exact : this.workbook.sheets.findIndex((s) => s.name.trim().toLowerCase() === unquotedSheet.toLowerCase());
		if (idx < 0 || !this.switchSheet(idx)) return false;
		if (target.kind === "sheet-range") {
			const sheet = this.workbook.sheets[idx];
			const parsed = sheet ? parseA1Range(target.range, sheet.rowCount, sheet.colCount) : null;
			if (parsed) this.grid?.selectRange(parsed, true);
		}
		return true;
	}

	search(query: string): DocumentSearchMatch[] {
		this.clearSearch();
		const needle = query.trim().toLowerCase();
		if (!needle || this.destroyed) return [];
		const hits: InternalExcelSearchHit[] = [];
		outer: for (let sIdx = 0; sIdx < this.workbook.sheets.length; sIdx += 1) {
			const sheet = this.workbook.sheets[sIdx];
			if (!sheet) continue;
			for (let r = 0; r < sheet.rowCount; r += 1) {
				for (let c = 0; c < sheet.colCount; c += 1) {
					const cell = sheet.getCell(r, c);
					if (!cell || !`${cell.text} ${cell.formula ?? ""}`.toLowerCase().includes(needle)) continue;
					const addr = formatCellAddress(r, c);
					const idx = hits.length;
					hits.push({
						sheetIndex: sIdx, r, c,
						match: { id: `excel-match-${idx}`, index: idx, locationLabel: `${sheet.name}!${addr}`, subpath: formatEmbedSubpath({ kind: "sheet-range", sheet: sheet.name, range: addr }), snippet: cell.text || cell.formula || "" },
					});
					if (hits.length >= MAX_SEARCH_MATCHES) break outer;
				}
			}
		}
		this.searchHits = hits;
		return hits.map((h) => h.match);
	}

	highlightMatch(matchIndex: number): void {
		const hit = this.searchHits[matchIndex];
		if (!hit || this.destroyed) return;
		if (hit.sheetIndex !== this.activeSheetIndex) this.switchSheet(hit.sheetIndex);
		this.grid?.setHighlightedCell({ r: hit.r, c: hit.c });
	}
	clearSearch(): void { this.searchHits = []; this.grid?.setHighlightedCell(null); }
	setZoom(scale: number): void {
		this.zoom = clamp(Number(scale.toFixed(2)), 0.5, 3);
		this.rootEl.style.setProperty("--ne-excel-zoom", String(this.zoom));
	}
	getZoom(): number { return this.zoom; }
	prepareForPrint(): () => void {
		this.printSheetEl?.remove();
		this.printSheetEl = null;
		const sheet = this.getActiveSheet();
		if (!sheet || this.destroyed) return () => {};

		const doc = this.rootEl.ownerDocument;
		const printHost = makeEl(doc, "section", "ne-excel-print-sheet ne-office-paper");

		const rowMap = this.grid?.getVisibleRows() ?? null;
		const totalVisibleRows = rowMap ? rowMap.length : sheet.rowCount;
		const norm = normalizeRange(this.currentSelection);
		const hasMultiCellSelection = norm.s.r !== norm.e.r || norm.s.c !== norm.e.c;

		const startVr = hasMultiCellSelection ? clamp(norm.s.r, 0, Math.max(0, totalVisibleRows - 1)) : 0;
		const rawEndVr = hasMultiCellSelection ? clamp(norm.e.r, startVr, Math.max(0, totalVisibleRows - 1)) : Math.max(0, totalVisibleRows - 1);
		const startC = hasMultiCellSelection ? clamp(norm.s.c, 0, Math.max(0, sheet.colCount - 1)) : 0;
		const rawEndC = hasMultiCellSelection ? clamp(norm.e.c, startC, Math.max(0, sheet.colCount - 1)) : Math.max(0, sheet.colCount - 1);

		const targetRowCount = totalVisibleRows > 0 ? rawEndVr - startVr + 1 : 0;
		const targetColCount = sheet.colCount > 0 ? rawEndC - startC + 1 : 0;
		const rowLimit = Math.min(targetRowCount, MAX_PRINT_ROWS);
		const colLimit = Math.min(targetColCount, MAX_PRINT_COLS);
		const rowsTruncated = targetRowCount > rowLimit;
		const colsTruncated = targetColCount > colLimit;

		const projected = hasMultiCellSelection ? this.getProjectedSelectionRange(norm) : null;
		const titleText = hasMultiCellSelection
			? `${sheet.name} (${formatRangeAddress(projected ?? norm)})`
			: sheet.name;
		printHost.appendChild(makeEl(doc, "h2", "ne-excel-print-title", titleText));

		if (rowsTruncated || colsTruncated) {
			const noticeText = `Showing first ${rowLimit} of ${targetRowCount} rows and ${colLimit} of ${targetColCount} columns. Select a smaller cell range to print a specific area.`;
			printHost.appendChild(makeEl(doc, "p", "ne-excel-print-notice", noticeText));
			showNotice(noticeText);
		}

		const table = makeEl(doc, "table", "ne-excel-print-table");
		const tbody = createEl("tbody");
		for (let offsetR = 0; offsetR < rowLimit; offsetR += 1) {
			const vr = startVr + offsetR;
			const actualR = rowMap ? (rowMap[vr] ?? vr) : vr;
			const tr = createEl("tr");
			for (let offsetC = 0; offsetC < colLimit; offsetC += 1) {
				const c = startC + offsetC;
				const cell = sheet.getCell(actualR, c);
				tr.appendChild(makeEl(doc, !hasMultiCellSelection && vr === 0 ? "th" : "td", undefined, cell?.text ?? ""));
			}
			tbody.appendChild(tr);
		}
		table.appendChild(tbody);
		printHost.appendChild(table);
		this.rootEl.appendChild(printHost);
		this.printSheetEl = printHost;

		return () => {
			printHost.remove();
			if (this.printSheetEl === printHost) this.printSheetEl = null;
		};
	}
	setThemeMode(mode: ViewerThemeMode): void {
		this.rootEl.classList.toggle("ne-office-smart-dark", mode === "smart-dark");
		this.rootEl.setAttribute("data-theme-mode", mode);
	}
	toMarkdown(): string {
		const sections: string[] = [];
		for (const sheet of this.workbook.sheets) {
			if (sheet.rowCount === 0 || sheet.colCount === 0) continue;
			const table = rangeToMarkdownTable(sheet, { s: { r: 0, c: 0 }, e: { r: Math.min(sheet.rowCount - 1, MAX_MD_ROWS - 1), c: Math.min(sheet.colCount - 1, MAX_MD_COLS - 1) } });
			if (table) sections.push(`## ${sheet.name}\n\n${table}`);
		}
		return sections.join("\n\n");
	}
	destroy(): void {
		if (this.destroyed) return;
		this.closeColumnFilterPopover();
		this.destroyed = true;
		this.printSheetEl?.remove();
		this.printSheetEl = null;
		this.grid?.destroy();
		revokeBlobUrls(this.blobUrls);
		this.blobUrls.length = 0;
		this.rootEl.remove();
	}
}
