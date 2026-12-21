import { Notice } from "obsidian";
import {
	formatEmbedSubpath,
	type DocumentOutlineItem,
	type DocumentSearchMatch,
	type EmbedSubpathTarget,
	type FormatRenderSession,
	type SanitizationReport,
	type ViewerThemeMode,
} from "../../contracts/types";
import { renderOoxmlChartToSvg } from "../../core/ooxml-charts";
import {
	computeSelectionStats,
	formatCellAddress,
	formatRangeAddress,
	formatRangeEmbedLink,
	formatStatNumber,
	parseA1Range,
	rangeToMarkdownTable,
	rangeToTsv,
	type CellCoord,
	type CellRange,
	type ParsedSheetModel,
	type SelectionStats,
} from "./excel-utils";
import { VirtualExcelGrid } from "./virtual-grid";
import type { ParsedWorkbookModel } from "./workbook-loader";

const MAX_MARKDOWN_EXPORT_ROWS = 200;
const MAX_MARKDOWN_EXPORT_COLS = 30;
const MAX_SEARCH_MATCHES = 2000;

export interface ExcelSessionInit {
	containerEl: HTMLElement;
	filePath: string;
	workbook: ParsedWorkbookModel;
	themeMode: ViewerThemeMode;
	onOutlineChange?: (items: DocumentOutlineItem[]) => void;
}

interface InternalExcelSearchHit {
	match: DocumentSearchMatch;
	sheetIndex: number;
	r: number;
	c: number;
}

function clearElement(el: HTMLElement): void {
	while (el.firstChild) {
		el.removeChild(el.firstChild);
	}
}

function uint8ToBase64(bytes: Uint8Array): string {
	const chunkSize = 0x8000;
	const parts: string[] = [];
	for (let i = 0; i < bytes.byteLength; i += chunkSize) {
		const slice = bytes.subarray(i, Math.min(i + chunkSize, bytes.byteLength));
		parts.push(String.fromCharCode(...slice));
	}
	return btoa(parts.join(""));
}

function toExactArrayBuffer(bytes: Uint8Array): ArrayBuffer {
	const copy = new ArrayBuffer(bytes.byteLength);
	new Uint8Array(copy).set(bytes);
	return copy;
}

async function copyTextWithNotice(text: string, noticeMsg: string): Promise<boolean> {
	if (
		typeof navigator === "undefined" ||
		!navigator.clipboard ||
		typeof navigator.clipboard.writeText !== "function"
	) {
		return false;
	}
	try {
		await navigator.clipboard.writeText(text);
		try {
			new Notice(noticeMsg);
		} catch {
			// Ignore Notice failures outside Obsidian.
		}
		return true;
	} catch {
		return false;
	}
}

export class ExcelRenderSession implements FormatRenderSession {
	readonly family = "excel" as const;
	readonly sanitizationReport: SanitizationReport;

	private readonly filePath: string;
	private readonly workbook: ParsedWorkbookModel;
	private readonly outline: DocumentOutlineItem[];

	private readonly rootEl: HTMLElement;
	private readonly addressBadgeEl: HTMLElement;
	private readonly formulaValueEl: HTMLElement;
	private readonly figuresToggleBtnEl: HTMLButtonElement;
	private readonly figuresDrawerEl: HTMLElement;
	private readonly figuresBodyEl: HTMLElement;
	private readonly tabsBarEl: HTMLElement;
	private readonly statusStatsEl: HTMLElement;
	private readonly grid: VirtualExcelGrid | null;

	private activeSheetIndex = 0;
	private currentSelection: CellRange = { s: { r: 0, c: 0 }, e: { r: 0, c: 0 } };
	private currentStats: SelectionStats = {
		count: 0,
		numericCount: 0,
		sum: 0,
		avg: 0,
		min: 0,
		max: 0,
	};
	private figuresOpen = false;
	private searchHits: InternalExcelSearchHit[] = [];
	private blobUrls: string[] = [];
	private destroyed = false;

	constructor(init: ExcelSessionInit) {
		this.filePath = init.filePath;
		this.workbook = init.workbook;
		this.sanitizationReport = init.workbook.sanitizationReport;

		this.outline = init.workbook.sheets.map((sheet, idx) => ({
			id: `sheet-${idx}`,
			title: sheet.name,
			level: 1,
			subpath: formatEmbedSubpath({ kind: "sheet", sheet: sheet.name }),
			target: { kind: "sheet", sheet: sheet.name },
		}));

		const doc = init.containerEl.ownerDocument;
		clearElement(init.containerEl);

		this.rootEl = doc.createElement("div");
		this.rootEl.classList.add("ne-excel-root");

		// Top formula & action bar
		const topBar = doc.createElement("div");
		topBar.classList.add("ne-excel-formula-bar");

		this.addressBadgeEl = doc.createElement("span");
		this.addressBadgeEl.classList.add("ne-excel-address-badge");
		this.addressBadgeEl.textContent = "A1";

		const fxLabel = doc.createElement("span");
		fxLabel.classList.add("ne-excel-fx-label");
		fxLabel.textContent = "Fx";

		this.formulaValueEl = doc.createElement("div");
		this.formulaValueEl.classList.add("ne-excel-formula-value");

		const actionsGroup = doc.createElement("div");
		actionsGroup.classList.add("ne-excel-actions");

		const copyMdBtn = doc.createElement("button");
		copyMdBtn.type = "button";
		copyMdBtn.classList.add("ne-excel-btn", "ne-excel-copy-md-btn");
		copyMdBtn.textContent = "Copy as Markdown table";
		copyMdBtn.addEventListener("click", () => {
			const sheet = this.getActiveSheet();
			if (!sheet) {
				return;
			}
			const md = rangeToMarkdownTable(sheet, this.currentSelection);
			void copyTextWithNotice(md, "Copied selection as Markdown table.");
		});

		const copyTsvBtn = doc.createElement("button");
		copyTsvBtn.type = "button";
		copyTsvBtn.classList.add("ne-excel-btn", "ne-excel-copy-tsv-btn");
		copyTsvBtn.textContent = "Copy as TSV";
		copyTsvBtn.addEventListener("click", () => {
			const sheet = this.getActiveSheet();
			if (!sheet) {
				return;
			}
			const tsv = rangeToTsv(sheet, this.currentSelection);
			void copyTextWithNotice(tsv, "Copied selection as TSV.");
		});

		const copyEmbedBtn = doc.createElement("button");
		copyEmbedBtn.type = "button";
		copyEmbedBtn.classList.add("ne-excel-btn", "ne-excel-copy-embed-btn");
		copyEmbedBtn.textContent = "Copy range embed link";
		copyEmbedBtn.addEventListener("click", () => {
			const sheet = this.getActiveSheet();
			if (!sheet) {
				return;
			}
			const link = formatRangeEmbedLink(this.filePath, sheet.name, this.currentSelection);
			void copyTextWithNotice(link, "Copied range embed link.");
		});

		this.figuresToggleBtnEl = doc.createElement("button");
		this.figuresToggleBtnEl.type = "button";
		this.figuresToggleBtnEl.classList.add("ne-excel-btn", "ne-excel-figures-btn", "ne-excel-hidden");
		this.figuresToggleBtnEl.textContent = "Sheet charts & figures";
		this.figuresToggleBtnEl.addEventListener("click", () => {
			this.figuresOpen = !this.figuresOpen;
			this.figuresDrawerEl.classList.toggle("ne-excel-hidden", !this.figuresOpen);
			this.figuresToggleBtnEl.classList.toggle("is-active", this.figuresOpen);
		});

		actionsGroup.appendChild(copyMdBtn);
		actionsGroup.appendChild(copyTsvBtn);
		actionsGroup.appendChild(copyEmbedBtn);
		actionsGroup.appendChild(this.figuresToggleBtnEl);

		topBar.appendChild(this.addressBadgeEl);
		topBar.appendChild(fxLabel);
		topBar.appendChild(this.formulaValueEl);
		topBar.appendChild(actionsGroup);
		this.rootEl.appendChild(topBar);

		// Prepare bottom footer elements before constructing VirtualExcelGrid,
		// because VirtualExcelGrid synchronously triggers onSelectionChange during init.
		const footerBar = doc.createElement("div");
		footerBar.classList.add("ne-excel-footer-bar");

		this.tabsBarEl = doc.createElement("div");
		this.tabsBarEl.classList.add("ne-excel-sheet-tabs");
		this.tabsBarEl.setAttribute("role", "tablist");

		this.statusStatsEl = doc.createElement("div");
		this.statusStatsEl.classList.add("ne-excel-status-stats");

		footerBar.appendChild(this.tabsBarEl);
		footerBar.appendChild(this.statusStatsEl);

		// Main body containing virtualized grid & collapsible charts/figures drawer
		const mainArea = doc.createElement("div");
		mainArea.classList.add("ne-excel-main-area");

		const firstSheet = init.workbook.sheets[0];
		if (firstSheet) {
			this.grid = new VirtualExcelGrid(mainArea, firstSheet, {
				onSelectionChange: (anchor, range) => {
					this.handleSelectionChange(anchor, range);
				},
			});
		} else {
			this.grid = null;
			const emptyEl = doc.createElement("div");
			emptyEl.classList.add("ne-excel-empty");
			emptyEl.textContent = "No worksheets found in this workbook.";
			mainArea.appendChild(emptyEl);
		}

		this.figuresDrawerEl = doc.createElement("aside");
		this.figuresDrawerEl.classList.add("ne-excel-figures-drawer", "ne-excel-hidden");
		const figuresHeader = doc.createElement("div");
		figuresHeader.classList.add("ne-excel-figures-header");
		figuresHeader.textContent = "Sheet charts & figures";
		this.figuresBodyEl = doc.createElement("div");
		this.figuresBodyEl.classList.add("ne-excel-figures-body");
		this.figuresDrawerEl.appendChild(figuresHeader);
		this.figuresDrawerEl.appendChild(this.figuresBodyEl);
		mainArea.appendChild(this.figuresDrawerEl);

		this.rootEl.appendChild(mainArea);
		this.rootEl.appendChild(footerBar);

		init.containerEl.appendChild(this.rootEl);

		this.renderSheetTabs();
		this.refreshFiguresDrawer();
		this.setThemeMode(init.themeMode);
		init.onOutlineChange?.(this.getOutline());
	}

	getActiveSheet(): ParsedSheetModel | null {
		return this.workbook.sheets[this.activeSheetIndex] ?? null;
	}

	getActiveSheetIndex(): number {
		return this.activeSheetIndex;
	}

	getSelectionStats(): SelectionStats {
		return { ...this.currentStats };
	}

	selectRange(range: CellRange): void {
		this.grid?.selectRange(range, true);
	}

	switchSheet(index: number): boolean {
		if (index < 0 || index >= this.workbook.sheets.length || this.destroyed) {
			return false;
		}
		this.activeSheetIndex = index;
		const sheet = this.workbook.sheets[index];
		if (sheet && this.grid) {
			this.grid.setSheet(sheet);
		}
		this.renderSheetTabs();
		this.refreshFiguresDrawer();
		return true;
	}

	private renderSheetTabs(): void {
		clearElement(this.tabsBarEl);
		const doc = this.tabsBarEl.ownerDocument;
		for (let i = 0; i < this.workbook.sheets.length; i += 1) {
			const sheet = this.workbook.sheets[i];
			if (!sheet) {
				continue;
			}
			const tab = doc.createElement("button");
			tab.type = "button";
			tab.classList.add("ne-excel-sheet-tab");
			tab.setAttribute("role", "tab");
			const isActive = i === this.activeSheetIndex;
			tab.setAttribute("aria-selected", isActive ? "true" : "false");
			if (isActive) {
				tab.classList.add("is-active");
			}
			tab.textContent = sheet.name;
			tab.addEventListener("click", () => {
				this.switchSheet(i);
			});
			this.tabsBarEl.appendChild(tab);
		}
	}

	private handleSelectionChange(anchor: CellCoord, range: CellRange): void {
		const sheet = this.getActiveSheet();
		this.currentSelection = range;

		this.addressBadgeEl.textContent = formatRangeAddress(range);

		if (!sheet) {
			this.formulaValueEl.textContent = "";
			this.statusStatsEl.textContent = "";
			return;
		}

		const cell = sheet.getCell(anchor.r, anchor.c);
		if (cell?.formula) {
			this.formulaValueEl.textContent = cell.text
				? `${cell.formula}   →   ${cell.text}`
				: cell.formula;
			this.formulaValueEl.setAttribute("data-formula", cell.formula);
		} else {
			this.formulaValueEl.textContent = cell?.text ?? "";
			this.formulaValueEl.removeAttribute("data-formula");
		}
		this.formulaValueEl.setAttribute("data-cell-address", formatCellAddress(anchor.r, anchor.c));

		this.currentStats = computeSelectionStats(sheet, range);
		const parts: string[] = [`Count: ${this.currentStats.count}`];
		if (this.currentStats.numericCount > 0) {
			parts.push(`Sum: ${formatStatNumber(this.currentStats.sum)}`);
			parts.push(`Avg: ${formatStatNumber(this.currentStats.avg)}`);
			parts.push(`Min: ${formatStatNumber(this.currentStats.min)}`);
			parts.push(`Max: ${formatStatNumber(this.currentStats.max)}`);
		}
		this.statusStatsEl.textContent = parts.join("  |  ");
	}

	private createSafeMediaUrl(bytes: Uint8Array, mimeType: string): string {
		if (
			typeof Blob !== "undefined" &&
			typeof URL !== "undefined" &&
			typeof URL.createObjectURL === "function"
		) {
			try {
				const url = URL.createObjectURL(
					new Blob([toExactArrayBuffer(bytes)], { type: mimeType })
				);
				this.blobUrls.push(url);
				return url;
			} catch {
				// Fall through to data URL in restricted environments.
			}
		}
		return `data:${mimeType};base64,${uint8ToBase64(bytes)}`;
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
		this.figuresToggleBtnEl.textContent = `Sheet charts & figures (${totalCount})`;

		const doc = this.figuresBodyEl.ownerDocument;

		for (const chart of sheet.charts) {
			const card = doc.createElement("figure");
			card.classList.add("ne-excel-figure-card", "ne-office-paper");
			const svg = renderOoxmlChartToSvg(chart.chartXml, {
				theme: this.workbook.theme,
				doc,
			});
			if (svg) {
				svg.classList.add("ne-chart", "ne-preserve-color");
				card.appendChild(svg);
			}
			const caption = doc.createElement("figcaption");
			caption.classList.add("ne-excel-figure-caption");
			caption.textContent = chart.title;
			card.appendChild(caption);
			this.figuresBodyEl.appendChild(card);
		}

		for (const image of sheet.images) {
			const card = doc.createElement("figure");
			card.classList.add("ne-excel-figure-card", "ne-office-paper");
			const imgEl = doc.createElement("img");
			imgEl.classList.add("ne-excel-figure-img", "ne-preserve-color");
			imgEl.setAttribute("src", this.createSafeMediaUrl(image.bytes, image.mimeType));
			imgEl.setAttribute("alt", image.name);
			card.appendChild(imgEl);
			const caption = doc.createElement("figcaption");
			caption.classList.add("ne-excel-figure-caption");
			caption.textContent = image.name;
			card.appendChild(caption);
			this.figuresBodyEl.appendChild(card);
		}
	}

	getOutline(): DocumentOutlineItem[] {
		return this.outline.map((item) => ({ ...item }));
	}

	private findSheetIndexByName(sheetName: string): number {
		const exact = this.workbook.sheets.findIndex((s) => s.name === sheetName);
		if (exact >= 0) {
			return exact;
		}
		const lower = sheetName.trim().toLowerCase();
		return this.workbook.sheets.findIndex((s) => s.name.trim().toLowerCase() === lower);
	}

	navigateTo(target: EmbedSubpathTarget): boolean {
		if (this.destroyed) {
			return false;
		}
		if (target.kind === "sheet") {
			const idx = this.findSheetIndexByName(target.sheet);
			if (idx < 0) {
				return false;
			}
			return this.switchSheet(idx);
		}
		if (target.kind === "sheet-range") {
			const idx = this.findSheetIndexByName(target.sheet);
			if (idx < 0) {
				return false;
			}
			this.switchSheet(idx);
			const sheet = this.workbook.sheets[idx];
			if (!sheet) {
				return false;
			}
			const parsed = parseA1Range(target.range, sheet.rowCount, sheet.colCount);
			if (parsed) {
				this.grid?.selectRange(parsed, true);
			}
			return true;
		}
		return false;
	}

	search(query: string): DocumentSearchMatch[] {
		this.clearSearch();
		const trimmed = query.trim();
		if (!trimmed || this.destroyed) {
			return [];
		}

		const needle = trimmed.toLowerCase();
		const hits: InternalExcelSearchHit[] = [];

		for (let sIdx = 0; sIdx < this.workbook.sheets.length; sIdx += 1) {
			const sheet = this.workbook.sheets[sIdx];
			if (!sheet) {
				continue;
			}
			for (let r = 0; r < sheet.rowCount; r += 1) {
				for (let c = 0; c < sheet.colCount; c += 1) {
					const cell = sheet.getCell(r, c);
					if (!cell) {
						continue;
					}
					const hay = `${cell.text} ${cell.formula ?? ""}`.toLowerCase();
					if (hay.includes(needle)) {
						const addr = formatCellAddress(r, c);
						const idx = hits.length;
						hits.push({
							sheetIndex: sIdx,
							r,
							c,
							match: {
								id: `excel-match-${idx}`,
								index: idx,
								locationLabel: `${sheet.name}!${addr}`,
								subpath: formatEmbedSubpath({
									kind: "sheet-range",
									sheet: sheet.name,
									range: addr,
								}),
								snippet: cell.text || cell.formula || "",
							},
						});
						if (hits.length >= MAX_SEARCH_MATCHES) {
							this.searchHits = hits;
							return hits.map((h) => h.match);
						}
					}
				}
			}
		}

		this.searchHits = hits;
		return hits.map((h) => h.match);
	}

	highlightMatch(matchIndex: number): void {
		const hit = this.searchHits[matchIndex];
		if (!hit || this.destroyed) {
			return;
		}
		if (hit.sheetIndex !== this.activeSheetIndex) {
			this.switchSheet(hit.sheetIndex);
		}
		this.grid?.setHighlightedCell({ r: hit.r, c: hit.c });
	}

	clearSearch(): void {
		this.searchHits = [];
		this.grid?.setHighlightedCell(null);
	}

	setZoom(scale: number): void {
		const clamped = Math.min(3, Math.max(0.5, Number(scale.toFixed(2))));
		this.rootEl.style.setProperty("--ne-excel-zoom", String(clamped));
	}

	setThemeMode(mode: ViewerThemeMode): void {
		this.rootEl.classList.toggle("ne-office-smart-dark", mode === "smart-dark");
		this.rootEl.setAttribute("data-theme-mode", mode);
	}

	toMarkdown(): string {
		const sections: string[] = [];
		for (const sheet of this.workbook.sheets) {
			if (sheet.rowCount === 0 || sheet.colCount === 0) {
				continue;
			}
			const endR = Math.min(sheet.rowCount - 1, MAX_MARKDOWN_EXPORT_ROWS - 1);
			const endC = Math.min(sheet.colCount - 1, MAX_MARKDOWN_EXPORT_COLS - 1);
			const table = rangeToMarkdownTable(sheet, {
				s: { r: 0, c: 0 },
				e: { r: endR, c: endC },
			});
			if (table) {
				sections.push(`## ${sheet.name}\n\n${table}`);
			}
		}
		return sections.join("\n\n");
	}

	destroy(): void {
		if (this.destroyed) {
			return;
		}
		this.destroyed = true;
		this.grid?.destroy();
		for (const url of this.blobUrls) {
			if (typeof URL !== "undefined" && typeof URL.revokeObjectURL === "function") {
				try {
					URL.revokeObjectURL(url);
				} catch {
					// Ignore revoke failures.
				}
			}
		}
		this.blobUrls.length = 0;
		this.rootEl.remove();
	}
}
