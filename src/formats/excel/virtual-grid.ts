import { clamp, clearElement, makeEl, setCssVars } from "../../utils/dom";
import {
	buildCumulativeOffsets,
	colIndexToLetter,
	findOffsetIndex,
	normalizeRange,
	type CellBorderEdge,
	type CellCoord,
	type CellRange,
	type ParsedSheetModel,
} from "./excel-utils";

const ROW_HEADER_W = 52;
const COL_HEADER_H = 28;
const DEFAULT_VIEW_W = 820;
const DEFAULT_VIEW_H = 520;
const OVERSCAN = 2;
const MIN_COL_WIDTH_PX = 36;
const MAX_COL_WIDTH_PX = 640;

export interface VirtualGridCallbacks {
	onSelectionChange: (anchor: CellCoord, range: CellRange) => void;
	onNavigateHyperlink?: (target: string) => void;
}

function formatBorderCss(edge: CellBorderEdge): string {
	const color = edge.color ?? "#1f2937";
	switch (edge.style) {
		case "thin": return `1px solid ${color}`;
		case "medium": return `2px solid ${color}`;
		case "thick": return `3px solid ${color}`;
		case "dashed": return `1px dashed ${color}`;
		case "dotted": return `1px dotted ${color}`;
		case "double": return `3px double ${color}`;
	}
}
interface MergeLookup {
	originByKey: Map<string, CellRange>;
	coveredByOrigin: Map<string, CellRange>;
	hugeMerges: CellRange[];
}
const cellKey = (r: number, c: number): string => `${r}:${c}`;

function buildMergeLookup(merges: readonly CellRange[]): MergeLookup {
	const originByKey = new Map<string, CellRange>();
	const coveredByOrigin = new Map<string, CellRange>();
	const hugeMerges: CellRange[] = [];
	for (const raw of merges) {
		const m = normalizeRange(raw);
		originByKey.set(cellKey(m.s.r, m.s.c), m);
		if ((m.e.r - m.s.r + 1) * (m.e.c - m.s.c + 1) > 50_000) { hugeMerges.push(m); continue; }
		for (let r = m.s.r; r <= m.e.r; r += 1) {
			for (let c = m.s.c; c <= m.e.c; c += 1) {
				if (r !== m.s.r || c !== m.s.c) coveredByOrigin.set(cellKey(r, c), m);
			}
		}
	}
	return { originByKey, coveredByOrigin, hugeMerges };
}

export class VirtualExcelGrid {
	readonly containerEl: HTMLElement;
	private readonly scrollViewportEl: HTMLElement;
	private readonly canvasSizerEl: HTMLElement;
	private readonly cornerHeaderEl: HTMLElement;
	private readonly colHeadersTrackEl: HTMLElement;
	private readonly rowHeadersTrackEl: HTMLElement;
	private readonly bodyLayerEl: HTMLElement;
	private readonly frozenTopLayerEl: HTMLElement;
	private readonly frozenLeftLayerEl: HTMLElement;
	private readonly frozenCornerLayerEl: HTMLElement;
	private readonly callbacks: VirtualGridCallbacks;
	private sheet: ParsedSheetModel;
	private merges: MergeLookup;
	private anchor: CellCoord = { r: 0, c: 0 };
	private focus: CellCoord = { r: 0, c: 0 };
	private selection: CellRange = { s: { r: 0, c: 0 }, e: { r: 0, c: 0 } };
	private highlightedCell: CellCoord | null = null;
	private isPointerSelecting = false;
	private activeColResize: { colIndex: number; startX: number; startWidth: number } | null = null;
	private colResizeMoveListener: ((evt: MouseEvent) => void) | null = null;
	private colResizeUpListener: (() => void) | null = null;
	private destroyed = false;
	private scrollListener: (() => void) | null = null;
	private pointerUpListener: (() => void) | null = null;
	private keydownListener: ((evt: KeyboardEvent) => void) | null = null;
	private resizeObserver: ResizeObserver | null = null;
	private rafId: number | null = null;

	constructor(parentEl: HTMLElement, sheet: ParsedSheetModel, callbacks: VirtualGridCallbacks) {
		this.sheet = sheet;
		this.merges = buildMergeLookup(sheet.merges);
		this.callbacks = callbacks;
		const doc = parentEl.ownerDocument;
		this.containerEl = makeEl(doc, "div", "ne-excel-grid-shell ne-office-paper");
		this.containerEl.tabIndex = 0;
		this.scrollViewportEl = makeEl(doc, "div", "ne-excel-viewport");
		this.canvasSizerEl = makeEl(doc, "div", "ne-excel-canvas-sizer");
		this.bodyLayerEl = makeEl(doc, "div", "ne-excel-cells-layer");
		this.frozenTopLayerEl = makeEl(doc, "div", "ne-excel-frozen-top");
		this.frozenLeftLayerEl = makeEl(doc, "div", "ne-excel-frozen-left");
		this.frozenCornerLayerEl = makeEl(doc, "div", "ne-excel-frozen-corner");
		this.colHeadersTrackEl = makeEl(doc, "div", "ne-excel-col-headers");
		this.rowHeadersTrackEl = makeEl(doc, "div", "ne-excel-row-headers");
		this.cornerHeaderEl = makeEl(doc, "div", "ne-excel-corner-header");
		this.canvasSizerEl.append(this.bodyLayerEl, this.frozenTopLayerEl, this.frozenLeftLayerEl, this.frozenCornerLayerEl, this.colHeadersTrackEl, this.rowHeadersTrackEl, this.cornerHeaderEl);
		this.scrollViewportEl.appendChild(this.canvasSizerEl);
		this.containerEl.appendChild(this.scrollViewportEl);
		parentEl.appendChild(this.containerEl);

		this.bindEvents();
		this.applySheetGeometry();
		this.renderWindow();
		this.callbacks.onSelectionChange(this.anchor, this.selection);
	}

	private bindEvents(): void {
		this.scrollListener = () => {
			if (this.destroyed) return;
			if (typeof window !== "undefined" && typeof window.requestAnimationFrame === "function") {
				if (this.rafId !== null) return;
				this.rafId = window.requestAnimationFrame(() => { this.rafId = null; this.renderWindow(); });
			} else this.renderWindow();
		};
		this.scrollViewportEl.addEventListener("scroll", this.scrollListener, { passive: true });
		this.pointerUpListener = () => { this.isPointerSelecting = false; };
		this.containerEl.ownerDocument.addEventListener("mouseup", this.pointerUpListener);

		this.keydownListener = (evt: KeyboardEvent) => {
			if (this.destroyed || this.sheet.rowCount === 0 || this.sheet.colCount === 0) return;
			const dr = evt.key === "ArrowDown" ? 1 : evt.key === "ArrowUp" ? -1 : 0;
			const dc = evt.key === "ArrowRight" ? 1 : evt.key === "ArrowLeft" ? -1 : 0;
			if (dr === 0 && dc === 0) return;
			evt.preventDefault();
			const base = evt.shiftKey ? this.focus : this.anchor;
			const next: CellCoord = { r: clamp(base.r + dr, 0, this.sheet.rowCount - 1), c: clamp(base.c + dc, 0, this.sheet.colCount - 1) };
			this.focus = next;
			if (evt.shiftKey) this.selection = normalizeRange({ s: this.anchor, e: next });
			else { this.anchor = next; this.selection = { s: { ...next }, e: { ...next } }; }
			this.scrollCellIntoView(next.r, next.c);
			this.renderWindow();
			this.callbacks.onSelectionChange(this.anchor, this.selection);
		};
		this.containerEl.addEventListener("keydown", this.keydownListener);
		if (typeof ResizeObserver !== "undefined") {
			this.resizeObserver = new ResizeObserver(() => { if (!this.destroyed) this.renderWindow(); });
			this.resizeObserver.observe(this.scrollViewportEl);
		}
	}

	private applySheetGeometry(): void {
		setCssVars(this.canvasSizerEl, {
			"--ne-grid-width": `${ROW_HEADER_W + (this.sheet.colOffsets[this.sheet.colCount] ?? 0)}px`,
			"--ne-grid-height": `${COL_HEADER_H + (this.sheet.rowOffsets[this.sheet.rowCount] ?? 0)}px`,
			"--ne-frozen-w": `${this.sheet.colOffsets[this.sheet.frozenCols] ?? 0}px`,
			"--ne-frozen-h": `${this.sheet.rowOffsets[this.sheet.frozenRows] ?? 0}px`,
		});
	}

	setSheet(sheet: ParsedSheetModel): void {
		this.stopColumnResize();
		this.sheet = sheet;
		this.merges = buildMergeLookup(sheet.merges);
		this.anchor = { r: 0, c: 0 };
		this.focus = { r: 0, c: 0 };
		this.selection = { s: { r: 0, c: 0 }, e: { r: 0, c: 0 } };
		this.highlightedCell = null;
		this.scrollViewportEl.scrollTop = this.scrollViewportEl.scrollLeft = 0;
		this.applySheetGeometry();
		this.renderWindow();
		this.callbacks.onSelectionChange(this.anchor, this.selection);
	}

	getSelection(): { anchor: CellCoord; range: CellRange } { return { anchor: this.anchor, range: this.selection }; }

	selectRange(range: CellRange, scrollIntoView = true): void {
		if (this.sheet.rowCount === 0 || this.sheet.colCount === 0) return;
		const norm = normalizeRange(range);
		const clamped: CellRange = {
			s: { r: clamp(norm.s.r, 0, this.sheet.rowCount - 1), c: clamp(norm.s.c, 0, this.sheet.colCount - 1) },
			e: { r: clamp(norm.e.r, 0, this.sheet.rowCount - 1), c: clamp(norm.e.c, 0, this.sheet.colCount - 1) },
		};
		this.anchor = { ...clamped.s };
		this.focus = { ...clamped.e };
		this.selection = clamped;
		if (scrollIntoView) this.scrollCellIntoView(clamped.s.r, clamped.s.c);
		this.renderWindow();
		this.callbacks.onSelectionChange(this.anchor, this.selection);
	}

	setHighlightedCell(coord: CellCoord | null): void {
		this.highlightedCell = coord;
		if (coord) this.selectRange({ s: coord, e: coord }, true);
		else this.renderWindow();
	}

	scrollCellIntoView(r: number, c: number): void {
		const targetX = this.sheet.colOffsets[c] ?? 0;
		const targetY = this.sheet.rowOffsets[r] ?? 0;
		const usableW = Math.max(100, (this.scrollViewportEl.clientWidth || DEFAULT_VIEW_W) - ROW_HEADER_W);
		const usableH = Math.max(100, (this.scrollViewportEl.clientHeight || DEFAULT_VIEW_H) - COL_HEADER_H);
		if (targetY < this.scrollViewportEl.scrollTop || targetY > this.scrollViewportEl.scrollTop + usableH - 30) {
			this.scrollViewportEl.scrollTop = Math.max(0, targetY - Math.floor(usableH / 3));
		}
		if (targetX < this.scrollViewportEl.scrollLeft || targetX > this.scrollViewportEl.scrollLeft + usableW - 60) {
			this.scrollViewportEl.scrollLeft = Math.max(0, targetX - Math.floor(usableW / 3));
		}
	}

	private createCellElement(doc: Document, r: number, c: number, x: number, y: number, width: number, height: number, isMerged: boolean): HTMLElement {
		const cell = this.sheet.getCell(r, c);
		const link = cell?.hyperlink;
		const el = makeEl(doc, "div", "ne-excel-cell", link ? undefined : (cell?.text ?? ""), { role: "gridcell", "data-r": String(r), "data-c": String(c) });
		if (link) {
			const linkText = cell?.text || link.target;
			const attrs: Record<string, string> = { href: link.target };
			if (link.tooltip) attrs.title = link.tooltip;
			if (link.internal) {
				attrs["data-internal"] = "true";
			} else {
				attrs.target = "_blank";
				attrs.rel = "noopener noreferrer";
			}
			const anchorEl = makeEl(doc, "a", "ne-excel-link", linkText, attrs);
			anchorEl.addEventListener("mousedown", (evt: MouseEvent) => {
				evt.stopPropagation();
			});
			if (link.internal) {
				anchorEl.addEventListener("click", (evt: MouseEvent) => {
					evt.preventDefault();
					this.callbacks.onNavigateHyperlink?.(link.target);
				});
			}
			el.appendChild(anchorEl);
		}
		if (isMerged) el.classList.add("ne-excel-cell--merged");
		if (r >= this.selection.s.r && r <= this.selection.e.r && c >= this.selection.s.c && c <= this.selection.e.c) el.classList.add("is-selected");
		if (r === this.anchor.r && c === this.anchor.c) el.classList.add("is-anchor");
		if (this.highlightedCell?.r === r && this.highlightedCell.c === c) el.classList.add("is-search-hit");
		setCssVars(el, { "--ne-x": `${x}px`, "--ne-y": `${y}px`, "--ne-w": `${width}px`, "--ne-h": `${height}px` });

		const st = cell?.style;
		if (st) {
			if (st.bold) el.classList.add("ne-excel-cell--bold");
			if (st.italic) el.classList.add("ne-excel-cell--italic");
			if (st.underline) el.classList.add("ne-excel-cell--underline");
			if (st.strike) el.classList.add("ne-excel-cell--strike");
			if (st.align === "right" || st.align === "center") el.classList.add(`ne-excel-cell--${st.align}`);
			if (st.valign === "top" || st.valign === "middle" || st.valign === "bottom") el.classList.add(`ne-excel-cell--valign-${st.valign}`);
			if (st.wrapText) el.classList.add("ne-excel-cell--wrap");
			if (st.bgColor) { el.style.setProperty("--ne-cell-bg", st.bgColor); el.classList.add("ne-excel-cell--has-bg"); }
			if (st.textColor) { el.style.setProperty("--ne-cell-fg", st.textColor); el.classList.add("ne-excel-cell--has-fg"); }
			if (st.borders) {
				if (st.borders.top) { el.style.setProperty("--ne-border-top", formatBorderCss(st.borders.top)); el.classList.add("ne-excel-cell--border-top"); }
				if (st.borders.right) { el.style.setProperty("--ne-border-right", formatBorderCss(st.borders.right)); el.classList.add("ne-excel-cell--border-right"); }
				if (st.borders.bottom) { el.style.setProperty("--ne-border-bottom", formatBorderCss(st.borders.bottom)); el.classList.add("ne-excel-cell--border-bottom"); }
				if (st.borders.left) { el.style.setProperty("--ne-border-left", formatBorderCss(st.borders.left)); el.classList.add("ne-excel-cell--border-left"); }
			}
		}
		el.addEventListener("mousedown", (evt: MouseEvent) => {
			if (evt.button !== 0) return;
			this.focus = { r, c };
			if (evt.shiftKey) this.selection = normalizeRange({ s: this.anchor, e: this.focus });
			else { this.anchor = { r, c }; this.selection = { s: { r, c }, e: { r, c } }; this.isPointerSelecting = true; }
			this.renderWindow();
			this.callbacks.onSelectionChange(this.anchor, this.selection);
		});
		el.addEventListener("mouseenter", () => {
			if (!this.isPointerSelecting) return;
			this.focus = { r, c };
			this.selection = normalizeRange({ s: this.anchor, e: this.focus });
			this.renderWindow();
			this.callbacks.onSelectionChange(this.anchor, this.selection);
		});
		return el;
	}

	private renderCellRangeIntoLayer(layer: HTMLElement, doc: Document, rowStart: number, rowEnd: number, colStart: number, colEnd: number): void {
		clearElement(layer);
		if (rowEnd < rowStart || colEnd < colStart) return;
		const fragment = doc.createDocumentFragment();
		const renderedMergeOrigins = new Set<string>();

		const renderMergedCell = (merge: CellRange): void => {
			const originKey = cellKey(merge.s.r, merge.s.c);
			if (renderedMergeOrigins.has(originKey)) return;
			const sR = clamp(merge.s.r, 0, this.sheet.rowCount - 1);
			const sC = clamp(merge.s.c, 0, this.sheet.colCount - 1);
			const eR = clamp(merge.e.r, sR, this.sheet.rowCount - 1);
			const eC = clamp(merge.e.c, sC, this.sheet.colCount - 1);
			const w = (this.sheet.colOffsets[eC + 1] ?? 0) - (this.sheet.colOffsets[sC] ?? 0);
			const h = (this.sheet.rowOffsets[eR + 1] ?? 0) - (this.sheet.rowOffsets[sR] ?? 0);
			if (w <= 0 || h <= 0) return;
			renderedMergeOrigins.add(originKey);
			fragment.appendChild(this.createCellElement(doc, sR, sC, (this.sheet.colOffsets[sC] ?? 0) + ROW_HEADER_W, (this.sheet.rowOffsets[sR] ?? 0) + COL_HEADER_H, w, h, true));
		};

		for (let r = rowStart; r <= rowEnd; r += 1) {
			const rowH = this.sheet.rowHeights[r] ?? 0;
			if (rowH <= 0) continue;
			const y = (this.sheet.rowOffsets[r] ?? 0) + COL_HEADER_H;
			for (let c = colStart; c <= colEnd; c += 1) {
				const colW = this.sheet.colWidths[c] ?? 0;
				if (colW <= 0) continue;
				const key = cellKey(r, c);
				const merge = this.merges.coveredByOrigin.get(key) ?? this.merges.originByKey.get(key)
					?? (this.merges.hugeMerges.length > 0 ? this.merges.hugeMerges.find((m) => r >= m.s.r && r <= m.e.r && c >= m.s.c && c <= m.e.c) : undefined);
				if (merge) { renderMergedCell(merge); continue; }
				fragment.appendChild(this.createCellElement(doc, r, c, (this.sheet.colOffsets[c] ?? 0) + ROW_HEADER_W, y, colW, rowH, false));
			}
		}
		layer.appendChild(fragment);
	}

	private applyColumnWidth(colIndex: number, nextWidth: number): void {
		if (colIndex < 0 || colIndex >= this.sheet.colCount || this.destroyed) return;
		const clamped = clamp(Math.round(nextWidth), MIN_COL_WIDTH_PX, MAX_COL_WIDTH_PX);
		if (this.sheet.colWidths[colIndex] === clamped) return;
		this.sheet.colWidths[colIndex] = clamped;
		this.sheet.colOffsets = buildCumulativeOffsets(this.sheet.colWidths);
		this.applySheetGeometry();
		this.renderWindow();
	}

	private startColumnResize(colIndex: number, startX: number): void {
		this.stopColumnResize();
		const startWidth = this.sheet.colWidths[colIndex] ?? 0;
		if (startWidth <= 0) return;
		this.activeColResize = { colIndex, startX, startWidth };
		this.containerEl.classList.add("is-resizing-col");
		const doc = this.containerEl.ownerDocument;
		this.colResizeMoveListener = (evt: MouseEvent) => {
			if (this.destroyed || !this.activeColResize) return;
			const deltaX = evt.clientX - this.activeColResize.startX;
			this.applyColumnWidth(this.activeColResize.colIndex, this.activeColResize.startWidth + deltaX);
		};
		this.colResizeUpListener = () => {
			this.stopColumnResize();
		};
		doc.addEventListener("mousemove", this.colResizeMoveListener);
		doc.addEventListener("mouseup", this.colResizeUpListener);
	}

	private stopColumnResize(): void {
		const doc = this.containerEl.ownerDocument;
		if (this.colResizeMoveListener) doc.removeEventListener("mousemove", this.colResizeMoveListener);
		if (this.colResizeUpListener) doc.removeEventListener("mouseup", this.colResizeUpListener);
		this.colResizeMoveListener = null;
		this.colResizeUpListener = null;
		this.activeColResize = null;
		this.containerEl.classList.remove("is-resizing-col");
	}

	private autoFitColumn(colIndex: number): void {
		if (colIndex < 0 || colIndex >= this.sheet.colCount || this.destroyed) return;
		const { rowCount, frozenRows } = this.sheet;
		const scrollTop = this.scrollViewportEl.scrollTop || 0;
		const contentH = Math.max(120, (this.scrollViewportEl.clientHeight || DEFAULT_VIEW_H) - COL_HEADER_H);
		const visRowStart = Math.max(frozenRows, findOffsetIndex(this.sheet.rowOffsets, scrollTop) - OVERSCAN);
		const visRowEnd = Math.min(rowCount - 1, findOffsetIndex(this.sheet.rowOffsets, scrollTop + contentH) + OVERSCAN);

		let maxChars = Math.max(colIndexToLetter(colIndex).length + 2, 4);
		const measureRow = (r: number): void => {
			const key = cellKey(r, colIndex);
			const merge = this.merges.coveredByOrigin.get(key) ?? this.merges.originByKey.get(key);
			if (merge && merge.e.c > merge.s.c) return;
			const cell = this.sheet.getCell(r, colIndex);
			if (!cell || !cell.text) return;
			for (const line of cell.text.split(/\r?\n/)) {
				let units = 0;
				for (let i = 0; i < line.length; i += 1) {
					units += line.charCodeAt(i) > 0x2e7f ? 1.75 : 1;
				}
				if (cell.style?.bold) units *= 1.06;
				if (units > maxChars) maxChars = units;
			}
		};

		for (let r = 0; r < frozenRows; r += 1) measureRow(r);
		for (let r = visRowStart; r <= visRowEnd; r += 1) measureRow(r);

		this.applyColumnWidth(colIndex, Math.ceil(maxChars * 7.8 + 20));
	}

	renderWindow(): void {
		if (this.destroyed) return;
		const doc = this.containerEl.ownerDocument;
		const { rowCount, colCount, frozenRows, frozenCols } = this.sheet;
		if (rowCount === 0 || colCount === 0) {
			for (const l of [this.bodyLayerEl, this.colHeadersTrackEl, this.rowHeadersTrackEl, this.frozenTopLayerEl, this.frozenLeftLayerEl, this.frozenCornerLayerEl]) clearElement(l);
			this.bodyLayerEl.appendChild(makeEl(doc, "div", "ne-excel-empty", "This sheet is empty."));
			return;
		}

		const scrollTop = this.scrollViewportEl.scrollTop || 0;
		const scrollLeft = this.scrollViewportEl.scrollLeft || 0;
		const contentW = Math.max(120, (this.scrollViewportEl.clientWidth || DEFAULT_VIEW_W) - ROW_HEADER_W);
		const contentH = Math.max(120, (this.scrollViewportEl.clientHeight || DEFAULT_VIEW_H) - COL_HEADER_H);
		const visRowStart = Math.max(frozenRows, findOffsetIndex(this.sheet.rowOffsets, scrollTop) - OVERSCAN);
		const visRowEnd = Math.min(rowCount - 1, findOffsetIndex(this.sheet.rowOffsets, scrollTop + contentH) + OVERSCAN);
		const visColStart = Math.max(frozenCols, findOffsetIndex(this.sheet.colOffsets, scrollLeft) - OVERSCAN);
		const visColEnd = Math.min(colCount - 1, findOffsetIndex(this.sheet.colOffsets, scrollLeft + contentW) + OVERSCAN);

		for (const el of [this.colHeadersTrackEl, this.cornerHeaderEl, this.frozenTopLayerEl, this.frozenCornerLayerEl]) el.style.setProperty("--ne-scroll-y", `${scrollTop}px`);
		for (const el of [this.rowHeadersTrackEl, this.cornerHeaderEl, this.frozenLeftLayerEl, this.frozenCornerLayerEl]) el.style.setProperty("--ne-scroll-x", `${scrollLeft}px`);

		this.renderCellRangeIntoLayer(this.bodyLayerEl, doc, visRowStart, visRowEnd, visColStart, visColEnd);
		this.renderCellRangeIntoLayer(this.frozenTopLayerEl, doc, 0, frozenRows - 1, visColStart, visColEnd);
		this.renderCellRangeIntoLayer(this.frozenLeftLayerEl, doc, visRowStart, visRowEnd, 0, frozenCols - 1);
		this.renderCellRangeIntoLayer(this.frozenCornerLayerEl, doc, 0, frozenRows - 1, 0, frozenCols - 1);

		const renderHeaders = (track: HTMLElement, isCol: boolean, visStart: number, visEnd: number, frozenCount: number): void => {
			clearElement(track);
			const frag = doc.createDocumentFragment();
			const add = (idx: number, isFrozen: boolean): void => {
				const size = (isCol ? this.sheet.colWidths[idx] : this.sheet.rowHeights[idx]) ?? 0;
				if (size <= 0) return;
				const pos = (isCol ? ROW_HEADER_W : COL_HEADER_H) + (isFrozen ? (isCol ? scrollLeft : scrollTop) : 0) + ((isCol ? this.sheet.colOffsets[idx] : this.sheet.rowOffsets[idx]) ?? 0);
				const colLetter = isCol ? colIndexToLetter(idx) : "";
				const hdr = makeEl(
					doc,
					"div",
					isCol ? "ne-excel-col-header" : "ne-excel-row-header",
					isCol ? colLetter : String(idx + 1),
					isCol ? { "data-col": String(idx) } : undefined
				);
				if (isFrozen) hdr.classList.add("is-frozen");
				if (idx >= (isCol ? this.selection.s.c : this.selection.s.r) && idx <= (isCol ? this.selection.e.c : this.selection.e.r)) hdr.classList.add("is-selected");
				setCssVars(hdr, { [isCol ? "--ne-x" : "--ne-y"]: `${pos}px`, [isCol ? "--ne-w" : "--ne-h"]: `${size}px` });
				if (isCol) {
					const resizer = makeEl(doc, "div", "ne-excel-col-resizer", undefined, {
						role: "separator",
						"aria-orientation": "vertical",
						"aria-label": `Resize column ${colLetter}`,
						"data-col": String(idx),
					});
					resizer.addEventListener("mousedown", (evt: MouseEvent) => {
						if (evt.button !== 0 || this.destroyed) return;
						evt.preventDefault();
						evt.stopPropagation();
						this.startColumnResize(idx, evt.clientX);
					});
					resizer.addEventListener("dblclick", (evt: MouseEvent) => {
						evt.preventDefault();
						evt.stopPropagation();
						this.autoFitColumn(idx);
					});
					hdr.appendChild(resizer);
				}
				frag.appendChild(hdr);
			};
			for (let idx = visStart; idx <= visEnd; idx += 1) add(idx, false);
			for (let idx = 0; idx < frozenCount; idx += 1) add(idx, true);
			track.appendChild(frag);
		};
		renderHeaders(this.colHeadersTrackEl, true, visColStart, visColEnd, frozenCols);
		renderHeaders(this.rowHeadersTrackEl, false, visRowStart, visRowEnd, frozenRows);
	}

	destroy(): void {
		if (this.destroyed) return;
		this.stopColumnResize();
		this.destroyed = true;
		if (this.rafId !== null && typeof window !== "undefined" && typeof window.cancelAnimationFrame === "function") {
			window.cancelAnimationFrame(this.rafId);
			this.rafId = null;
		}
		if (this.scrollListener) this.scrollViewportEl.removeEventListener("scroll", this.scrollListener);
		if (this.pointerUpListener) this.containerEl.ownerDocument.removeEventListener("mouseup", this.pointerUpListener);
		if (this.keydownListener) this.containerEl.removeEventListener("keydown", this.keydownListener);
		this.scrollListener = this.pointerUpListener = this.keydownListener = null;
		this.resizeObserver?.disconnect();
		this.resizeObserver = null;
		this.containerEl.remove();
	}
}
