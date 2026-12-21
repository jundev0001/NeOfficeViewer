import {
	colIndexToLetter,
	findOffsetIndex,
	normalizeRange,
	type CellCoord,
	type CellRange,
	type ParsedSheetModel,
} from "./excel-utils";

const ROW_HEADER_WIDTH_PX = 52;
const COL_HEADER_HEIGHT_PX = 28;
const DEFAULT_VIEWPORT_WIDTH_PX = 820;
const DEFAULT_VIEWPORT_HEIGHT_PX = 520;
const OVERSCAN_ROWS = 2;
const OVERSCAN_COLS = 2;

export interface VirtualGridCallbacks {
	onSelectionChange: (anchor: CellCoord, range: CellRange) => void;
}

interface MergeLookup {
	originByKey: Map<string, CellRange>;
	coveredByOrigin: Map<string, CellRange>;
	hugeMerges: CellRange[];
}

function cellKey(r: number, c: number): string {
	return `${r}:${c}`;
}

function buildMergeLookup(merges: readonly CellRange[]): MergeLookup {
	const originByKey = new Map<string, CellRange>();
	const coveredByOrigin = new Map<string, CellRange>();
	const hugeMerges: CellRange[] = [];

	for (const raw of merges) {
		const m = normalizeRange(raw);
		originByKey.set(cellKey(m.s.r, m.s.c), m);
		// Guard against absurdly huge merges locking up lookup construction
		const cellSpan = (m.e.r - m.s.r + 1) * (m.e.c - m.s.c + 1);
		if (cellSpan > 50_000) {
			hugeMerges.push(m);
			continue;
		}
		for (let r = m.s.r; r <= m.e.r; r += 1) {
			for (let c = m.s.c; c <= m.e.c; c += 1) {
				if (r === m.s.r && c === m.s.c) {
					continue;
				}
				coveredByOrigin.set(cellKey(r, c), m);
			}
		}
	}

	return { originByKey, coveredByOrigin, hugeMerges };
}

function clearElement(el: HTMLElement): void {
	while (el.firstChild) {
		el.removeChild(el.firstChild);
	}
}

/**
 * 60fps 2D virtualized spreadsheet grid using binary-searched cumulative row & column offsets.
 * Renders only visible cells + small overscan (<500 DOM nodes even on 50,000+ row sheets),
 * with sticky row/column headers, frozen panes, merged cell overlays, and range selection.
 */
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
	private destroyed = false;

	private scrollListener: (() => void) | null = null;
	private pointerUpListener: (() => void) | null = null;
	private keydownListener: ((evt: KeyboardEvent) => void) | null = null;
	private resizeObserver: ResizeObserver | null = null;
	private rafId: number | null = null;

	constructor(
		parentEl: HTMLElement,
		sheet: ParsedSheetModel,
		callbacks: VirtualGridCallbacks
	) {
		this.sheet = sheet;
		this.merges = buildMergeLookup(sheet.merges);
		this.callbacks = callbacks;

		const doc = parentEl.ownerDocument;
		this.containerEl = doc.createElement("div");
		this.containerEl.classList.add("ne-excel-grid-shell", "ne-office-paper");
		this.containerEl.tabIndex = 0;

		this.scrollViewportEl = doc.createElement("div");
		this.scrollViewportEl.classList.add("ne-excel-viewport");

		this.canvasSizerEl = doc.createElement("div");
		this.canvasSizerEl.classList.add("ne-excel-canvas-sizer");

		this.bodyLayerEl = doc.createElement("div");
		this.bodyLayerEl.classList.add("ne-excel-cells-layer");

		this.frozenTopLayerEl = doc.createElement("div");
		this.frozenTopLayerEl.classList.add("ne-excel-frozen-top");

		this.frozenLeftLayerEl = doc.createElement("div");
		this.frozenLeftLayerEl.classList.add("ne-excel-frozen-left");

		this.frozenCornerLayerEl = doc.createElement("div");
		this.frozenCornerLayerEl.classList.add("ne-excel-frozen-corner");

		this.colHeadersTrackEl = doc.createElement("div");
		this.colHeadersTrackEl.classList.add("ne-excel-col-headers");

		this.rowHeadersTrackEl = doc.createElement("div");
		this.rowHeadersTrackEl.classList.add("ne-excel-row-headers");

		this.cornerHeaderEl = doc.createElement("div");
		this.cornerHeaderEl.classList.add("ne-excel-corner-header");

		this.canvasSizerEl.appendChild(this.bodyLayerEl);
		this.canvasSizerEl.appendChild(this.frozenTopLayerEl);
		this.canvasSizerEl.appendChild(this.frozenLeftLayerEl);
		this.canvasSizerEl.appendChild(this.frozenCornerLayerEl);
		this.canvasSizerEl.appendChild(this.colHeadersTrackEl);
		this.canvasSizerEl.appendChild(this.rowHeadersTrackEl);
		this.canvasSizerEl.appendChild(this.cornerHeaderEl);

		this.scrollViewportEl.appendChild(this.canvasSizerEl);
		this.containerEl.appendChild(this.scrollViewportEl);
		parentEl.appendChild(this.containerEl);

		this.bindEvents();
		this.applySheetGeometry();
		this.renderWindow();
		this.callbacks.onSelectionChange(this.anchor, this.selection);
	}

	private bindEvents(): void {
		const onScroll = (): void => {
			if (this.destroyed) {
				return;
			}
			if (typeof window !== "undefined" && typeof window.requestAnimationFrame === "function") {
				if (this.rafId !== null) {
					return;
				}
				this.rafId = window.requestAnimationFrame(() => {
					this.rafId = null;
					this.renderWindow();
				});
			} else {
				this.renderWindow();
			}
		};
		this.scrollListener = onScroll;
		this.scrollViewportEl.addEventListener("scroll", onScroll, { passive: true });

		const onPointerUp = (): void => {
			this.isPointerSelecting = false;
		};
		this.pointerUpListener = onPointerUp;
		this.containerEl.ownerDocument.addEventListener("mouseup", onPointerUp);

		const onKeyDown = (evt: KeyboardEvent): void => {
			if (this.destroyed || this.sheet.rowCount === 0 || this.sheet.colCount === 0) {
				return;
			}
			let dr = 0;
			let dc = 0;
			if (evt.key === "ArrowDown") {
				dr = 1;
			} else if (evt.key === "ArrowUp") {
				dr = -1;
			} else if (evt.key === "ArrowRight") {
				dc = 1;
			} else if (evt.key === "ArrowLeft") {
				dc = -1;
			} else {
				return;
			}
			evt.preventDefault();
			const base = evt.shiftKey ? this.focus : this.anchor;
			const nextR = Math.max(0, Math.min(this.sheet.rowCount - 1, base.r + dr));
			const nextC = Math.max(0, Math.min(this.sheet.colCount - 1, base.c + dc));

			if (evt.shiftKey) {
				this.focus = { r: nextR, c: nextC };
				this.selection = normalizeRange({ s: this.anchor, e: this.focus });
			} else {
				this.anchor = { r: nextR, c: nextC };
				this.focus = { r: nextR, c: nextC };
				this.selection = { s: { ...this.anchor }, e: { ...this.anchor } };
			}
			this.scrollCellIntoView(nextR, nextC);
			this.renderWindow();
			this.callbacks.onSelectionChange(this.anchor, this.selection);
		};
		this.keydownListener = onKeyDown;
		this.containerEl.addEventListener("keydown", onKeyDown);

		if (typeof ResizeObserver !== "undefined") {
			this.resizeObserver = new ResizeObserver(() => {
				if (!this.destroyed) {
					this.renderWindow();
				}
			});
			this.resizeObserver.observe(this.scrollViewportEl);
		}
	}

	private applySheetGeometry(): void {
		const totalWidth =
			ROW_HEADER_WIDTH_PX + (this.sheet.colOffsets[this.sheet.colCount] ?? 0);
		const totalHeight =
			COL_HEADER_HEIGHT_PX + (this.sheet.rowOffsets[this.sheet.rowCount] ?? 0);
		this.canvasSizerEl.style.setProperty("--ne-grid-width", `${totalWidth}px`);
		this.canvasSizerEl.style.setProperty("--ne-grid-height", `${totalHeight}px`);

		const frozenWidth = this.sheet.colOffsets[this.sheet.frozenCols] ?? 0;
		const frozenHeight = this.sheet.rowOffsets[this.sheet.frozenRows] ?? 0;
		this.canvasSizerEl.style.setProperty("--ne-frozen-w", `${frozenWidth}px`);
		this.canvasSizerEl.style.setProperty("--ne-frozen-h", `${frozenHeight}px`);
	}

	setSheet(sheet: ParsedSheetModel): void {
		this.sheet = sheet;
		this.merges = buildMergeLookup(sheet.merges);
		this.anchor = { r: 0, c: 0 };
		this.focus = { r: 0, c: 0 };
		this.selection = { s: { r: 0, c: 0 }, e: { r: 0, c: 0 } };
		this.highlightedCell = null;
		this.scrollViewportEl.scrollTop = 0;
		this.scrollViewportEl.scrollLeft = 0;
		this.applySheetGeometry();
		this.renderWindow();
		this.callbacks.onSelectionChange(this.anchor, this.selection);
	}

	getSelection(): { anchor: CellCoord; range: CellRange } {
		return { anchor: this.anchor, range: this.selection };
	}

	selectRange(range: CellRange, scrollIntoView = true): void {
		if (this.sheet.rowCount === 0 || this.sheet.colCount === 0) {
			return;
		}
		const norm = normalizeRange(range);
		const clamped: CellRange = {
			s: {
				r: Math.max(0, Math.min(this.sheet.rowCount - 1, norm.s.r)),
				c: Math.max(0, Math.min(this.sheet.colCount - 1, norm.s.c)),
			},
			e: {
				r: Math.max(0, Math.min(this.sheet.rowCount - 1, norm.e.r)),
				c: Math.max(0, Math.min(this.sheet.colCount - 1, norm.e.c)),
			},
		};
		this.anchor = { ...clamped.s };
		this.focus = { ...clamped.e };
		this.selection = clamped;
		if (scrollIntoView) {
			this.scrollCellIntoView(clamped.s.r, clamped.s.c);
		}
		this.renderWindow();
		this.callbacks.onSelectionChange(this.anchor, this.selection);
	}

	setHighlightedCell(coord: CellCoord | null): void {
		this.highlightedCell = coord;
		if (coord) {
			this.selectRange({ s: coord, e: coord }, true);
		} else {
			this.renderWindow();
		}
	}

	scrollCellIntoView(r: number, c: number): void {
		const targetX = this.sheet.colOffsets[c] ?? 0;
		const targetY = this.sheet.rowOffsets[r] ?? 0;
		const viewW = this.scrollViewportEl.clientWidth || DEFAULT_VIEWPORT_WIDTH_PX;
		const viewH = this.scrollViewportEl.clientHeight || DEFAULT_VIEWPORT_HEIGHT_PX;
		const usableW = Math.max(100, viewW - ROW_HEADER_WIDTH_PX);
		const usableH = Math.max(100, viewH - COL_HEADER_HEIGHT_PX);

		if (
			targetY < this.scrollViewportEl.scrollTop ||
			targetY > this.scrollViewportEl.scrollTop + usableH - 30
		) {
			this.scrollViewportEl.scrollTop = Math.max(0, targetY - Math.floor(usableH / 3));
		}
		if (
			targetX < this.scrollViewportEl.scrollLeft ||
			targetX > this.scrollViewportEl.scrollLeft + usableW - 60
		) {
			this.scrollViewportEl.scrollLeft = Math.max(0, targetX - Math.floor(usableW / 3));
		}
	}

	private createCellElement(
		doc: Document,
		r: number,
		c: number,
		x: number,
		y: number,
		width: number,
		height: number,
		isMerged: boolean
	): HTMLElement {
		const cell = this.sheet.getCell(r, c);
		const el = doc.createElement("div");
		el.classList.add("ne-excel-cell");
		if (isMerged) {
			el.classList.add("ne-excel-cell--merged");
		}

		const inSelection =
			r >= this.selection.s.r &&
			r <= this.selection.e.r &&
			c >= this.selection.s.c &&
			c <= this.selection.e.c;
		if (inSelection) {
			el.classList.add("is-selected");
		}
		if (r === this.anchor.r && c === this.anchor.c) {
			el.classList.add("is-anchor");
		}
		if (
			this.highlightedCell &&
			this.highlightedCell.r === r &&
			this.highlightedCell.c === c
		) {
			el.classList.add("is-search-hit");
		}

		el.setAttribute("role", "gridcell");
		el.setAttribute("data-r", String(r));
		el.setAttribute("data-c", String(c));

		el.style.setProperty("--ne-x", `${x}px`);
		el.style.setProperty("--ne-y", `${y}px`);
		el.style.setProperty("--ne-w", `${width}px`);
		el.style.setProperty("--ne-h", `${height}px`);

		if (cell?.style) {
			if (cell.style.bold) {
				el.classList.add("ne-excel-cell--bold");
			}
			if (cell.style.italic) {
				el.classList.add("ne-excel-cell--italic");
			}
			if (cell.style.align === "right") {
				el.classList.add("ne-excel-cell--right");
			} else if (cell.style.align === "center") {
				el.classList.add("ne-excel-cell--center");
			}
			if (cell.style.bgColor) {
				el.style.setProperty("--ne-cell-bg", cell.style.bgColor);
				el.classList.add("ne-excel-cell--has-bg");
			}
			if (cell.style.textColor) {
				el.style.setProperty("--ne-cell-fg", cell.style.textColor);
				el.classList.add("ne-excel-cell--has-fg");
			}
		}

		el.textContent = cell?.text ?? "";

		el.addEventListener("mousedown", (evt: MouseEvent) => {
			if (evt.button !== 0) {
				return;
			}
			if (evt.shiftKey) {
				this.focus = { r, c };
				this.selection = normalizeRange({ s: this.anchor, e: this.focus });
			} else {
				this.anchor = { r, c };
				this.focus = { r, c };
				this.selection = { s: { r, c }, e: { r, c } };
				this.isPointerSelecting = true;
			}
			this.renderWindow();
			this.callbacks.onSelectionChange(this.anchor, this.selection);
		});

		el.addEventListener("mouseenter", () => {
			if (!this.isPointerSelecting) {
				return;
			}
			this.focus = { r, c };
			this.selection = normalizeRange({ s: this.anchor, e: this.focus });
			this.renderWindow();
			this.callbacks.onSelectionChange(this.anchor, this.selection);
		});

		return el;
	}

	private renderCellRangeIntoLayer(
		layer: HTMLElement,
		doc: Document,
		rowStart: number,
		rowEnd: number,
		colStart: number,
		colEnd: number,
		offsetX: number,
		offsetY: number
	): void {
		clearElement(layer);
		if (rowEnd < rowStart || colEnd < colStart) {
			return;
		}
		const fragment = doc.createDocumentFragment();
		const renderedMergeOrigins = new Set<string>();

		const renderMergedCell = (merge: CellRange): void => {
			const originKey = cellKey(merge.s.r, merge.s.c);
			if (renderedMergeOrigins.has(originKey)) {
				return;
			}
			const startR = Math.max(0, Math.min(this.sheet.rowCount - 1, merge.s.r));
			const startC = Math.max(0, Math.min(this.sheet.colCount - 1, merge.s.c));
			const endR = Math.max(startR, Math.min(this.sheet.rowCount - 1, merge.e.r));
			const endC = Math.max(startC, Math.min(this.sheet.colCount - 1, merge.e.c));
			const x = (this.sheet.colOffsets[startC] ?? 0) + offsetX;
			const y = (this.sheet.rowOffsets[startR] ?? 0) + offsetY;
			const w =
				(this.sheet.colOffsets[endC + 1] ?? 0) -
				(this.sheet.colOffsets[startC] ?? 0);
			const h =
				(this.sheet.rowOffsets[endR + 1] ?? 0) -
				(this.sheet.rowOffsets[startR] ?? 0);
			if (w <= 0 || h <= 0) {
				return;
			}
			renderedMergeOrigins.add(originKey);
			fragment.appendChild(
				this.createCellElement(doc, startR, startC, x, y, w, h, true)
			);
		};

		for (let r = rowStart; r <= rowEnd; r += 1) {
			const rowH = this.sheet.rowHeights[r] ?? 0;
			if (rowH <= 0) {
				continue;
			}
			const y = (this.sheet.rowOffsets[r] ?? 0) + offsetY;

			for (let c = colStart; c <= colEnd; c += 1) {
				const colW = this.sheet.colWidths[c] ?? 0;
				if (colW <= 0) {
					continue;
				}
				const key = cellKey(r, c);
				const coveringMerge = this.merges.coveredByOrigin.get(key);
				if (coveringMerge) {
					renderMergedCell(coveringMerge);
					continue;
				}

				const originMerge = this.merges.originByKey.get(key);
				if (originMerge) {
					renderMergedCell(originMerge);
					continue;
				}

				if (this.merges.hugeMerges.length > 0) {
					const hugeCovering = this.merges.hugeMerges.find(
						(m) => r >= m.s.r && r <= m.e.r && c >= m.s.c && c <= m.e.c
					);
					if (hugeCovering) {
						renderMergedCell(hugeCovering);
						continue;
					}
				}

				const x = (this.sheet.colOffsets[c] ?? 0) + offsetX;
				fragment.appendChild(
					this.createCellElement(doc, r, c, x, y, colW, rowH, false)
				);
			}
		}

		layer.appendChild(fragment);
	}

	renderWindow(): void {
		if (this.destroyed) {
			return;
		}
		const doc = this.containerEl.ownerDocument;
		const { rowCount, colCount, frozenRows, frozenCols } = this.sheet;

		if (rowCount === 0 || colCount === 0) {
			clearElement(this.bodyLayerEl);
			clearElement(this.colHeadersTrackEl);
			clearElement(this.rowHeadersTrackEl);
			clearElement(this.frozenTopLayerEl);
			clearElement(this.frozenLeftLayerEl);
			clearElement(this.frozenCornerLayerEl);
			const empty = doc.createElement("div");
			empty.classList.add("ne-excel-empty");
			empty.textContent = "This sheet is empty.";
			this.bodyLayerEl.appendChild(empty);
			return;
		}

		const scrollTop = this.scrollViewportEl.scrollTop || 0;
		const scrollLeft = this.scrollViewportEl.scrollLeft || 0;
		const viewW = this.scrollViewportEl.clientWidth || DEFAULT_VIEWPORT_WIDTH_PX;
		const viewH = this.scrollViewportEl.clientHeight || DEFAULT_VIEWPORT_HEIGHT_PX;

		const contentViewW = Math.max(120, viewW - ROW_HEADER_WIDTH_PX);
		const contentViewH = Math.max(120, viewH - COL_HEADER_HEIGHT_PX);

		const visRowStart = Math.max(
			frozenRows,
			findOffsetIndex(this.sheet.rowOffsets, scrollTop) - OVERSCAN_ROWS
		);
		const visRowEnd = Math.min(
			rowCount - 1,
			findOffsetIndex(this.sheet.rowOffsets, scrollTop + contentViewH) + OVERSCAN_ROWS
		);

		const visColStart = Math.max(
			frozenCols,
			findOffsetIndex(this.sheet.colOffsets, scrollLeft) - OVERSCAN_COLS
		);
		const visColEnd = Math.min(
			colCount - 1,
			findOffsetIndex(this.sheet.colOffsets, scrollLeft + contentViewW) + OVERSCAN_COLS
		);

		// Position sticky header/frozen layers via CSS custom properties
		this.colHeadersTrackEl.style.setProperty("--ne-scroll-y", `${scrollTop}px`);
		this.rowHeadersTrackEl.style.setProperty("--ne-scroll-x", `${scrollLeft}px`);
		this.cornerHeaderEl.style.setProperty("--ne-scroll-x", `${scrollLeft}px`);
		this.cornerHeaderEl.style.setProperty("--ne-scroll-y", `${scrollTop}px`);

		this.frozenTopLayerEl.style.setProperty("--ne-scroll-y", `${scrollTop}px`);
		this.frozenLeftLayerEl.style.setProperty("--ne-scroll-x", `${scrollLeft}px`);
		this.frozenCornerLayerEl.style.setProperty("--ne-scroll-x", `${scrollLeft}px`);
		this.frozenCornerLayerEl.style.setProperty("--ne-scroll-y", `${scrollTop}px`);

		// 1. Render main virtualized body window
		this.renderCellRangeIntoLayer(
			this.bodyLayerEl,
			doc,
			visRowStart,
			visRowEnd,
			visColStart,
			visColEnd,
			ROW_HEADER_WIDTH_PX,
			COL_HEADER_HEIGHT_PX
		);

		// 2. Render frozen top rows (if frozenRows > 0)
		this.renderCellRangeIntoLayer(
			this.frozenTopLayerEl,
			doc,
			0,
			frozenRows - 1,
			visColStart,
			visColEnd,
			ROW_HEADER_WIDTH_PX,
			COL_HEADER_HEIGHT_PX
		);

		// 3. Render frozen left cols (if frozenCols > 0)
		this.renderCellRangeIntoLayer(
			this.frozenLeftLayerEl,
			doc,
			visRowStart,
			visRowEnd,
			0,
			frozenCols - 1,
			ROW_HEADER_WIDTH_PX,
			COL_HEADER_HEIGHT_PX
		);

		// 4. Render frozen top-left corner
		this.renderCellRangeIntoLayer(
			this.frozenCornerLayerEl,
			doc,
			0,
			frozenRows - 1,
			0,
			frozenCols - 1,
			ROW_HEADER_WIDTH_PX,
			COL_HEADER_HEIGHT_PX
		);

		// 5. Render visible column headers (frozen + scrolled)
		clearElement(this.colHeadersTrackEl);
		const colFrag = doc.createDocumentFragment();
		const renderColHeader = (c: number, isFrozen: boolean): void => {
			const w = this.sheet.colWidths[c] ?? 0;
			if (w <= 0) {
				return;
			}
			const x =
				ROW_HEADER_WIDTH_PX +
				(isFrozen ? scrollLeft : 0) +
				(this.sheet.colOffsets[c] ?? 0);
			const hdr = doc.createElement("div");
			hdr.classList.add("ne-excel-col-header");
			if (isFrozen) {
				hdr.classList.add("is-frozen");
			}
			if (c >= this.selection.s.c && c <= this.selection.e.c) {
				hdr.classList.add("is-selected");
			}
			hdr.style.setProperty("--ne-x", `${x}px`);
			hdr.style.setProperty("--ne-w", `${w}px`);
			hdr.textContent = colIndexToLetter(c);
			colFrag.appendChild(hdr);
		};
		for (let c = visColStart; c <= visColEnd; c += 1) {
			renderColHeader(c, false);
		}
		for (let c = 0; c < frozenCols; c += 1) {
			renderColHeader(c, true);
		}
		this.colHeadersTrackEl.appendChild(colFrag);

		// 6. Render visible row headers (frozen + scrolled)
		clearElement(this.rowHeadersTrackEl);
		const rowFrag = doc.createDocumentFragment();
		const renderRowHeader = (r: number, isFrozen: boolean): void => {
			const h = this.sheet.rowHeights[r] ?? 0;
			if (h <= 0) {
				return;
			}
			const y =
				COL_HEADER_HEIGHT_PX +
				(isFrozen ? scrollTop : 0) +
				(this.sheet.rowOffsets[r] ?? 0);
			const hdr = doc.createElement("div");
			hdr.classList.add("ne-excel-row-header");
			if (isFrozen) {
				hdr.classList.add("is-frozen");
			}
			if (r >= this.selection.s.r && r <= this.selection.e.r) {
				hdr.classList.add("is-selected");
			}
			hdr.style.setProperty("--ne-y", `${y}px`);
			hdr.style.setProperty("--ne-h", `${h}px`);
			hdr.textContent = String(r + 1);
			rowFrag.appendChild(hdr);
		};
		for (let r = visRowStart; r <= visRowEnd; r += 1) {
			renderRowHeader(r, false);
		}
		for (let r = 0; r < frozenRows; r += 1) {
			renderRowHeader(r, true);
		}
		this.rowHeadersTrackEl.appendChild(rowFrag);
	}

	destroy(): void {
		if (this.destroyed) {
			return;
		}
		this.destroyed = true;
		if (
			this.rafId !== null &&
			typeof window !== "undefined" &&
			typeof window.cancelAnimationFrame === "function"
		) {
			window.cancelAnimationFrame(this.rafId);
			this.rafId = null;
		}
		if (this.scrollListener) {
			this.scrollViewportEl.removeEventListener("scroll", this.scrollListener);
			this.scrollListener = null;
		}
		if (this.pointerUpListener) {
			this.containerEl.ownerDocument.removeEventListener("mouseup", this.pointerUpListener);
			this.pointerUpListener = null;
		}
		if (this.keydownListener) {
			this.containerEl.removeEventListener("keydown", this.keydownListener);
			this.keydownListener = null;
		}
		this.resizeObserver?.disconnect();
		this.resizeObserver = null;
		this.containerEl.remove();
	}
}
