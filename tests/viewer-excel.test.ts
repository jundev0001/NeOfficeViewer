import * as XLSX from "@e965/xlsx";
import { VirtualExcelGrid } from "../src/formats/excel/virtual-grid";
import { unzipSync, zipSync, type Zippable } from "fflate";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import {
	parseEmbedSubpath,
	type FormatRenderContext,
	type SanitizationReport,
} from "../src/contracts/types";
import {
	excelFormatAdapter,
	ExcelRenderSession,
	loadExcelWorkbook,
	rangeToMarkdownTable,
} from "../src/formats/excel";

const utf8Encoder = new TextEncoder();
const utf8Decoder = new TextDecoder("utf-8");

function toArrayBuffer(bytes: Uint8Array): ArrayBuffer {
	const copy = new ArrayBuffer(bytes.byteLength);
	new Uint8Array(copy).set(bytes);
	return copy;
}

/**
 * Builds a real 50,000-row `.xlsx` (or `.xlsm`) workbook with:
 * - Sheet 1 ("Data50K"): 50,000 rows x 5 cols, frozen panes (1 row, 1 col),
 *   merged cell D1:E1, formula =SUM(A1:A10) with cached value 55 & currency format,
 *   and percentage number format.
 * - Sheet 2 ("Sheet2"): compact 6x5 table used to verify multi-sheet switching and #Sheet2!B2:D5 embed.
 */
function buildSynthetic50kWorkbook(): Uint8Array {
	const wb = XLSX.utils.book_new();

	// Sheet 1: 50,000 rows using dense array-of-arrays for fast fixture generation
	const rows50k: Array<Array<string | number>> = new Array<Array<string | number>>(50_000);
	for (let r = 0; r < 50_000; r += 1) {
		if (r < 10) {
			rows50k[r] = [r + 1, (r + 1) * 10, 0.925, `Row-${r + 1}`, r % 2 === 0 ? "Even" : "Odd"];
		} else {
			rows50k[r] = [r + 1, (r + 1) * 2, (r % 100) / 100, `Item-${r + 1}`, `Cat-${r % 7}`];
		}
	}

	const ws1 = XLSX.utils.aoa_to_sheet(rows50k);
	// Formula cell at B1: =SUM(A1:A10) with cached result 55 and currency format
	ws1["B1"] = { t: "n", v: 55, f: "SUM(A1:A10)", z: "$#,##0.00" };
	// Percentage number format at C1
	ws1["C1"] = { t: "n", v: 0.925, z: "0.0%" };
	// Merged cell D1:E1
	ws1["D1"] = { t: "s", v: "Merged Banner" };
	ws1["!merges"] = [{ s: { r: 0, c: 3 }, e: { r: 0, c: 4 } }];
	XLSX.utils.book_append_sheet(wb, ws1, "Data50K");

	// Sheet 2: Multi-sheet table for switching + #Sheet2!B2:D5 renderEmbed
	const ws2 = XLSX.utils.aoa_to_sheet([
		["Index", "Region", "Quarter", "Revenue", "Notes"],
		[1, "Seoul", "Q1", 1200, "Baseline"],
		[2, "Busan", "Q2", 1850, "Growth"],
		[3, "Incheon", "Q3", 2100, "Target"],
		[4, "Daegu", "Q4", 2600, "Peak"],
		[5, "Daejeon", "FY", 7750, "Total"],
	]);
	XLSX.utils.book_append_sheet(wb, ws2, "Sheet2");

	const rawXlsx = XLSX.write(wb, { bookType: "xlsx", type: "array" }) as ArrayBuffer;
	const entries = unzipSync(new Uint8Array(rawXlsx));

	// Inject genuine OOXML frozen pane (<pane xSplit="1" ySplit="1" state="frozen"/>) into sheet1.xml
	const sheet1Bytes = entries["xl/worksheets/sheet1.xml"];
	if (sheet1Bytes) {
		const sheet1Xml = utf8Decoder.decode(sheet1Bytes);
		const frozenViewXml =
			'<sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/></sheetView></sheetViews>';
		const patchedXml = sheet1Xml.includes("<sheetViews>")
			? sheet1Xml.replace(/<sheetViews>[\s\S]*?<\/sheetViews>/, frozenViewXml)
			: sheet1Xml.replace("<sheetData>", `${frozenViewXml}<sheetData>`);
		entries["xl/worksheets/sheet1.xml"] = utf8Encoder.encode(patchedXml);
	}

	const zippable: Zippable = {};
	for (const [path, data] of Object.entries(entries)) {
		zippable[path] = data;
	}
	return zipSync(zippable, { level: 1 });
}

/**
 * Valid EUC-KR (CP949 / KS X 1001) encoded CSV bytes:
 * 이름,부서,점수\n
 * 홍길동,개발팀,95\n
 * 한글,가나다,00123
 */
function buildKoreanEucKrCsvBytes(): Uint8Array {
	return new Uint8Array([
		0xc0, 0xcc, 0xb8, 0xa7, 0x2c, 0xba, 0xce, 0xbc, 0xad, 0x2c, 0xc1, 0xa1, 0xbc, 0xf6, 0x0a,
		0xc8, 0xab, 0xb1, 0xe6, 0xb5, 0xbf, 0x2c, 0xb0, 0xb3, 0xb9, 0xdf, 0xc6, 0xc0, 0x2c, 0x39,
		0x35, 0x0a, 0xc7, 0xd1, 0xb1, 0xdb, 0x2c, 0xb0, 0xa1, 0xb3, 0xaa, 0xb4, 0xd9, 0x2c, 0x30,
		0x30, 0x31, 0x32, 0x33,
	]);
}

function makeExcelContext(
	containerEl: HTMLElement,
	bytes: Uint8Array,
	overrides?: Partial<FormatRenderContext>
): FormatRenderContext {
	return {
		containerEl,
		filePath: "sheets/metrics.xlsx",
		fileName: "metrics.xlsx",
		extension: "xlsx",
		data: toArrayBuffer(bytes),
		themeMode: "original",
		wordLayout: "page",
		enableMathClickCopy: true,
		...overrides,
	};
}

describe("Excel & CSV Virtualized Viewer Suite (.xlsx / .xlsm / .csv)", () => {
	let hostEl: HTMLElement;
	let workbook50kBytes: Uint8Array;
	let clipboardWriteText: ReturnType<typeof vi.fn>;

	beforeEach(() => {
		hostEl = document.createElement("div");
		document.body.appendChild(hostEl);
		clipboardWriteText = vi.fn().mockResolvedValue(undefined);
		Object.defineProperty(navigator, "clipboard", {
			value: { writeText: clipboardWriteText },
			configurable: true,
		});
		if (!workbook50kBytes) {
			workbook50kBytes = buildSynthetic50kWorkbook();
		}
	});

	afterEach(() => {
		hostEl.remove();
		vi.restoreAllMocks();
	});

	it("renders a 50,000-row multi-sheet .xlsx with <250ms initial render and <600 DOM cell nodes, frozen panes, merged cells, formula bar, selection Sum/Avg stats, and GFM export", async () => {
		const parsed = await loadExcelWorkbook(workbook50kBytes, {
			extension: "xlsx",
			fileName: "metrics.xlsx",
		});

		expect(parsed.sheets.length).toBe(2);
		const sheet1 = parsed.sheets[0];
		expect(sheet1?.name).toBe("Data50K");
		expect(sheet1?.rowCount).toBe(50_000);
		expect(sheet1?.colCount).toBe(5);
		expect(sheet1?.frozenRows).toBe(1);
		expect(sheet1?.frozenCols).toBe(1);
		expect(sheet1?.merges.length).toBe(1);

		if (!sheet1) {
			throw new Error("Missing first sheet");
		}
		const gridHost = document.createElement("div");
		const grid = new VirtualExcelGrid(gridHost, {
			...sheet1,
			frozenRows: 0,
			frozenCols: 0,
			merges: [{ s: { r: 0, c: 3 }, e: { r: 100, c: 3 } }],
		}, { onSelectionChange: vi.fn() });
		try {
			// Scroll far enough to exclude the origin while retaining the merged range.
			grid.selectRange({ s: { r: 60, c: 0 }, e: { r: 60, c: 0 } });
			const visibleMerges = gridHost.querySelectorAll(".ne-excel-cell--merged");
			expect(visibleMerges).toHaveLength(1);
			expect(visibleMerges[0]?.textContent).toBe("Merged Banner");

			const anchor = { r: 5, c: 4 };
			grid.selectRange({ s: anchor, e: anchor });
			const shell = gridHost.querySelector(".ne-excel-grid-shell");
			const extend = (key: string) => {
				shell?.dispatchEvent(new KeyboardEvent("keydown", { key, shiftKey: true }));
			};
			extend("ArrowUp");
			extend("ArrowUp");
			extend("ArrowLeft");
			extend("ArrowLeft");
			expect(grid.getSelection()).toEqual({
				anchor,
				range: { s: { r: 3, c: 2 }, e: anchor },
			});
			extend("ArrowDown");
			extend("ArrowRight");
			expect(grid.getSelection().range).toEqual({ s: { r: 4, c: 3 }, e: anchor });
		} finally {
			grid.destroy();
		}

		// Verify formatted number cells and formula metadata
		expect(sheet1?.getCell(0, 1)?.formula).toBe("=SUM(A1:A10)");
		expect(sheet1?.getCell(0, 1)?.text).toBe("$55.00");
		expect(sheet1?.getCell(0, 2)?.text).toBe("92.5%");

		// Measure initial 2D virtualized DOM render time (<250ms) and DOM cell node count (<600)
		const renderStart = performance.now();
		const session = new ExcelRenderSession({
			containerEl: hostEl,
			filePath: "sheets/metrics.xlsx",
			workbook: parsed,
			themeMode: "original",
		});
		const renderElapsedMs = performance.now() - renderStart;

		expect(renderElapsedMs).toBeLessThan(250);

		const renderedCells = hostEl.querySelectorAll<HTMLElement>(".ne-excel-cell");
		expect(renderedCells.length).toBeGreaterThan(20);
		expect(renderedCells.length).toBeLessThan(600);

		// Frozen panes populated
		expect(hostEl.querySelectorAll(".ne-excel-frozen-corner .ne-excel-cell").length).toBe(1);
		expect(hostEl.querySelectorAll(".ne-excel-frozen-top .ne-excel-cell").length).toBeGreaterThan(0);
		expect(hostEl.querySelectorAll(".ne-excel-frozen-left .ne-excel-cell").length).toBeGreaterThan(0);

		// Merged cell rendered with .ne-excel-cell--merged
		const mergedCells = hostEl.querySelectorAll<HTMLElement>(".ne-excel-cell--merged");
		expect(mergedCells.length).toBe(1);
		expect(mergedCells[0]?.textContent).toBe("Merged Banner");

		// Formula bar inspection for B1 (=SUM(A1:A10))
		session.selectRange({ s: { r: 0, c: 1 }, e: { r: 0, c: 1 } });
		const addressBadge = hostEl.querySelector<HTMLElement>(".ne-excel-address-badge");
		const formulaValue = hostEl.querySelector<HTMLElement>(".ne-excel-formula-value");
		expect(addressBadge?.textContent).toBe("B1");
		expect(formulaValue?.getAttribute("data-formula")).toBe("=SUM(A1:A10)");
		expect(formulaValue?.textContent).toContain("=SUM(A1:A10)");
		expect(formulaValue?.textContent).toContain("$55.00");

		// Selection Sum/Avg stats across A1:A10 (values 1..10 -> sum=55, avg=5.5, min=1, max=10)
		session.selectRange({ s: { r: 0, c: 0 }, e: { r: 9, c: 0 } });
		const stats = session.getSelectionStats();
		expect(stats.count).toBe(10);
		expect(stats.numericCount).toBe(10);
		expect(stats.sum).toBe(55);
		expect(stats.avg).toBeCloseTo(5.5, 6);
		expect(stats.min).toBe(1);
		expect(stats.max).toBe(10);

		const statusStatsText = hostEl.querySelector(".ne-excel-status-stats")?.textContent ?? "";
		expect(statusStatsText).toContain("Count: 10");
		expect(statusStatsText).toContain("Sum: 55");
		expect(statusStatsText).toContain("Avg: 5.5");

		// GFM Markdown table export for selection and workbook
		if (sheet1) {
			const rangeMd = rangeToMarkdownTable(sheet1, { s: { r: 0, c: 0 }, e: { r: 2, c: 2 } });
			expect(rangeMd).toContain("| 1 | $55.00 | 92.5% |");
			expect(rangeMd).toContain("| --- | --- | --- |");
		}
		const fullMd = session.toMarkdown();
		expect(fullMd).toContain("## Data50K");
		expect(fullMd).toContain("## Sheet2");
		expect(fullMd).toContain("| Index | Region | Quarter | Revenue | Notes |");

		// Verify 2D virtualization continues to hold when jumping to row 25,000
		session.selectRange({ s: { r: 25_000, c: 3 }, e: { r: 25_000, c: 3 } });
		const scrolledCells = hostEl.querySelectorAll<HTMLElement>(".ne-excel-cell");
		expect(scrolledCells.length).toBeLessThan(600);
		expect(hostEl.querySelector(".ne-excel-cells-layer")?.textContent).toContain("Item-25001");

		// Multi-sheet tab switching & search across sheets
		const tabs = hostEl.querySelectorAll<HTMLButtonElement>(".ne-excel-sheet-tab");
		expect(tabs.length).toBe(2);
		tabs[1]?.click();
		expect(session.getActiveSheetIndex()).toBe(1);
		expect(session.getActiveSheet()?.name).toBe("Sheet2");

		const searchHits = session.search("Incheon");
		expect(searchHits.length).toBe(1);
		expect(searchHits[0]?.locationLabel).toBe("Sheet2!B4");
		session.highlightMatch(0);
		expect(hostEl.querySelector(".ne-excel-cell.is-search-hit")?.textContent).toBe("Incheon");

		session.destroy();
		expect(hostEl.querySelector(".ne-excel-root")).toBeNull();
	});

	it("auto-decodes Korean EUC-KR .csv without mojibake and preserves leading zeros", async () => {
		const eucKrBytes = buildKoreanEucKrCsvBytes();
		const loaded = await loadExcelWorkbook(eucKrBytes, {
			extension: "csv",
			fileName: "korean-roster.csv",
		});

		expect(loaded.detectedEncoding).toBe("euc-kr");
		const sheet = loaded.sheets[0];
		expect(sheet?.rowCount).toBe(3);
		expect(sheet?.colCount).toBe(3);
		expect(sheet?.getCell(0, 0)?.text).toBe("이름");
		expect(sheet?.getCell(0, 1)?.text).toBe("부서");
		expect(sheet?.getCell(0, 2)?.text).toBe("점수");
		expect(sheet?.getCell(1, 0)?.text).toBe("홍길동");
		expect(sheet?.getCell(1, 1)?.text).toBe("개발팀");
		expect(sheet?.getCell(1, 2)?.raw).toBe(95);
		expect(sheet?.getCell(2, 0)?.text).toBe("한글");
		expect(sheet?.getCell(2, 1)?.text).toBe("가나다");
		// Leading-zero identifier preserved strictly as string without stripping zeros
		expect(sheet?.getCell(2, 2)?.type).toBe("s");
		expect(sheet?.getCell(2, 2)?.text).toBe("00123");

		const session = await excelFormatAdapter.render(
			makeExcelContext(hostEl, eucKrBytes, {
				filePath: "sheets/korean-roster.csv",
				fileName: "korean-roster.csv",
				extension: "csv",
			})
		);
		const domText = hostEl.textContent ?? "";
		expect(domText).toContain("홍길동");
		expect(domText).toContain("개발팀");
		expect(domText).toContain("00123");
		expect(domText).not.toContain("\uFFFD");

		session.destroy();
	});

	it("renders compact range table for #Sheet2!B2:D5 embed and flags macrosStripped on .xlsm", async () => {
		const target = parseEmbedSubpath("#Sheet2!B2:D5", "excel");
		expect(target).toEqual({
			kind: "sheet-range",
			sheet: "Sheet2",
			range: "B2:D5",
			raw: "#Sheet2!B2:D5",
		});

		const embedSession = await excelFormatAdapter.renderEmbed({
			...makeExcelContext(hostEl, workbook50kBytes),
			target,
		});

		expect(hostEl.querySelector(".ne-excel-embed-caption")?.textContent).toBe("Sheet2!B2:D5");
		const rows = hostEl.querySelectorAll<HTMLTableRowElement>(".ne-excel-embed-table tr");
		expect(rows.length).toBe(4);
		expect(rows[0]?.querySelectorAll("th, td").length).toBe(3);

		const embedText = hostEl.textContent ?? "";
		expect(embedText).toContain("Seoul");
		expect(embedText).toContain("Q1");
		expect(embedText).toContain("1200");
		expect(embedText).toContain("Daegu");
		expect(embedText).toContain("2600");
		// Cells outside B2:D5 must be excluded
		expect(embedText).not.toContain("Daejeon");
		expect(embedText).not.toContain("Baseline");

		const embedMd = await embedSession.toMarkdown();
		expect(embedMd).toContain("| Seoul | Q1 | 1200 |");
		expect(embedMd).toContain("| Daegu | Q4 | 2600 |");
		embedSession.destroy();

		// Macro-enabled .xlsm reports macrosStripped: true
		const macroWb = XLSX.utils.book_new();
		XLSX.utils.book_append_sheet(
			macroWb,
			XLSX.utils.aoa_to_sheet([
				["Key", "Value"],
				["Alpha", 42],
			]),
			"Macros"
		);
		const rawMacroXlsx = XLSX.write(macroWb, { bookType: "xlsx", type: "array" }) as ArrayBuffer;
		const macroEntries = unzipSync(new Uint8Array(rawMacroXlsx));
		macroEntries["xl/vbaProject.bin"] = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0x01, 0x02]);
		const xlsmBytes = zipSync(macroEntries, { level: 1 });
		let reported: SanitizationReport | undefined;
		const xlsmSession = await excelFormatAdapter.render(
			makeExcelContext(hostEl, xlsmBytes, {
				filePath: "sheets/macro-metrics.xlsm",
				fileName: "macro-metrics.xlsm",
				extension: "xlsm",
				onSanitizationReport: (r) => {
					reported = r;
				},
			})
		);
		expect(xlsmSession.sanitizationReport?.macrosStripped).toBe(true);
		expect(reported?.macrosStripped).toBe(true);
		xlsmSession.destroy();
	});

	it("keeps off-origin merged cells rendered mid-scroll (A1:A100 scrolled to row 60) and supports multi-step Shift+ArrowUp/Left selection", async () => {
		const rows: Array<Array<string | number>> = [];
		for (let r = 0; r < 140; r += 1) {
			rows.push([
				r === 0 ? "Vertical Merged Banner" : "",
				`B-${r + 1}`,
				`C-${r + 1}`,
				`D-${r + 1}`,
				`E-${r + 1}`,
			]);
		}
		const wb = XLSX.utils.book_new();
		const ws = XLSX.utils.aoa_to_sheet(rows);
		ws["!merges"] = [{ s: { r: 0, c: 0 }, e: { r: 99, c: 0 } }];
		XLSX.utils.book_append_sheet(wb, ws, "MergedTall");
		const bytes = new Uint8Array(XLSX.write(wb, { bookType: "xlsx", type: "array" }) as ArrayBuffer);

		const parsed = await loadExcelWorkbook(bytes, {
			extension: "xlsx",
			fileName: "merged-tall.xlsx",
		});
		const session = new ExcelRenderSession({
			containerEl: hostEl,
			filePath: "sheets/merged-tall.xlsx",
			workbook: parsed,
			themeMode: "original",
		});

		const sheet = parsed.sheets[0];
		expect(sheet).toBeDefined();

		// Scroll viewport down to row 60 so merge origin (0,0) is far outside the visible row window.
		session.selectRange({ s: { r: 60, c: 2 }, e: { r: 60, c: 2 } });

		// Row 0 non-merged cells (e.g. B-1) are virtualized out, yet A1:A100 remains rendered once!
		const bodyLayer = hostEl.querySelector<HTMLElement>(".ne-excel-cells-layer");
		expect(bodyLayer?.textContent).not.toContain("B-1");
		expect(bodyLayer?.textContent).toContain("B-61");

		const mergedEls = hostEl.querySelectorAll<HTMLElement>(".ne-excel-cell--merged");
		expect(mergedEls).toHaveLength(1);
		expect(mergedEls[0]?.textContent).toBe("Vertical Merged Banner");
		expect(mergedEls[0]?.getAttribute("data-r")).toBe("0");
		expect(mergedEls[0]?.getAttribute("data-c")).toBe("0");
		const expectedMergedH = (sheet?.rowOffsets[100] ?? 0) - (sheet?.rowOffsets[0] ?? 0);
		expect(mergedEls[0]?.style.getPropertyValue("--ne-h")).toBe(`${expectedMergedH}px`);

		// Scrolling completely past row 100 virtualizes A1:A100 away cleanly.
		session.selectRange({ s: { r: 130, c: 2 }, e: { r: 130, c: 2 } });
		expect(hostEl.querySelectorAll(".ne-excel-cell--merged")).toHaveLength(0);

		// Multi-step bidirectional Shift+Arrow selection from anchor D6 (r=5, c=3).
		session.selectRange({ s: { r: 5, c: 3 }, e: { r: 5, c: 3 } });
		const gridShell = hostEl.querySelector<HTMLElement>(".ne-excel-grid-shell");
		expect(gridShell).not.toBeNull();
		const addressBadge = hostEl.querySelector<HTMLElement>(".ne-excel-address-badge");

		const pressShiftArrow = (key: string): void => {
			gridShell?.dispatchEvent(
				new KeyboardEvent("keydown", { key, shiftKey: true, bubbles: true })
			);
		};

		// Extend upward twice: D6 -> D5:D6 -> D4:D6
		pressShiftArrow("ArrowUp");
		expect(addressBadge?.textContent).toBe("D5:D6");
		pressShiftArrow("ArrowUp");
		expect(addressBadge?.textContent).toBe("D4:D6");

		// Extend leftward twice: D4:D6 -> C4:D6 -> B4:D6
		pressShiftArrow("ArrowLeft");
		expect(addressBadge?.textContent).toBe("C4:D6");
		pressShiftArrow("ArrowLeft");
		expect(addressBadge?.textContent).toBe("B4:D6");

		// Reverse downward across anchor: B4:D6 -> B5:D6 -> B6:D6 -> B6:D7
		pressShiftArrow("ArrowDown");
		expect(addressBadge?.textContent).toBe("B5:D6");
		pressShiftArrow("ArrowDown");
		expect(addressBadge?.textContent).toBe("B6:D6");
		pressShiftArrow("ArrowDown");
		expect(addressBadge?.textContent).toBe("B6:D7");

		// Reverse rightward across anchor: B6:D7 -> C6:D7 -> D6:D7 -> D6:E7
		pressShiftArrow("ArrowRight");
		expect(addressBadge?.textContent).toBe("C6:D7");
		pressShiftArrow("ArrowRight");
		expect(addressBadge?.textContent).toBe("D6:D7");
		pressShiftArrow("ArrowRight");
		expect(addressBadge?.textContent).toBe("D6:E7");

		session.destroy();
	});
});
