import * as XLSX from "@e965/xlsx";
import { unzipSync, zipSync, type Zippable } from "fflate";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import {
	CorruptedDocumentError,
	parseEmbedSubpath,
	PasswordRequiredError,
	type FormatRenderContext,
	type SanitizationReport,
} from "../src/contracts/types";
import { DEFAULT_OFFICE_THEME_COLORS } from "../src/core/ooxml-charts";
import {
	excelFormatAdapter,
	ExcelRenderSession,
	loadExcelWorkbook,
	loadOdsWorkbook,
	rangeToMarkdownTable,
} from "../src/formats/excel";
import {
	applyOoxmlTint,
	parseOoxmlStylesXml,
	scanWorksheetStyleIndices,
} from "../src/formats/excel/excel-styles";
import {
	collectUniqueColumnValues,
	escapeCsvField,
	sheetRowsToCsv,
} from "../src/formats/excel/excel-utils";
import { VirtualExcelGrid } from "../src/formats/excel/virtual-grid";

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

	it("parses xl/styles.xml (theme+tint, indexed, fonts, borders, valign, wrapText) and renders visual fidelity classes & CSS vars", async () => {
		// Build a real .xlsx and inject rich OOXML styles.xml + theme1.xml + cell style indices
		const wb = XLSX.utils.book_new();
		const ws = XLSX.utils.aoa_to_sheet([
			["Theme Banner", "Indexed Warn", "Wrapped Top"],
			["Bordered Cell", "Strike & Under", "Bottom Right"],
		]);
		XLSX.utils.book_append_sheet(wb, ws, "Styled");
		const rawXlsx = new Uint8Array(XLSX.write(wb, { bookType: "xlsx", type: "array" }) as ArrayBuffer);
		const entries = unzipSync(rawXlsx);

		// Patch xl/theme/theme1.xml with custom accent1 = #2e75b6, accent2 = #c55a11
		const origThemeXml = utf8Decoder.decode(entries["xl/theme/theme1.xml"]);
		entries["xl/theme/theme1.xml"] = utf8Encoder.encode(
			origThemeXml
				.replace(/<a:accent1>[\s\S]*?<\/a:accent1>/, '<a:accent1><a:srgbClr val="2E75B6"/></a:accent1>')
				.replace(/<a:accent2>[\s\S]*?<\/a:accent2>/, '<a:accent2><a:srgbClr val="C55A11"/></a:accent2>')
		);

		const richStylesXml = `<?xml version="1.0" encoding="UTF-8"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="4">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><b/><i/><color theme="4" tint="-0.25"/></font>
    <font><u val="single"/><strike/><color indexed="10"/></font>
    <font><u val="none"/><strike val="0"/><color indexed="64"/></font>
  </fonts>
  <fills count="5">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor theme="4" tint="0.8"/><bgColor indexed="65"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor indexed="43"/></patternFill></fill>
    <fill><patternFill patternType="lightGray"><bgColor rgb="FFE2EFDA"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/></border>
    <border>
      <top style="thin"><color rgb="FF1F4E79"/></top>
      <right style="dashed"><color indexed="23"/></right>
      <bottom style="double"><color theme="5"/></bottom>
      <left style="medium"/>
    </border>
  </borders>
  <cellXfs count="6">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="3" fillId="3" borderId="0"/>
    <xf numFmtId="0" fontId="0" fillId="4" borderId="0"><alignment vertical="top" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1"/>
    <xf numFmtId="0" fontId="2" fillId="0" borderId="0"><alignment horizontal="right" vertical="bottom"/></xf>
  </cellXfs>
</styleSheet>`;
		entries["xl/styles.xml"] = utf8Encoder.encode(richStylesXml);

		// Assign explicit s="1..5" to A1, B1, C1, A2, B2, C2 in sheet1.xml
		const sheet1Xml = utf8Decoder.decode(entries["xl/worksheets/sheet1.xml"]);
		const patchedSheet1 = sheet1Xml
			.replace('<c r="A1"', '<c r="A1" s="1"')
			.replace('<c r="B1"', '<c r="B1" s="2"')
			.replace('<c r="C1"', '<c r="C1" s="3"')
			.replace('<c r="A2"', '<c r="A2" s="4"')
			.replace('<c r="B2"', '<c r="B2" s="5"')
			.replace('<c r="C2"', '<c r="C2" s="5"');
		entries["xl/worksheets/sheet1.xml"] = utf8Encoder.encode(patchedSheet1);

		const styledBytes = zipSync(entries, { level: 1 });
		const parsed = await loadExcelWorkbook(styledBytes, {
			extension: "xlsx",
			fileName: "styled.xlsx",
		});
		const sheet = parsed.sheets[0]!;

		// A1: bold + italic + theme 4 (accent1 #2e75b6) tint -0.25 fg + theme 4 tint 0.8 bg + center/middle
		const expectedLightBg = applyOoxmlTint("#2e75b6", 0.8);
		const expectedDarkFg = applyOoxmlTint("#2e75b6", -0.25);
		const a1 = sheet.getCell(0, 0);
		expect(a1?.style?.bold).toBe(true);
		expect(a1?.style?.italic).toBe(true);
		expect(a1?.style?.textColor).toBe(expectedDarkFg);
		expect(a1?.style?.bgColor).toBe(expectedLightBg);
		expect(a1?.style?.align).toBe("center");
		expect(a1?.style?.valign).toBe("middle");

		// B1: indexed="43" (#ffff99) bg, indexed="64" auto fg ignored, u="none" & strike="0" ignored
		const b1 = sheet.getCell(0, 1);
		expect(b1?.style?.bgColor).toBe("#ffff99");
		expect(b1?.style?.textColor).toBeUndefined();
		expect(b1?.style?.underline).toBeUndefined();
		expect(b1?.style?.strike).toBeUndefined();

		// C1: non-solid pattern fallback bgColor #e2efda, valign="top", wrapText=true
		const c1 = sheet.getCell(0, 2);
		expect(c1?.style?.bgColor).toBe("#e2efda");
		expect(c1?.style?.valign).toBe("top");
		expect(c1?.style?.wrapText).toBe(true);

		// A2: per-side borders (thin #1f4e79, dashed #808080, double #c55a11, medium auto)
		const a2 = sheet.getCell(1, 0);
		expect(a2?.style?.borders).toEqual({
			top: { style: "thin", color: "#1f4e79" },
			right: { style: "dashed", color: "#808080" },
			bottom: { style: "double", color: "#c55a11" },
			left: { style: "medium" },
		});

		// B2: underline + strike + indexed="10" (#ff0000) + right + bottom
		const b2 = sheet.getCell(1, 1);
		expect(b2?.style?.underline).toBe(true);
		expect(b2?.style?.strike).toBe(true);
		expect(b2?.style?.textColor).toBe("#ff0000");
		expect(b2?.style?.align).toBe("right");
		expect(b2?.style?.valign).toBe("bottom");

		// Render in ExcelRenderSession and verify DOM classes & CSS custom properties
		const session = new ExcelRenderSession({
			containerEl: hostEl,
			filePath: "sheets/styled.xlsx",
			workbook: parsed,
			themeMode: "original",
		});

		const cellEl = (r: number, c: number) =>
			hostEl.querySelector<HTMLElement>(`.ne-excel-cell[data-r="${r}"][data-c="${c}"]`);

		const elA1 = cellEl(0, 0)!;
		expect(elA1.classList.contains("ne-excel-cell--bold")).toBe(true);
		expect(elA1.classList.contains("ne-excel-cell--italic")).toBe(true);
		expect(elA1.classList.contains("ne-excel-cell--center")).toBe(true);
		expect(elA1.classList.contains("ne-excel-cell--valign-middle")).toBe(true);
		expect(elA1.classList.contains("ne-excel-cell--has-bg")).toBe(true);
		expect(elA1.classList.contains("ne-excel-cell--has-fg")).toBe(true);
		expect(elA1.style.getPropertyValue("--ne-cell-bg")).toBe(expectedLightBg);
		expect(elA1.style.getPropertyValue("--ne-cell-fg")).toBe(expectedDarkFg);

		const elC1 = cellEl(0, 2)!;
		expect(elC1.classList.contains("ne-excel-cell--wrap")).toBe(true);
		expect(elC1.classList.contains("ne-excel-cell--valign-top")).toBe(true);

		const elA2 = cellEl(1, 0)!;
		expect(elA2.classList.contains("ne-excel-cell--border-top")).toBe(true);
		expect(elA2.classList.contains("ne-excel-cell--border-right")).toBe(true);
		expect(elA2.classList.contains("ne-excel-cell--border-bottom")).toBe(true);
		expect(elA2.classList.contains("ne-excel-cell--border-left")).toBe(true);
		expect(elA2.style.getPropertyValue("--ne-border-top")).toBe("1px solid #1f4e79");
		expect(elA2.style.getPropertyValue("--ne-border-right")).toBe("1px dashed #808080");
		expect(elA2.style.getPropertyValue("--ne-border-bottom")).toBe("3px double #c55a11");
		expect(elA2.style.getPropertyValue("--ne-border-left")).toBe("2px solid #1f2937");

		const elB2 = cellEl(1, 1)!;
		expect(elB2.classList.contains("ne-excel-cell--underline")).toBe(true);
		expect(elB2.classList.contains("ne-excel-cell--strike")).toBe(false);
		const b2StrikeSpan = elB2.querySelector<HTMLElement>(".ne-excel-strike-text");
		expect(b2StrikeSpan).not.toBeNull();
		expect(b2StrikeSpan?.textContent).toBe("Strike & Under");
		expect(elB2.classList.contains("ne-excel-cell--right")).toBe(true);
		expect(elB2.classList.contains("ne-excel-cell--valign-bottom")).toBe(true);
		expect(elB2.style.getPropertyValue("--ne-cell-fg")).toBe("#ff0000");

		// Verify zero-DOM scanner skips plain styles, <row s="1">, and s="0"
		const plainStyles = parseOoxmlStylesXml(
			`<styleSheet><fonts><font/></fonts><fills><fill><patternFill patternType="none"/></fill></fills><borders><border/></borders><cellXfs><xf fontId="0" fillId="0" borderId="0"/><xf fontId="0" fillId="0" borderId="0"/></cellXfs></styleSheet>`,
			DEFAULT_OFFICE_THEME_COLORS
		);
		expect(
			scanWorksheetStyleIndices(
				utf8Encoder.encode(`<worksheet><sheetData><row r="1" s="1"><c r="A1" s="1"><v>1</v></c></row></sheetData></worksheet>`),
				plainStyles
			).size
		).toBe(0);

		const scannedMixed = scanWorksheetStyleIndices(
			utf8Encoder.encode(
				`<worksheet><sheetData><row r="1" s="1"><c r="A1" s="0"><v>0</v></c><c r="b2" s="1"><v>foo s="1"</v></c></row></sheetData></worksheet>`
			),
			[{}, { bold: true }]
		);
		expect(Array.from(scannedMixed.entries())).toEqual([["B2", 1]]);

		// Single-entry style table with non-empty style at index 0 is preserved for s="0",
		// and explicit empty s="1" is also recorded so it overrides non-empty default style 0
		const scannedZero = scanWorksheetStyleIndices(
			utf8Encoder.encode(`<worksheet><sheetData><row r="1"><c r="A1" s="0"><v>1</v></c><c r="B1" s="1"><v>2</v></c></row></sheetData></worksheet>`),
			[{ bold: true, textColor: "#112233" }, {}]
		);
		expect(Array.from(scannedZero.entries())).toEqual([["A1", 0], ["B1", 1]]);

		session.destroy();
	});

	it("renders safe external & internal hyperlinks, navigates sheets on internal click, and strictly rejects javascript:/data:/vbscript:/file: links", async () => {
		const wb = XLSX.utils.book_new();
		const ws1 = XLSX.utils.aoa_to_sheet([
			["Docs Link", "Mail Link", "Jump Sheet2", "Jump Quoted"],
			["Bad JS", "Bad Data", "Bad VBS", "Bad File"],
		]);
		const setLinkCell = (addr: string, v: string, l: XLSX.Hyperlink): void => {
			ws1[addr] = { t: "s", v, l };
		};
		setLinkCell("A1", "Docs Link", { Target: "https://example.com/guide", Tooltip: "External docs" });
		setLinkCell("B1", "Mail Link", { Target: "mailto:hello@example.com" });
		setLinkCell("C1", "Jump Sheet2", { Target: "#Sheet2!B2", Tooltip: "Go to Sheet2 B2" });
		setLinkCell("D1", "Jump Quoted", { Target: "#'Summary Sheet'!A2" });
		setLinkCell("E1", "Jump Local", { Target: "#$B$3" });
		ws1["B3"] = { t: "s", v: "LocalTarget" };
		ws1["!ref"] = "A1:E3";
		setLinkCell("A2", "Bad JS", { Target: "javascript:alert(1)" });
		setLinkCell("B2", "Bad Data", { Target: "data:text/html,<script>alert(1)</script>" });
		setLinkCell("C2", "Bad VBS", { Target: "vbscript:msgbox(1)" });
		setLinkCell("D2", "Bad File", { Target: "file:///C:/Windows/win.ini" });
		XLSX.utils.book_append_sheet(wb, ws1, "Main");

		const ws2 = XLSX.utils.aoa_to_sheet([
			["ColA", "ColB"],
			["Row2A", "TargetValue"],
		]);
		XLSX.utils.book_append_sheet(wb, ws2, "Sheet2");

		const ws3 = XLSX.utils.aoa_to_sheet([
			["Header"],
			["QuotedTarget"],
		]);
		XLSX.utils.book_append_sheet(wb, ws3, "Summary Sheet");

		const bytes = new Uint8Array(XLSX.write(wb, { bookType: "xlsx", type: "array" }) as ArrayBuffer);
		const parsed = await loadExcelWorkbook(bytes, {
			extension: "xlsx",
			fileName: "links.xlsx",
		});

		const mainSheet = parsed.sheets[0]!;
		expect(mainSheet.getCell(0, 0)?.hyperlink).toEqual({
			target: "https://example.com/guide",
			tooltip: "External docs",
			internal: false,
		});
		expect(mainSheet.getCell(0, 1)?.hyperlink).toEqual({
			target: "mailto:hello@example.com",
			internal: false,
		});
		expect(mainSheet.getCell(0, 2)?.hyperlink).toEqual({
			target: "#Sheet2!B2",
			tooltip: "Go to Sheet2 B2",
			internal: true,
		});
		expect(mainSheet.getCell(0, 3)?.hyperlink).toEqual({
			target: "#'Summary Sheet'!A2",
			internal: true,
		});
		// All dangerous schemes strictly stripped
		expect(mainSheet.getCell(1, 0)?.hyperlink).toBeUndefined();
		expect(mainSheet.getCell(1, 1)?.hyperlink).toBeUndefined();
		expect(mainSheet.getCell(1, 2)?.hyperlink).toBeUndefined();
		expect(mainSheet.getCell(1, 3)?.hyperlink).toBeUndefined();

		const session = new ExcelRenderSession({
			containerEl: hostEl,
			filePath: "sheets/links.xlsx",
			workbook: parsed,
			themeMode: "original",
		});

		const extLink = hostEl.querySelector<HTMLAnchorElement>('.ne-excel-cell[data-r="0"][data-c="0"] a.ne-excel-link');
		expect(extLink).not.toBeNull();
		expect(extLink?.getAttribute("href")).toBe("https://example.com/guide");
		expect(extLink?.getAttribute("target")).toBe("_blank");
		expect(extLink?.getAttribute("rel")).toBe("noopener noreferrer");
		expect(extLink?.getAttribute("title")).toBe("External docs");

		const mailLink = hostEl.querySelector<HTMLAnchorElement>('.ne-excel-cell[data-r="0"][data-c="1"] a.ne-excel-link');
		expect(mailLink?.getAttribute("href")).toBe("mailto:hello@example.com");

		// Dangerous cells must NOT render any anchor elements
		for (let c = 0; c < 4; c += 1) {
			expect(hostEl.querySelector(`.ne-excel-cell[data-r="1"][data-c="${c}"] a`)).toBeNull();
		}

		// Clicking internal link #Sheet2!B2 switches sheet and selects B2
		const internalLink = hostEl.querySelector<HTMLAnchorElement>('.ne-excel-cell[data-r="0"][data-c="2"] a.ne-excel-link');
		expect(internalLink).not.toBeNull();
		internalLink?.dispatchEvent(new MouseEvent("mousedown", { button: 0, bubbles: true }));
		internalLink?.click();
		expect(session.getActiveSheetIndex()).toBe(1);
		expect(session.getActiveSheet()?.name).toBe("Sheet2");
		expect(hostEl.querySelector(".ne-excel-address-badge")?.textContent).toBe("B2");
		expect(hostEl.querySelector(".ne-excel-formula-value")?.textContent).toBe("TargetValue");

		// Switch back to Main and click quoted-sheet internal link #'Summary Sheet'!A2
		session.switchSheet(0);
		const quotedLink = hostEl.querySelector<HTMLAnchorElement>('.ne-excel-cell[data-r="0"][data-c="3"] a.ne-excel-link');
		quotedLink?.click();
		expect(session.getActiveSheetIndex()).toBe(2);
		expect(session.getActiveSheet()?.name).toBe("Summary Sheet");
		expect(hostEl.querySelector(".ne-excel-address-badge")?.textContent).toBe("A2");

		// Switch back to Main and click sheet-local range link #$B$3 -> stays on Main and selects B3
		session.switchSheet(0);
		const localLink = hostEl.querySelector<HTMLAnchorElement>('.ne-excel-cell[data-r="0"][data-c="4"] a.ne-excel-link');
		expect(localLink).not.toBeNull();
		localLink?.click();
		expect(session.getActiveSheetIndex()).toBe(0);
		expect(session.getActiveSheet()?.name).toBe("Main");
		expect(hostEl.querySelector(".ne-excel-address-badge")?.textContent).toBe("B3");
		expect(hostEl.querySelector(".ne-excel-formula-value")?.textContent).toBe("LocalTarget");

		session.destroy();
	});

	it("supports interactive column drag-resize, clamping [36, 640], double-click auto-fit, and cleans up drag listeners on destroy", async () => {
		const wb = XLSX.utils.book_new();
		const ws = XLSX.utils.aoa_to_sheet([
			["ID", "Short", "Long Column Header Description Text"],
			[1, "Val", "A considerably wider cell value for auto-fit testing"],
		]);
		XLSX.utils.book_append_sheet(wb, ws, "Resize");
		const bytes = new Uint8Array(XLSX.write(wb, { bookType: "xlsx", type: "array" }) as ArrayBuffer);
		const parsed = await loadExcelWorkbook(bytes, {
			extension: "xlsx",
			fileName: "resize.xlsx",
		});

		const session = new ExcelRenderSession({
			containerEl: hostEl,
			filePath: "sheets/resize.xlsx",
			workbook: parsed,
			themeMode: "original",
		});

		const sheet = session.getActiveSheet()!;
		const initialCol1W = sheet.colWidths[1]!;
		const initialCol2Offset = sheet.colOffsets[2]!;

		const resizer1 = hostEl.querySelector<HTMLElement>('.ne-excel-col-resizer[data-col="1"]');
		expect(resizer1).not.toBeNull();
		expect(resizer1?.getAttribute("role")).toBe("separator");
		expect(resizer1?.getAttribute("aria-orientation")).toBe("vertical");

		// Drag column 1 wider by +80px
		resizer1?.dispatchEvent(new MouseEvent("mousedown", { button: 0, clientX: 200, bubbles: true }));
		expect(hostEl.querySelector(".ne-excel-grid-shell")?.classList.contains("is-resizing-col")).toBe(true);
		document.dispatchEvent(new MouseEvent("mousemove", { clientX: 280, bubbles: true }));
		document.dispatchEvent(new MouseEvent("mouseup", { clientX: 280, bubbles: true }));

		expect(hostEl.querySelector(".ne-excel-grid-shell")?.classList.contains("is-resizing-col")).toBe(false);
		expect(parsed.sheets[0]!.colWidths[1]).toBe(initialCol1W);
		expect(parsed.sheets[0]!.colOffsets[2]).toBe(initialCol2Offset);
		expect(sheet.colWidths[1]).toBe(initialCol1W + 80);
		expect(sheet.colOffsets[2]).toBe(initialCol2Offset + 80);
		expect(
			hostEl.querySelector<HTMLElement>('.ne-excel-cell[data-r="0"][data-c="1"]')?.style.getPropertyValue("--ne-w")
		).toBe(`${initialCol1W + 80}px`);
		expect(
			hostEl.querySelector<HTMLElement>('.ne-excel-cell[data-r="0"][data-c="2"]')?.style.getPropertyValue("--ne-x")
		).toBe(`${52 + initialCol2Offset + 80}px`);

		// Drag below minimum clamps to 36px, above maximum clamps to 640px
		const resizer1Again = hostEl.querySelector<HTMLElement>('.ne-excel-col-resizer[data-col="1"]');
		resizer1Again?.dispatchEvent(new MouseEvent("mousedown", { button: 0, clientX: 300, bubbles: true }));
		document.dispatchEvent(new MouseEvent("mousemove", { clientX: -500, bubbles: true }));
		expect(sheet.colWidths[1]).toBe(36);
		document.dispatchEvent(new MouseEvent("mousemove", { clientX: 2500, bubbles: true }));
		expect(sheet.colWidths[1]).toBe(640);
		document.dispatchEvent(new MouseEvent("mouseup", { clientX: 2500, bubbles: true }));

		// Double-click auto-fit on column 2 expands from default 104px to fit the wide text
		const initialCol2W = sheet.colWidths[2]!;
		const resizer2 = hostEl.querySelector<HTMLElement>('.ne-excel-col-resizer[data-col="2"]');
		resizer2?.dispatchEvent(new MouseEvent("dblclick", { bubbles: true }));
		expect(sheet.colWidths[2]!).toBeGreaterThan(initialCol2W);
		expect(sheet.colWidths[2]!).toBeLessThanOrEqual(640);

		// Destroy mid-drag cleans up document listeners
		const resizer0 = hostEl.querySelector<HTMLElement>('.ne-excel-col-resizer[data-col="0"]');
		const widthBeforeDestroy = sheet.colWidths[0]!;
		resizer0?.dispatchEvent(new MouseEvent("mousedown", { button: 0, clientX: 100, bubbles: true }));
		session.destroy();
		document.dispatchEvent(new MouseEvent("mousemove", { clientX: 250, bubbles: true }));
		document.dispatchEvent(new MouseEvent("mouseup", { clientX: 250, bubbles: true }));
		expect(sheet.colWidths[0]).toBe(widthBeforeDestroy);
	});

	it("cycles view-only column sort (asc -> desc -> none) with numeric/text ordering, blanks last, pinned header, resizer click guard, and projected formula/copy/location/quote reads", async () => {
		const wb = XLSX.utils.book_new();
		const ws = XLSX.utils.aoa_to_sheet([
			["Name", "Amount", "Tag"],
			["charlie", 100, "Z"],
			["Alice", 2, "a"],
			["", "", "blank"],
			["bob", 15, "B"],
		]);
		XLSX.utils.book_append_sheet(wb, ws, "Sales");
		const bytes = new Uint8Array(XLSX.write(wb, { bookType: "xlsx", type: "array" }) as ArrayBuffer);
		const parsed = await loadExcelWorkbook(bytes, {
			extension: "xlsx",
			fileName: "sort-test.xlsx",
		});

		const session = new ExcelRenderSession({
			containerEl: hostEl,
			filePath: "sheets/sort-test.xlsx",
			workbook: parsed,
			themeMode: "original",
		});

		const readColumnTexts = (col: number): string[] =>
			Array.from(hostEl.querySelectorAll<HTMLElement>(`.ne-excel-cell[data-c="${col}"]`))
				.sort((a, b) => Number(a.getAttribute("data-r")) - Number(b.getAttribute("data-r")))
				.map((el) => el.textContent ?? "");

		// Clicking resizer must NOT trigger sort
		const resizer1 = hostEl.querySelector<HTMLElement>('.ne-excel-col-resizer[data-col="1"]');
		resizer1?.click();
		expect(hostEl.querySelector(".ne-excel-col-sort-indicator")).toBeNull();
		expect(readColumnTexts(0)).toEqual(["Name", "charlie", "Alice", "", "bob"]);

		// 1st click on column B (Amount): numeric asc (2, 15, 100), blank last, header pinned
		hostEl.querySelector<HTMLElement>('.ne-excel-col-header[data-col="1"]')?.click();
		expect(hostEl.querySelector('.ne-excel-col-header[data-col="1"] .ne-excel-col-sort-indicator')?.textContent).toBe("▲");
		expect(readColumnTexts(0)).toEqual(["Name", "Alice", "bob", "charlie", ""]);
		expect(readColumnTexts(1)).toEqual(["Amount", "2", "15", "100", ""]);

		// Underlying workbook & sheet model must NEVER be mutated
		expect(parsed.sheets[0]!.getCell(1, 0)?.text).toBe("charlie");
		expect(parsed.sheets[0]!.getCell(1, 1)?.raw).toBe(100);
		expect(session.getActiveSheet()?.getCell(1, 0)?.text).toBe("charlie");

		// Clicking visual row 1 ("Alice", original sheet row 2 -> A3) reads projected row in formula bar, location, quote, copy
		hostEl.querySelector<HTMLElement>('.ne-excel-cell[data-r="1"][data-c="0"]')?.dispatchEvent(
			new MouseEvent("mousedown", { button: 0, bubbles: true })
		);
		expect(hostEl.querySelector(".ne-excel-address-badge")?.textContent).toBe("A3");
		expect(hostEl.querySelector(".ne-excel-formula-value")?.textContent).toBe("Alice");
		expect(session.getCurrentLocation()).toEqual({
			target: { kind: "sheet-range", sheet: "Sales", range: "A3" },
			label: "Sales!A3",
		});
		const quote = session.getQuoteExcerpt();
		expect(quote?.label).toBe("Sales!A3");
		expect(quote?.text).toContain("| Alice |");

		// Copy Markdown & TSV for sorted visual range (rows 0..2, cols 0..1) exports sorted rows
		session.selectRange({ s: { r: 0, c: 0 }, e: { r: 2, c: 1 } });
		hostEl.querySelector<HTMLButtonElement>(".ne-excel-copy-md-btn")?.click();
		expect(clipboardWriteText).toHaveBeenLastCalledWith("| Name | Amount |\n| --- | --- |\n| Alice | 2 |\n| bob | 15 |");
		hostEl.querySelector<HTMLButtonElement>(".ne-excel-copy-tsv-btn")?.click();
		expect(clipboardWriteText).toHaveBeenLastCalledWith("Name\tAmount\nAlice\t2\nbob\t15");

		// 2nd click on column B: numeric desc (100, 15, 2), blank STILL last
		hostEl.querySelector<HTMLElement>('.ne-excel-col-header[data-col="1"]')?.click();
		expect(hostEl.querySelector('.ne-excel-col-header[data-col="1"] .ne-excel-col-sort-indicator')?.textContent).toBe("▼");
		expect(readColumnTexts(0)).toEqual(["Name", "charlie", "bob", "Alice", ""]);
		expect(readColumnTexts(1)).toEqual(["Amount", "100", "15", "2", ""]);

		// 3rd click on column B: clears sort back to original order
		hostEl.querySelector<HTMLElement>('.ne-excel-col-header[data-col="1"]')?.click();
		expect(hostEl.querySelector(".ne-excel-col-sort-indicator")).toBeNull();
		expect(readColumnTexts(0)).toEqual(["Name", "charlie", "Alice", "", "bob"]);

		// Text sort on column A: case-insensitive asc (Alice, bob, charlie, blank) then desc (charlie, bob, Alice, blank)
		hostEl.querySelector<HTMLElement>('.ne-excel-col-header[data-col="0"]')?.click();
		expect(readColumnTexts(0)).toEqual(["Name", "Alice", "bob", "charlie", ""]);
		hostEl.querySelector<HTMLElement>('.ne-excel-col-header[data-col="0"]')?.click();
		expect(readColumnTexts(0)).toEqual(["Name", "charlie", "bob", "Alice", ""]);

		// Direct VirtualExcelGrid API check
		const gridHost = createDiv();
		const grid = new VirtualExcelGrid(gridHost, parsed.sheets[0]!, { onSelectionChange: vi.fn() });
		try {
			expect(grid.getSortState()).toEqual({ col: null, dir: null });
			expect(grid.getVisibleRowCount()).toBe(5);
			grid.setSort(1, "asc");
			expect(grid.getSortState()).toEqual({ col: 1, dir: "asc" });
			grid.setRowFilter("bob");
			expect(grid.getVisibleRowCount()).toBe(2);
			grid.setRowFilter("");
			grid.setSort(null, null);
			expect(grid.getSortState()).toEqual({ col: null, dir: null });
			expect(grid.getVisibleRowCount()).toBe(5);
		} finally {
			grid.destroy();
		}

		session.destroy();
	});

	it("filters data rows live with count badge, keeps header pinned, and resets sort & filter on clear or sheet switch", async () => {
		const wb = XLSX.utils.book_new();
		const ws1 = XLSX.utils.aoa_to_sheet([
			["City", "Quarter", "Revenue"],
			["Seoul", "Q1", 1200],
			["Busan", "Q2", 1850],
			["Incheon", "Q3", 2100],
			["Seoul-West", "Q4", 950],
		]);
		const ws2 = XLSX.utils.aoa_to_sheet([
			["Item", "Count"],
			["Alpha", 10],
			["Beta", 20],
		]);
		XLSX.utils.book_append_sheet(wb, ws1, "Regions");
		XLSX.utils.book_append_sheet(wb, ws2, "Inventory");
		const bytes = new Uint8Array(XLSX.write(wb, { bookType: "xlsx", type: "array" }) as ArrayBuffer);
		const parsed = await loadExcelWorkbook(bytes, {
			extension: "xlsx",
			fileName: "filter-test.xlsx",
		});

		const session = new ExcelRenderSession({
			containerEl: hostEl,
			filePath: "sheets/filter-test.xlsx",
			workbook: parsed,
			themeMode: "original",
		});

		const filterInput = hostEl.querySelector<HTMLInputElement>(".ne-excel-filter-input");
		const filterCount = hostEl.querySelector<HTMLElement>(".ne-excel-filter-count");
		expect(filterInput).not.toBeNull();
		expect(filterInput?.getAttribute("type")).toBe("search");
		expect(filterInput?.getAttribute("aria-label")).toBe("Filter rows");
		expect(filterCount?.classList.contains("ne-excel-hidden")).toBe(true);

		const readCol0 = (): string[] =>
			Array.from(hostEl.querySelectorAll<HTMLElement>('.ne-excel-cell[data-c="0"]'))
				.sort((a, b) => Number(a.getAttribute("data-r")) - Number(b.getAttribute("data-r")))
				.map((el) => el.textContent ?? "");

		// Live case-insensitive filter across cells ("seoul" matches 2 of 4 data rows, header "City" stays pinned)
		if (filterInput) {
			filterInput.value = "seoul";
			filterInput.dispatchEvent(new Event("input", { bubbles: true }));
		}
		expect(filterCount?.classList.contains("ne-excel-hidden")).toBe(false);
		expect(filterCount?.textContent).toBe("2 / 4");
		expect(readCol0()).toEqual(["City", "Seoul", "Seoul-West"]);

		// Noncontiguous filtered selection (source rows A2 and A5) must not emit A2:A5 bounding range
		session.selectRange({ s: { r: 1, c: 0 }, e: { r: 2, c: 0 } });
		expect(session.getCurrentLocation()).toBeNull();
		expect(session.getQuoteExcerpt()).toBeNull();
		expect(hostEl.querySelector(".ne-excel-address-badge")?.textContent).toBe("—");
		session.selectRange({ s: { r: 0, c: 0 }, e: { r: 1, c: 0 } });
		expect(session.getCurrentLocation()?.target).toEqual({ kind: "sheet-range", sheet: "Regions", range: "A1:A2" });

		// Combine with numeric ascending sort on Revenue (950 before 1200)
		hostEl.querySelector<HTMLElement>('.ne-excel-col-header[data-col="2"]')?.click();
		expect(readCol0()).toEqual(["City", "Seoul-West", "Seoul"]);
		expect(hostEl.querySelector('.ne-excel-col-header[data-col="2"] .ne-excel-col-sort-indicator')?.textContent).toBe("▲");

		// Clearing filter restores all 4 data rows and hides count badge (sort stays active until cleared or sheet switch)
		if (filterInput) {
			filterInput.value = "";
			filterInput.dispatchEvent(new Event("input", { bubbles: true }));
		}
		expect(filterCount?.classList.contains("ne-excel-hidden")).toBe(true);
		expect(readCol0()).toEqual(["City", "Seoul-West", "Seoul", "Busan", "Incheon"]);

		// Re-apply filter and switch to sheet 2 -> resets both filter input/badge and sort state cleanly
		if (filterInput) {
			filterInput.value = "q3";
			filterInput.dispatchEvent(new Event("input", { bubbles: true }));
		}
		expect(filterCount?.textContent).toBe("1 / 4");
		expect(readCol0()).toEqual(["City", "Incheon"]);

		const tabs = hostEl.querySelectorAll<HTMLButtonElement>(".ne-excel-sheet-tab");
		tabs[1]?.click();
		expect(session.getActiveSheetIndex()).toBe(1);
		expect(filterInput?.value).toBe("");
		expect(filterCount?.classList.contains("ne-excel-hidden")).toBe(true);
		expect(hostEl.querySelector(".ne-excel-col-sort-indicator")).toBeNull();
		expect(readCol0()).toEqual(["Item", "Alpha", "Beta"]);

		// Underlying workbook remained untouched
		expect(parsed.sheets[0]!.getCell(1, 0)?.text).toBe("Seoul");
		expect(parsed.sheets[0]!.getCell(4, 0)?.text).toBe("Seoul-West");

		session.destroy();
	});

	it("renders dual underline+strike cells with .ne-excel-cell--underline and nested .ne-excel-strike-text span for text and hyperlinks", async () => {
		const wb = XLSX.utils.book_new();
		const ws = XLSX.utils.aoa_to_sheet([
			["Both Wrapped", "Strike Only", "Link Both"],
		]);
		ws["C1"] = { t: "s", v: "Deprecated Docs", l: { Target: "https://example.com/old" } };
		XLSX.utils.book_append_sheet(wb, ws, "Decor");
		const rawXlsx = new Uint8Array(XLSX.write(wb, { bookType: "xlsx", type: "array" }) as ArrayBuffer);
		const entries = unzipSync(rawXlsx);

		entries["xl/styles.xml"] = utf8Encoder.encode(`<?xml version="1.0" encoding="UTF-8"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="3">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><u val="single"/><strike/></font>
    <font><strike/></font>
  </fonts>
  <fills count="1"><fill><patternFill patternType="none"/></fill></fills>
  <borders count="1"><border/></borders>
  <cellXfs count="3">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0"><alignment wrapText="1"/></xf>
    <xf numFmtId="0" fontId="2" fillId="0" borderId="0"/>
  </cellXfs>
</styleSheet>`);

		const sheet1Xml = utf8Decoder.decode(entries["xl/worksheets/sheet1.xml"]);
		entries["xl/worksheets/sheet1.xml"] = utf8Encoder.encode(
			sheet1Xml
				.replace('<c r="A1"', '<c r="A1" s="1"')
				.replace('<c r="B1"', '<c r="B1" s="2"')
				.replace('<c r="C1"', '<c r="C1" s="1"')
		);

		const parsed = await loadExcelWorkbook(zipSync(entries, { level: 1 }), {
			extension: "xlsx",
			fileName: "decor.xlsx",
		});

		const session = new ExcelRenderSession({
			containerEl: hostEl,
			filePath: "sheets/decor.xlsx",
			workbook: parsed,
			themeMode: "original",
		});

		const a1 = hostEl.querySelector<HTMLElement>('.ne-excel-cell[data-r="0"][data-c="0"]')!;
		expect(a1.classList.contains("ne-excel-cell--underline")).toBe(true);
		expect(a1.classList.contains("ne-excel-cell--strike")).toBe(false);
		expect(a1.classList.contains("ne-excel-cell--wrap")).toBe(true);
		expect(a1.querySelector("span.ne-excel-strike-text")?.textContent).toBe("Both Wrapped");

		const b1 = hostEl.querySelector<HTMLElement>('.ne-excel-cell[data-r="0"][data-c="1"]')!;
		expect(b1.classList.contains("ne-excel-cell--strike")).toBe(true);
		expect(b1.classList.contains("ne-excel-cell--underline")).toBe(false);
		expect(b1.querySelector(".ne-excel-strike-text")).toBeNull();
		expect(b1.textContent).toBe("Strike Only");

		const c1 = hostEl.querySelector<HTMLElement>('.ne-excel-cell[data-r="0"][data-c="2"]')!;
		expect(c1.classList.contains("ne-excel-cell--underline")).toBe(true);
		expect(c1.classList.contains("ne-excel-cell--strike")).toBe(false);
		const linkStrike = c1.querySelector<HTMLElement>("a.ne-excel-link > span.ne-excel-strike-text");
		expect(linkStrike).not.toBeNull();
		expect(linkStrike?.textContent).toBe("Deprecated Docs");

		session.destroy();
	});

	it("exports RFC 4180 CSV with escapeCsvField & sheetRowsToCsv and collects sorted unique column values", async () => {
		expect(escapeCsvField("")).toBe("");
		expect(escapeCsvField("Seoul")).toBe("Seoul");
		expect(escapeCsvField("Seoul, KR")).toBe('"Seoul, KR"');
		expect(escapeCsvField('Say "hello"')).toBe('"Say ""hello"""');
		expect(escapeCsvField("line1\nline2")).toBe('"line1\nline2"');
		expect(escapeCsvField("line1\r\nline2")).toBe('"line1\r\nline2"');
		expect(escapeCsvField('a,"b"\nc')).toBe('"a,""b""\nc"');

		const wb = XLSX.utils.book_new();
		const ws = XLSX.utils.aoa_to_sheet([
			["City", "Note", "Amount"],
			["  Seoul  ", 'He said "hi", ok', 1200],
			["Busan", "Line1\nLine2", 800],
			["", "Plain", 500],
			["Seoul", "Comma, value", 1500],
		]);
		XLSX.utils.book_append_sheet(wb, ws, "CsvData");
		const bytes = new Uint8Array(XLSX.write(wb, { bookType: "xlsx", type: "array" }) as ArrayBuffer);
		const parsed = await loadExcelWorkbook(bytes, {
			extension: "xlsx",
			fileName: "csv-export.xlsx",
		});
		const sheet = parsed.sheets[0]!;

		// Full sheet export when visibleRows is null
		const fullCsv = sheetRowsToCsv(sheet, null);
		expect(fullCsv).toBe(
			[
				"City,Note,Amount",
				'  Seoul  ,"He said ""hi"", ok",1200',
				'Busan,"Line1\nLine2",800',
				",Plain,500",
				'Seoul,"Comma, value",1500',
			].join("\n")
		);

		// Filtered + sorted rowMap export
		const filteredCsv = sheetRowsToCsv(sheet, [0, 4, 1]);
		expect(filteredCsv).toBe(
			[
				"City,Note,Amount",
				'Seoul,"Comma, value",1500',
				'  Seoul  ,"He said ""hi"", ok",1200',
			].join("\n")
		);

		// maxRows cap and empty visibleRows
		expect(sheetRowsToCsv(sheet, [0, 1, 2], 2)).toBe(
			["City,Note,Amount", '  Seoul  ,"He said ""hi"", ok",1200'].join("\n")
		);
		expect(sheetRowsToCsv(sheet, [])).toBe("");

		// Unique column values: trimmed, sorted, blank "" placed last, header excluded
		const uniqueAll = collectUniqueColumnValues(sheet, 0, 1);
		expect(uniqueAll).toEqual({ values: ["Busan", "Seoul", ""], truncated: false });

		const uniqueCapped = collectUniqueColumnValues(sheet, 0, 1, 2);
		expect(uniqueCapped.values.length).toBe(2);
		expect(uniqueCapped.truncated).toBe(true);
	});

	it("opens column filter popover without triggering sort, filters & combines with global text filter/sort, copies filtered CSV, resets on clear/sheet switch, and cleans up on destroy", async () => {
		const wb = XLSX.utils.book_new();
		const ws1 = XLSX.utils.aoa_to_sheet([
			["City", "Tag", "Revenue", "Note"],
			["Seoul", "Alpha", 1200, "Q1, core"],
			["Busan", "Beta", 1850, 'Quote "B"'],
			["", "Alpha", 400, "Blank city"],
			["Seoul", "Beta", 950, "Line1\nLine2"],
			["Incheon", "Alpha", 2100, "Port"],
		]);
		const ws2 = XLSX.utils.aoa_to_sheet([
			["Item", "Count"],
			["Widget", 10],
			["Gadget", 20],
		]);
		XLSX.utils.book_append_sheet(wb, ws1, "Sales");
		XLSX.utils.book_append_sheet(wb, ws2, "Stock");
		const bytes = new Uint8Array(XLSX.write(wb, { bookType: "xlsx", type: "array" }) as ArrayBuffer);
		const parsed = await loadExcelWorkbook(bytes, {
			extension: "xlsx",
			fileName: "col-filter.xlsx",
		});

		const session = new ExcelRenderSession({
			containerEl: hostEl,
			filePath: "sheets/col-filter.xlsx",
			workbook: parsed,
			themeMode: "original",
		});

		const readCol = (col: number): string[] =>
			Array.from(hostEl.querySelectorAll<HTMLElement>(`.ne-excel-cell[data-c="${col}"]`))
				.sort((a, b) => Number(a.getAttribute("data-r")) - Number(b.getAttribute("data-r")))
				.map((el) => el.textContent ?? "");

		const filterInput = hostEl.querySelector<HTMLInputElement>(".ne-excel-filter-input");
		const filterCount = hostEl.querySelector<HTMLElement>(".ne-excel-filter-count");
		const copyCsvBtn = hostEl.querySelector<HTMLButtonElement>(".ne-excel-copy-csv-btn");
		expect(copyCsvBtn).not.toBeNull();
		expect(copyCsvBtn?.textContent).toBe("Copy filtered CSV");

		// Clicking .ne-excel-col-filter-btn opens popover and must NOT trigger sort
		const col0FilterBtn = hostEl.querySelector<HTMLButtonElement>('.ne-excel-col-filter-btn[data-col="0"]');
		expect(col0FilterBtn).not.toBeNull();
		expect(col0FilterBtn?.getAttribute("aria-label")).toBe("Filter column values");
		col0FilterBtn?.click();

		expect(hostEl.querySelector(".ne-excel-col-sort-indicator")).toBeNull();
		expect(hostEl.querySelector('.ne-excel-col-header[data-col="0"]')?.getAttribute("aria-sort")).toBe("none");

		const popover = hostEl.querySelector<HTMLElement>(".ne-excel-col-filter-popover");
		expect(popover).not.toBeNull();
		expect(popover?.style.getPropertyValue("--ne-filter-x")).toMatch(/^\d+px$/);
		expect(popover?.style.getPropertyValue("--ne-filter-y")).toMatch(/^\d+px$/);

		const items = Array.from(popover?.querySelectorAll<HTMLElement>(".ne-excel-col-filter-item") ?? []);
		expect(items.map((el) => el.getAttribute("data-value"))).toEqual(["Busan", "Incheon", "Seoul", ""]);
		expect(items[3]?.querySelector(".ne-excel-col-filter-label")?.textContent).toBe("(Blank)");

		// Click Clear -> unchecks all checkboxes -> 0 / 5 matched
		popover?.querySelector<HTMLButtonElement>(".ne-excel-col-filter-clear")?.click();
		expect(filterCount?.classList.contains("ne-excel-hidden")).toBe(false);
		expect(filterCount?.textContent).toBe("0 / 5");
		expect(readCol(0)).toEqual(["City"]);
		expect(hostEl.querySelector('.ne-excel-col-filter-btn[data-col="0"]')?.classList.contains("is-filtered")).toBe(true);

		// Check "Seoul" and "(Blank)" -> matches rows 1, 3, 4 (3 / 5)
		const toggleValue = (val: string, checked: boolean): void => {
			const cb = hostEl.querySelector<HTMLInputElement>(
				`.ne-excel-col-filter-item[data-value="${val}"] input[type="checkbox"]`
			);
			expect(cb).not.toBeNull();
			if (cb) {
				cb.checked = checked;
				cb.dispatchEvent(new Event("change", { bubbles: true }));
			}
		};
		toggleValue("Seoul", true);
		toggleValue("", true);
		expect(filterCount?.textContent).toBe("3 / 5");
		expect(readCol(0)).toEqual(["City", "Seoul", "", "Seoul"]);

		// Escape closes the popover cleanly
		document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
		expect(hostEl.querySelector(".ne-excel-col-filter-popover")).toBeNull();

		// Combine column filter with global text filter ("alpha" -> Seoul/Alpha and Blank/Alpha) + Revenue asc sort (400 then 1200)
		if (filterInput) {
			filterInput.value = "alpha";
			filterInput.dispatchEvent(new Event("input", { bubbles: true }));
		}
		expect(filterCount?.textContent).toBe("2 / 5");
		expect(readCol(2)).toEqual(["Revenue", "1200", "400"]);

		hostEl.querySelector<HTMLElement>('.ne-excel-col-header[data-col="2"]')?.click();
		expect(readCol(2)).toEqual(["Revenue", "400", "1200"]);
		expect(readCol(0)).toEqual(["City", "", "Seoul"]);

		// Copy filtered CSV exports ONLY the filtered & sorted rows with RFC 4180 quoting
		copyCsvBtn?.click();
		expect(clipboardWriteText).toHaveBeenLastCalledWith(
			["City,Tag,Revenue,Note", ",Alpha,400,Blank city", 'Seoul,Alpha,1200,"Q1, core"'].join("\n")
		);

		// Clear global filter, re-open column 0 popover, click Select all -> clears column filter & restores all 5 rows
		if (filterInput) {
			filterInput.value = "";
			filterInput.dispatchEvent(new Event("input", { bubbles: true }));
		}
		expect(filterCount?.textContent).toBe("3 / 5");

		hostEl.querySelector<HTMLButtonElement>('.ne-excel-col-filter-btn[data-col="0"]')?.click();
		const popover2 = hostEl.querySelector<HTMLElement>(".ne-excel-col-filter-popover");
		expect(popover2).not.toBeNull();
		popover2?.querySelector<HTMLButtonElement>(".ne-excel-col-filter-select-all")?.click();
		expect(hostEl.querySelector('.ne-excel-col-filter-btn[data-col="0"]')?.classList.contains("is-filtered")).toBe(false);
		expect(filterCount?.classList.contains("ne-excel-hidden")).toBe(true);
		expect(readCol(0).length).toBe(6);

		// Clicking outside closes popover
		document.body.click();
		expect(hostEl.querySelector(".ne-excel-col-filter-popover")).toBeNull();

		// Re-checking all distinct checkboxes (not truncated) automatically clears column filter
		hostEl.querySelector<HTMLButtonElement>('.ne-excel-col-filter-btn[data-col="0"]')?.click();
		toggleValue("Busan", false);
		expect(hostEl.querySelector('.ne-excel-col-filter-btn[data-col="0"]')?.classList.contains("is-filtered")).toBe(true);
		expect(filterCount?.textContent).toBe("4 / 5");
		toggleValue("Busan", true);
		expect(hostEl.querySelector('.ne-excel-col-filter-btn[data-col="0"]')?.classList.contains("is-filtered")).toBe(false);
		expect(filterCount?.classList.contains("ne-excel-hidden")).toBe(true);

		// Clicking same column filter button again toggles popover closed
		hostEl.querySelector<HTMLButtonElement>('.ne-excel-col-filter-btn[data-col="0"]')?.click();
		expect(hostEl.querySelector(".ne-excel-col-filter-popover")).toBeNull();

		// Re-apply column filter while popover is open, then switch sheet -> closes popover & resets column filter
		hostEl.querySelector<HTMLButtonElement>('.ne-excel-col-filter-btn[data-col="0"]')?.click();
		toggleValue("Busan", false);
		expect(hostEl.querySelector('.ne-excel-col-filter-btn[data-col="0"]')?.classList.contains("is-filtered")).toBe(true);
		expect(filterCount?.textContent).toBe("4 / 5");

		const tabs = hostEl.querySelectorAll<HTMLButtonElement>(".ne-excel-sheet-tab");
		tabs[1]?.click();
		expect(hostEl.querySelector(".ne-excel-col-filter-popover")).toBeNull();
		expect(hostEl.querySelector('.ne-excel-col-filter-btn[data-col="0"]')?.classList.contains("is-filtered")).toBe(false);
		expect(filterCount?.classList.contains("ne-excel-hidden")).toBe(true);
		expect(readCol(0)).toEqual(["Item", "Widget", "Gadget"]);

		// Direct VirtualExcelGrid API check for columnFilters & fast path
		const onViewChange = vi.fn();
		const gridHost = createDiv();
		const grid = new VirtualExcelGrid(gridHost, parsed.sheets[0]!, {
			onSelectionChange: vi.fn(),
			onViewChange,
		});
		try {
			expect(grid.getVisibleRows()).toBeNull();
			expect(grid.getColumnFilter(0)).toBeNull();
			expect(grid.getFilterCounts()).toEqual({ matched: 5, total: 5, active: false });

			grid.setColumnFilter(0, new Set(["Seoul"]));
			expect(grid.getColumnFilter(0)).toEqual(new Set(["Seoul"]));
			expect(grid.getFilterCounts()).toEqual({ matched: 2, total: 5, active: true });
			expect(grid.getVisibleRows()).toEqual([0, 1, 4]);
			expect(onViewChange).toHaveBeenCalledTimes(1);

			grid.setColumnFilter(1, new Set(["Beta"]));
			expect(grid.getVisibleRows()).toEqual([0, 4]);
			expect(grid.getFilterCounts()).toEqual({ matched: 1, total: 5, active: true });

			grid.clearAllColumnFilters();
			expect(grid.getColumnFilter(0)).toBeNull();
			expect(grid.getColumnFilter(1)).toBeNull();
			expect(grid.getVisibleRows()).toBeNull();
			expect(grid.getFilterCounts()).toEqual({ matched: 5, total: 5, active: false });
		} finally {
			grid.destroy();
		}

		// Open popover and destroy session -> removes popover and document listeners cleanly
		hostEl.querySelector<HTMLButtonElement>('.ne-excel-col-filter-btn[data-col="0"]')?.click();
		expect(hostEl.querySelector(".ne-excel-col-filter-popover")).not.toBeNull();
		session.destroy();
		expect(hostEl.querySelector(".ne-excel-col-filter-popover")).toBeNull();
		expect(hostEl.querySelector(".ne-excel-root")).toBeNull();
		expect(() => {
			document.body.click();
			document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
		}).not.toThrow();
	});
});

interface SyntheticOdsOptions {
	includeMacro?: boolean;
	encrypted?: boolean;
	emptyTables?: boolean;
	trailingStyledEmptyRows?: boolean;
}

const ODS_XML_NS = [
	'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"',
	'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"',
	'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"',
	'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"',
	'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"',
	'xmlns:xlink="http://www.w3.org/1999/xlink"',
	'xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2"',
].join(" ");

function buildSyntheticOdsBytes(options: SyntheticOdsOptions = {}): Uint8Array {
	const manifestXml = options.encrypted
		? `<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">
  <manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/>
  <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml">
    <manifest:encryption-data manifest:checksum-type="SHA256/1K" manifest:checksum="abc123">
      <manifest:algorithm manifest:algorithm-name="http://www.w3.org/2009/xmlenc11#aes256-gcm" manifest:initialisation-vector="iv123"/>
      <manifest:key-derivation manifest:key-derivation-name="PBKDF2" manifest:iteration-count="100000" manifest:salt="salt123"/>
    </manifest:encryption-data>
  </manifest:file-entry>
</manifest:manifest>`
		: `<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">
  <manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/>
  <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>
  <manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/>
</manifest:manifest>`;

	const stylesXml = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-styles ${ODS_XML_NS} office:version="1.2">
  <office:styles>
    <style:style style:name="Default" style:family="table-cell"/>
    <style:style style:name="HeaderBase" style:family="table-cell" style:parent-style-name="Default">
      <style:table-cell-properties fo:background-color="#d9e1f2" fo:border="0.75pt solid #1f4e79" style:vertical-align="middle"/>
      <style:text-properties fo:font-weight="bold" fo:color="#1f4e79"/>
      <style:paragraph-properties fo:text-align="center"/>
    </style:style>
    <style:style style:name="BoldColDefault" style:family="table-cell">
      <style:text-properties fo:font-weight="bold"/>
    </style:style>
    <style:style style:name="ColBase" style:family="table-column">
      <style:table-column-properties style:column-width="4cm"/>
    </style:style>
    <style:style style:name="RowHeaderBase" style:family="table-row">
      <style:table-row-properties style:row-height="1cm"/>
    </style:style>
  </office:styles>
</office:document-styles>`;

	const trailingStyledRowXml = options.trailingStyledEmptyRows
		? `<table:table-row table:number-rows-repeated="1048576">
          <table:table-cell table:style-name="ceHeader"/>
          <table:table-cell table:number-columns-repeated="16383"/>
        </table:table-row>`
		: `<table:table-row table:number-rows-repeated="1048576">
          <table:table-cell table:number-columns-repeated="16384"/>
        </table:table-row>`;

	const tablesXml = options.emptyTables
		? ""
		: `
      <table:table table:name="Summary">
        <table:table-column table:style-name="coWide" table:default-cell-style-name="BoldColDefault"/>
        <table:table-column table:style-name="coMedium" table:number-columns-repeated="2"/>
        <table:table-column table:number-columns-repeated="16381"/>

        <table:table-row table:style-name="roHeader">
          <table:table-cell table:style-name="ceHeader" office:value-type="string"><text:p>Metric</text:p></table:table-cell>
          <table:table-cell table:style-name="ceHeader" table:number-columns-spanned="2" table:number-rows-spanned="1" office:value-type="string"><text:p>Financials</text:p></table:table-cell>
          <table:covered-table-cell/>
          <table:table-cell table:style-name="ceHeader" office:value-type="string"><text:p>Tag</text:p></table:table-cell>
          <table:table-cell table:style-name="ceHeader" office:value-type="string"><text:p>Notes</text:p></table:table-cell>
          <table:table-cell table:number-columns-repeated="16379"/>
        </table:table-row>

        <table:table-row table:style-name="roData">
          <table:table-cell table:style-name="Default" office:value-type="string"><text:p>Revenue</text:p></table:table-cell>
          <table:table-cell office:value-type="currency" office:currency="USD" office:value="1200"><text:p>$1,200.00</text:p></table:table-cell>
          <table:table-cell office:value-type="percentage" office:value="0.625"><text:p>62.5%</text:p></table:table-cell>
          <table:table-cell office:value-type="string"><text:p>Core</text:p></table:table-cell>
          <table:table-cell office:value-type="string"><text:p>Q1, main</text:p></table:table-cell>
          <table:table-cell table:number-columns-repeated="16384"/>
        </table:table-row>

        <table:table-row table:style-name="roData">
          <table:table-cell office:value-type="string"><text:p>Services</text:p></table:table-cell>
          <table:table-cell office:value-type="float" office:value="800"><text:p>800</text:p></table:table-cell>
          <table:table-cell office:value-type="percentage" office:value="0.375"><text:p>37.5%</text:p></table:table-cell>
          <table:table-cell office:value-type="string"><text:p>Growth</text:p></table:table-cell>
          <table:table-cell office:value-type="string"><text:p>Q2</text:p></table:table-cell>
          <table:table-cell table:number-columns-repeated="16384"/>
        </table:table-row>

        <table:table-row table:style-name="roData">
          <table:table-cell table:style-name="ceDecor" office:value-type="string"><text:p>Total</text:p></table:table-cell>
          <table:table-cell table:formula="of:=SUM([.B2:.B3])" office:value-type="currency" office:currency="USD" office:value="2000"><text:p>$2,000.00</text:p></table:table-cell>
          <table:table-cell table:number-columns-repeated="3" office:value-type="string"><text:p>Verified</text:p></table:table-cell>
          <table:table-cell table:number-columns-repeated="16384"/>
        </table:table-row>

        ${trailingStyledRowXml}
      </table:table>

      <table:table table:name="Details">
        <table:table-column table:number-columns-repeated="5"/>
        <table:table-row>
          <table:table-cell office:value-type="string"><text:p>Item</text:p></table:table-cell>
          <table:table-cell office:value-type="string"><text:p>Active</text:p></table:table-cell>
          <table:table-cell office:value-type="string"><text:p>Updated</text:p></table:table-cell>
          <table:table-cell office:value-type="string"><text:p>Reference</text:p></table:table-cell>
          <table:table-cell office:value-type="string"><text:p>Unsafe</text:p></table:table-cell>
          <table:table-cell table:number-columns-repeated="16384"/>
        </table:table-row>
        <table:table-row>
          <table:table-cell office:value-type="string"><text:p>Alpha</text:p></table:table-cell>
          <table:table-cell office:value-type="boolean" office:boolean-value="true"><text:p>TRUE</text:p></table:table-cell>
          <table:table-cell office:value-type="date" office:date-value="2026-04-01"><text:p>2026-04-01</text:p></table:table-cell>
          <table:table-cell office:value-type="string"><text:p><text:a xlink:href="https://example.com/ods-guide" xlink:title="ODS Guide">External Docs</text:a></text:p></table:table-cell>
          <table:table-cell office:value-type="string"><text:p><text:a xlink:href="javascript:alert(1)">Blocked Script</text:a></text:p></table:table-cell>
        </table:table-row>
        <table:table-row>
          <table:table-cell office:value-type="string"><text:p>Beta</text:p></table:table-cell>
          <table:table-cell office:value-type="boolean" office:boolean-value="false"/>
          <table:table-cell office:value-type="date" office:date-value="2026-05-15"/>
          <table:table-cell office:value-type="string"><text:p><text:a xlink:href="#Summary.B4" xlink:title="Jump Total">Go Summary</text:a></text:p></table:table-cell>
          <table:table-cell office:value-type="string"><text:p><text:a xlink:href="data:text/html,&lt;script&gt;alert(1)&lt;/script&gt;">Blocked Data</text:a></text:p></table:table-cell>
        </table:table-row>
        <table:table-row table:number-rows-repeated="1048573">
          <table:table-cell table:number-columns-repeated="16384"/>
        </table:table-row>
      </table:table>`;

	const contentXml = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-content ${ODS_XML_NS} office:version="1.2">
  <office:automatic-styles>
    <style:style style:name="coWide" style:family="table-column" style:parent-style-name="ColBase"/>
    <style:style style:name="coMedium" style:family="table-column">
      <style:table-column-properties style:column-width="140px"/>
    </style:style>
    <style:style style:name="roHeader" style:family="table-row" style:parent-style-name="RowHeaderBase"/>
    <style:style style:name="roData" style:family="table-row">
      <style:table-row-properties style:row-height="30px"/>
    </style:style>
    <style:style style:name="ceHeader" style:family="table-cell" style:parent-style-name="HeaderBase">
      <style:table-cell-properties fo:border-bottom="2pt solid #c55a11"/>
      <style:text-properties fo:font-style="italic"/>
    </style:style>
    <style:style style:name="ceDecor" style:family="table-cell">
      <style:text-properties style:text-underline-type="single" style:text-line-through-type="single"/>
    </style:style>
  </office:automatic-styles>
  <office:body>
    <office:spreadsheet>${tablesXml}
    </office:spreadsheet>
  </office:body>
</office:document-content>`;

	const entries: Zippable = {
		mimetype: utf8Encoder.encode("application/vnd.oasis.opendocument.spreadsheet"),
		"META-INF/manifest.xml": utf8Encoder.encode(manifestXml),
		"styles.xml": utf8Encoder.encode(stylesXml),
		"content.xml": utf8Encoder.encode(contentXml),
	};
	if (options.includeMacro) {
		entries["Basic/Standard/Macro.xba"] = utf8Encoder.encode("<script:module>Sub Main\nEnd Sub</script:module>");
	}
	return zipSync(entries, { level: 1 });
}

describe("OpenDocument Spreadsheet (.ods) Viewer Suite", () => {
	let hostEl: HTMLElement;
	let clipboardWriteText: ReturnType<typeof vi.fn>;

	beforeEach(() => {
		hostEl = document.createElement("div");
		document.body.appendChild(hostEl);
		clipboardWriteText = vi.fn().mockResolvedValue(undefined);
		Object.defineProperty(navigator, "clipboard", {
			value: { writeText: clipboardWriteText },
			configurable: true,
		});
	});

	afterEach(() => {
		hostEl.remove();
		vi.restoreAllMocks();
	});

	it("parses multi-sheet .ods with inherited styles, formulas, repeated cells, merges, hyperlinks, macro stripping, and LibreOffice repeat-trimming", async () => {
		const odsBytes = buildSyntheticOdsBytes({ includeMacro: true });

		const parseStart = performance.now();
		const workbook = await loadExcelWorkbook(odsBytes, {
			extension: "ods",
			fileName: "budget.ods",
		});
		const parseElapsedMs = performance.now() - parseStart;

		expect(parseElapsedMs).toBeLessThan(250);
		expect(workbook.sanitizationReport.macrosStripped).toBe(true);
		expect(workbook.sheets.length).toBe(2);

		// Sheet 1 ("Summary"): exact trimmed dimensions despite 16384 cols & 1048576 rows repeated
		const summary = workbook.sheets[0]!;
		expect(summary.name).toBe("Summary");
		expect(summary.rowCount).toBe(4);
		expect(summary.colCount).toBe(5);
		expect(summary.merges).toEqual([{ s: { r: 0, c: 1 }, e: { r: 0, c: 2 } }]);

		// Column widths (inherited 4cm -> 151px, explicit 140px, default 104px) & row heights (inherited 1cm -> 38px, 30px)
		expect(summary.colWidths[0]).toBe(151);
		expect(summary.colWidths[1]).toBe(140);
		expect(summary.colWidths[2]).toBe(140);
		expect(summary.colWidths[3]).toBe(104);
		expect(summary.rowHeights[0]).toBe(38);
		expect(summary.rowHeights[1]).toBe(30);

		// Inherited header style (HeaderBase from styles.xml + ceHeader overrides in content.xml)
		const headerCell = summary.getCell(0, 0);
		expect(headerCell?.text).toBe("Metric");
		expect(headerCell?.style).toEqual({
			bold: true,
			italic: true,
			textColor: "#1F4E79",
			bgColor: "#D9E1F2",
			align: "center",
			valign: "middle",
			borders: {
				top: { style: "thin", color: "#1F4E79" },
				right: { style: "thin", color: "#1F4E79" },
				bottom: { style: "medium", color: "#C55A11" },
				left: { style: "thin", color: "#1F4E79" },
			},
		});

		// Merged origin cell & covered cell slot
		expect(summary.getCell(0, 1)?.text).toBe("Financials");
		expect(summary.getCell(0, 2)).toBeUndefined();
		expect(summary.getCell(0, 3)?.text).toBe("Tag");
		expect(summary.getCell(0, 4)?.text).toBe("Notes");

		// ODF 1.2 style precedence: explicit table:style-name="Default" overrides BoldColDefault on col 0,
		// while cell without table:style-name inherits BoldColDefault
		expect(summary.getCell(1, 0)?.style?.bold).toBeUndefined();
		expect(summary.getCell(2, 0)?.style?.bold).toBe(true);
		expect(summary.getCell(3, 0)?.style?.underline).toBe(true);
		expect(summary.getCell(3, 0)?.style?.strike).toBe(true);

		// Currency, numeric, percentage, and OpenFormula normalization (of:=SUM([.B2:.B3]) -> =SUM(...))
		const currencyCell = summary.getCell(1, 1);
		expect(currencyCell?.type).toBe("n");
		expect(currencyCell?.raw).toBe(1200);
		expect(currencyCell?.text).toBe("$1,200.00");
		expect(currencyCell?.style?.align).toBe("right");

		const percentCell = summary.getCell(1, 2);
		expect(percentCell?.type).toBe("n");
		expect(percentCell?.raw).toBe(0.625);
		expect(percentCell?.text).toBe("62.5%");

		const floatCell = summary.getCell(2, 1);
		expect(floatCell?.type).toBe("n");
		expect(floatCell?.raw).toBe(800);
		expect(floatCell?.text).toBe("800");

		const formulaCell = summary.getCell(3, 1);
		expect(formulaCell?.type).toBe("n");
		expect(formulaCell?.raw).toBe(2000);
		expect(formulaCell?.text).toBe("$2,000.00");
		expect(formulaCell?.formula).toBe("=SUM([.B2:.B3])");

		// Repeated non-empty cells (table:number-columns-repeated="3") populate C4, D4, E4
		expect(summary.getCell(3, 2)?.text).toBe("Verified");
		expect(summary.getCell(3, 3)?.text).toBe("Verified");
		expect(summary.getCell(3, 4)?.text).toBe("Verified");

		// Sheet 2 ("Details"): string, boolean, date, safe external + internal hyperlinks, unsafe schemes blocked
		const details = workbook.sheets[1]!;
		expect(details.name).toBe("Details");
		expect(details.rowCount).toBe(3);
		expect(details.colCount).toBe(5);

		expect(details.getCell(1, 0)?.text).toBe("Alpha");
		expect(details.getCell(1, 1)).toMatchObject({ raw: true, text: "TRUE", type: "b" });
		expect(details.getCell(1, 1)?.style?.align).toBe("center");
		expect(details.getCell(2, 1)).toMatchObject({ raw: false, text: "FALSE", type: "b" });

		const date1 = details.getCell(1, 2);
		expect(date1?.type).toBe("d");
		expect(date1?.text).toBe("2026-04-01");
		expect(date1?.raw).toBeInstanceOf(Date);
		const date2 = details.getCell(2, 2);
		expect(date2?.type).toBe("d");
		expect(date2?.text).toBe("2026-05-15");
		expect(date2?.raw).toBeInstanceOf(Date);

		expect(details.getCell(1, 3)?.hyperlink).toEqual({
			target: "https://example.com/ods-guide",
			tooltip: "ODS Guide",
			internal: false,
		});
		expect(details.getCell(2, 3)?.hyperlink).toEqual({
			target: "#Summary!B4",
			tooltip: "Jump Total",
			internal: true,
		});
		// Unsafe javascript: and data: links strictly stripped while keeping plain text
		expect(details.getCell(1, 4)?.text).toBe("Blocked Script");
		expect(details.getCell(1, 4)?.hyperlink).toBeUndefined();
		expect(details.getCell(2, 4)?.text).toBe("Blocked Data");
		expect(details.getCell(2, 4)?.hyperlink).toBeUndefined();

		// Trailing LibreOffice column-styled empty rows (number-rows-repeated="1048576" with bg/border style) must also trim cleanly
		const styledBlankBytes = buildSyntheticOdsBytes({ trailingStyledEmptyRows: true });
		const styledBlankWb = loadOdsWorkbook(styledBlankBytes);
		expect(styledBlankWb.sheets[0]?.rowCount).toBe(4);
		expect(styledBlankWb.sheets[0]?.colCount).toBe(5);
	});

	it("integrates .ods end-to-end via excelFormatAdapter.render (grid, sheet switch, search, sort, column filter, CSV/Markdown export, destroy), renderEmbed, and extractIndexData", async () => {
		const odsBytes = buildSyntheticOdsBytes({ includeMacro: true });
		let reportedSanitization: SanitizationReport | undefined;

		const session = await excelFormatAdapter.render(
			makeExcelContext(hostEl, odsBytes, {
				filePath: "sheets/budget.ods",
				fileName: "budget.ods",
				extension: "ods",
				onSanitizationReport: (r) => {
					reportedSanitization = r;
				},
			})
		);

		expect(session.family).toBe("excel");
		expect(session.sanitizationReport?.macrosStripped).toBe(true);
		expect(reportedSanitization?.macrosStripped).toBe(true);
		expect(session.getOutline().map((item) => item.title)).toEqual(["Summary", "Details"]);

		// Rendered virtualized grid styles & merged banner
		const elA1 = hostEl.querySelector<HTMLElement>('.ne-excel-cell[data-r="0"][data-c="0"]')!;
		expect(elA1.classList.contains("ne-excel-cell--bold")).toBe(true);
		expect(elA1.classList.contains("ne-excel-cell--italic")).toBe(true);
		expect(elA1.classList.contains("ne-excel-cell--center")).toBe(true);
		expect(elA1.style.getPropertyValue("--ne-cell-bg")).toBe("#D9E1F2");
		expect(elA1.style.getPropertyValue("--ne-border-bottom")).toBe("2px solid #C55A11");

		const mergedBanner = hostEl.querySelector<HTMLElement>(".ne-excel-cell--merged");
		expect(mergedBanner?.textContent).toBe("Financials");

		// Formula bar inspection for B4
		hostEl.querySelector<HTMLElement>('.ne-excel-cell[data-r="3"][data-c="1"]')?.dispatchEvent(
			new MouseEvent("mousedown", { button: 0, bubbles: true })
		);
		expect(hostEl.querySelector(".ne-excel-address-badge")?.textContent).toBe("B4");
		expect(hostEl.querySelector(".ne-excel-formula-value")?.getAttribute("data-formula")).toBe("=SUM([.B2:.B3])");
		expect(hostEl.querySelector(".ne-excel-formula-value")?.textContent).toContain("$2,000.00");

		// Sorting on Summary column B (numeric asc -> desc -> none)
		const readCol = (col: number): string[] =>
			Array.from(hostEl.querySelectorAll<HTMLElement>(`.ne-excel-cell[data-c="${col}"]`))
				.sort((a, b) => Number(a.getAttribute("data-r")) - Number(b.getAttribute("data-r")))
				.map((el) => el.textContent ?? "");

		hostEl.querySelector<HTMLElement>('.ne-excel-col-header[data-col="1"]')?.click();
		expect(readCol(0)).toEqual(["Metric", "Services", "Revenue", "Total"]);
		hostEl.querySelector<HTMLElement>('.ne-excel-col-header[data-col="1"]')?.click();
		expect(readCol(0)).toEqual(["Metric", "Total", "Revenue", "Services"]);
		hostEl.querySelector<HTMLElement>('.ne-excel-col-header[data-col="1"]')?.click();
		expect(readCol(0)).toEqual(["Metric", "Revenue", "Services", "Total"]);

		// Column filtering on Tag (col 3) + filtered RFC 4180 CSV export
		hostEl.querySelector<HTMLButtonElement>('.ne-excel-col-filter-btn[data-col="3"]')?.click();
		const popover = hostEl.querySelector<HTMLElement>(".ne-excel-col-filter-popover");
		expect(popover).not.toBeNull();
		popover?.querySelector<HTMLButtonElement>(".ne-excel-col-filter-clear")?.click();
		const coreCb = hostEl.querySelector<HTMLInputElement>(
			'.ne-excel-col-filter-item[data-value="Core"] input[type="checkbox"]'
		);
		expect(coreCb).not.toBeNull();
		if (coreCb) {
			coreCb.checked = true;
			coreCb.dispatchEvent(new Event("change", { bubbles: true }));
		}
		expect(hostEl.querySelector(".ne-excel-filter-count")?.textContent).toBe("1 / 3");
		expect(readCol(0)).toEqual(["Metric", "Revenue"]);

		hostEl.querySelector<HTMLButtonElement>(".ne-excel-copy-csv-btn")?.click();
		expect(clipboardWriteText).toHaveBeenLastCalledWith(
			['Metric,Financials,,Tag,Notes', 'Revenue,"$1,200.00",62.5%,Core,"Q1, main"'].join("\n")
		);

		// Sheet switching -> Details, verify safe/unsafe links and internal hyperlink navigation back to Summary!B4
		const tabs = hostEl.querySelectorAll<HTMLButtonElement>(".ne-excel-sheet-tab");
		expect(tabs.length).toBe(2);
		tabs[1]?.click();
		expect(readCol(0)).toEqual(["Item", "Alpha", "Beta"]);

		const extAnchor = hostEl.querySelector<HTMLAnchorElement>('.ne-excel-cell[data-r="1"][data-c="3"] a.ne-excel-link');
		expect(extAnchor?.getAttribute("href")).toBe("https://example.com/ods-guide");
		expect(extAnchor?.getAttribute("target")).toBe("_blank");
		expect(extAnchor?.getAttribute("rel")).toBe("noopener noreferrer");
		expect(hostEl.querySelector('.ne-excel-cell[data-r="1"][data-c="4"] a')).toBeNull();
		expect(hostEl.querySelector('.ne-excel-cell[data-r="2"][data-c="4"] a')).toBeNull();

		const internalAnchor = hostEl.querySelector<HTMLAnchorElement>('.ne-excel-cell[data-r="2"][data-c="3"] a.ne-excel-link');
		expect(internalAnchor?.getAttribute("href")).toBe("#Summary!B4");
		internalAnchor?.click();
		expect(hostEl.querySelector(".ne-excel-sheet-tab.is-active")?.textContent).toBe("Summary");
		expect(hostEl.querySelector(".ne-excel-address-badge")?.textContent).toBe("B4");

		// Search across both sheets + highlightMatch switches to Details
		const hits = session.search("Alpha");
		expect(hits.length).toBe(1);
		expect(hits[0]?.locationLabel).toBe("Details!A2");
		session.highlightMatch(0);
		expect(hostEl.querySelector(".ne-excel-sheet-tab.is-active")?.textContent).toBe("Details");
		expect(hostEl.querySelector(".ne-excel-cell.is-search-hit")?.textContent).toBe("Alpha");

		// Workbook Markdown export includes both sheets
		const fullMd = await session.toMarkdown();
		expect(fullMd).toContain("## Summary");
		expect(fullMd).toContain("| Revenue | $1,200.00 | 62.5% | Core | Q1, main |");
		expect(fullMd).toContain("## Details");
		expect(fullMd).toContain("| Alpha | TRUE | 2026-04-01 | External Docs | Blocked Script |");

		session.destroy();
		expect(hostEl.querySelector(".ne-excel-root")).toBeNull();

		// renderEmbed with { kind: "sheet-range", sheet: "Summary", range: "A1:C3" }
		const embedSession = await excelFormatAdapter.renderEmbed({
			...makeExcelContext(hostEl, odsBytes, {
				filePath: "sheets/budget.ods",
				fileName: "budget.ods",
				extension: "ods",
			}),
			target: { kind: "sheet-range", sheet: "Summary", range: "A1:C3" },
		});

		expect(hostEl.querySelector(".ne-excel-embed-caption")?.textContent).toBe("Summary!A1:C3");
		const embedRows = hostEl.querySelectorAll<HTMLTableRowElement>(".ne-excel-embed-table tr");
		expect(embedRows.length).toBe(3);
		const headerCells = embedRows[0]?.querySelectorAll<HTMLTableCellElement>("th") ?? [];
		expect(headerCells.length).toBe(2);
		expect(headerCells[0]?.textContent).toBe("Metric");
		expect(headerCells[1]?.textContent).toBe("Financials");
		expect(headerCells[1]?.colSpan).toBe(2);
		expect(hostEl.textContent).toContain("$1,200.00");
		expect(hostEl.textContent).toContain("37.5%");
		expect(hostEl.textContent).not.toContain("Verified");

		const embedMd = await embedSession.toMarkdown();
		expect(embedMd).toContain("| Metric | Financials |  |");
		expect(embedMd).toContain("| --- | --- | --- |");
		expect(embedMd).toContain("| Revenue | $1,200.00 | 62.5% |");
		expect(embedMd).toContain("| Services | 800 | 37.5% |");
		embedSession.destroy();
		expect(hostEl.querySelector(".ne-excel-embed-root")).toBeNull();

		// extractIndexData extracts both sheets with family: "excel"
		const indexed = await excelFormatAdapter.extractIndexData(
			toArrayBuffer(odsBytes),
			"sheets/budget.ods",
			"ods",
			1_700_000_000_000,
			odsBytes.byteLength
		);
		expect(indexed).not.toBeNull();
		expect(indexed?.family).toBe("excel");
		expect(indexed?.title).toBe("budget");
		expect(indexed?.sections.length).toBe(2);
		expect(indexed?.sections[0]?.locationLabel).toBe("Summary");
		expect(indexed?.sections[0]?.subpath).toBe("#Summary");
		expect(indexed?.sections[0]?.text).toContain("Revenue");
		expect(indexed?.sections[0]?.text).toContain("$2,000.00");
		expect(indexed?.sections[1]?.locationLabel).toBe("Details");
		expect(indexed?.sections[1]?.subpath).toBe("#Details");
		expect(indexed?.sections[1]?.text).toContain("Alpha");
		expect(indexed?.sections[1]?.text).toContain("2026-04-01");
	});

	it("throws PasswordRequiredError on encrypted .ods and CorruptedDocumentError on non-ZIP or table-less .ods packages", async () => {
		// Encrypted .ods (META-INF/manifest.xml with <manifest:encryption-data>)
		const encryptedOds = buildSyntheticOdsBytes({ encrypted: true });
		expect(() => loadOdsWorkbook(encryptedOds)).toThrow(PasswordRequiredError);
		await expect(
			loadExcelWorkbook(encryptedOds, { extension: "ods", fileName: "secret.ods" })
		).rejects.toMatchObject({
			name: "PasswordRequiredError",
			format: "ods",
			reason: "unsupported-encryption",
		});
		await expect(
			excelFormatAdapter.render(
				makeExcelContext(hostEl, encryptedOds, {
					filePath: "sheets/secret.ods",
					fileName: "secret.ods",
					extension: "ods",
				})
			)
		).rejects.toBeInstanceOf(PasswordRequiredError);

		// Invalid / non-ZIP bytes
		const garbageBytes = utf8Encoder.encode("not a zip archive at all");
		expect(() => loadOdsWorkbook(garbageBytes)).toThrow(CorruptedDocumentError);
		await expect(
			loadExcelWorkbook(garbageBytes, { extension: "ods", fileName: "broken.ods" })
		).rejects.toMatchObject({
			name: "CorruptedDocumentError",
			format: "ods",
		});

		// Valid ZIP with zero <table:table> elements
		const emptyTablesOds = buildSyntheticOdsBytes({ emptyTables: true });
		expect(() => loadOdsWorkbook(emptyTablesOds)).toThrow(CorruptedDocumentError);
		await expect(
			loadExcelWorkbook(emptyTablesOds, { extension: "ods", fileName: "empty.ods" })
		).rejects.toMatchObject({
			name: "CorruptedDocumentError",
			format: "ods",
		});

		// Valid ZIP missing content.xml
		const missingContentZip = zipSync(
			{ mimetype: utf8Encoder.encode("application/vnd.oasis.opendocument.spreadsheet") },
			{ level: 1 }
		);
		expect(() => loadOdsWorkbook(missingContentZip)).toThrow(CorruptedDocumentError);

		// extractIndexData degrades gracefully to null on corrupted/encrypted .ods
		expect(
			await excelFormatAdapter.extractIndexData(
				toArrayBuffer(encryptedOds),
				"sheets/secret.ods",
				"ods",
				1_700_000_000_000,
				encryptedOds.byteLength
			)
		).toBeNull();
		expect(
			await excelFormatAdapter.extractIndexData(
				toArrayBuffer(garbageBytes),
				"sheets/broken.ods",
				"ods",
				1_700_000_000_000,
				garbageBytes.byteLength
			)
		).toBeNull();
	});
});
