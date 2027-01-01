import * as XLSX from "@e965/xlsx";
import { unzipSync } from "fflate";
import {
	CorruptedDocumentError,
	createEmptySanitizationReport,
	isMacroEnabledExtension,
	PasswordRequiredError,
	type OfficeExtension,
	type SanitizationReport,
} from "../../contracts/types";
import { isActiveXPath, isVbaExecutablePath, isZipContainer, sanitizeRelationshipsXml, sanitizeSvgWithReport } from "../../core/ooxml";
import { DEFAULT_OFFICE_THEME_COLORS, parseOoxmlChart, parseThemeColors, type OfficeThemeColors } from "../../core/ooxml-charts";
import { clamp, toUint8Array, utf8Decoder, utf8Encoder } from "../../utils/dom";
import {
	decryptOfficeBytesIfNeeded,
	getAttrByLocalName,
	getCompanionRelsPath,
	getLocalName,
	getZipText,
	indexZipEntries,
	parseRelsMap,
	parseXmlDoc,
	transcodeOfficeImage,
} from "../../utils/ooxml-helpers";
import { parseDelimitedSheet } from "./csv-parser";
import { hasNonEmptyCellStyle, parseOoxmlStylesXml, scanWorksheetStyleIndices } from "./excel-styles";
import {
	buildCumulativeOffsets,
	DEFAULT_COL_WIDTH_PX,
	DEFAULT_ROW_HEIGHT_PX,
	formatCellAddress,
	type CellHyperlink,
	type CellRange,
	type CellStyleMeta,
	type ParsedSheetModel,
	type SheetCellData,
	type SheetChartAsset,
	type SheetImageAsset,
} from "./excel-utils";
import { loadOdsWorkbook } from "./ods-loader";

export interface ParsedWorkbookModel {
	sheets: ParsedSheetModel[];
	theme: OfficeThemeColors;
	sanitizationReport: SanitizationReport;
	detectedEncoding?: string;
}
export interface ExcelLoadOptions {
	extension: OfficeExtension;
	fileName: string;
	password?: string;
	requestPassword?: (reason?: string) => Promise<string | null>;
}
interface OoxmlSheetExtras {
	freezeBySheetName: Map<string, { frozenRows: number; frozenCols: number }>;
	chartsBySheetName: Map<string, SheetChartAsset[]>;
	imagesBySheetName: Map<string, SheetImageAsset[]>;
	cellStyles: CellStyleMeta[];
	styleIndicesBySheetName: Map<string, Map<string, number>>;
	theme: OfficeThemeColors;
	sanitizationReport: SanitizationReport;
}
interface RawHyperlinkShape {
	Target?: string;
	Tooltip?: string;
	tooltip?: string;
}
interface RawCellStyleShape {
	fgColor?: { rgb?: string };
	bgColor?: { rgb?: string };
	patternType?: string;
	fill?: { fgColor?: { rgb?: string }; bgColor?: { rgb?: string }; patternType?: string };
	font?: { bold?: boolean; italic?: boolean; color?: { rgb?: string } };
	alignment?: { horizontal?: string };
}
interface WorksheetWithExtras extends XLSX.WorkSheet { "!freeze"?: { xSplit?: number; ySplit?: number } }

const IMAGE_MIME_MAP: Record<string, string> = { jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", webp: "image/webp", bmp: "image/bmp" };

function parseFreezePaneFromXmlHeader(sheetBytes: Uint8Array): { frozenRows: number; frozenCols: number } {
	const snippet = utf8Decoder.decode(sheetBytes.subarray(0, Math.min(sheetBytes.byteLength, 8192)));
	const attrs = /<(?:\w+:)?pane\b([^>]*)\/?>/i.exec(snippet)?.[1];
	if (!attrs) return { frozenRows: 0, frozenCols: 0 };
	const state = (/\bstate\s*=\s*["']([^"']+)["']/i.exec(attrs)?.[1] ?? "").toLowerCase();
	if (state && state !== "frozen" && state !== "frozensplit") return { frozenRows: 0, frozenCols: 0 };
	const parseSplit = (name: string) => Math.max(0, Math.floor(Number.parseFloat(new RegExp(`\\b${name}\\s*=\\s*["'](\\d+(?:\\.\\d+)?)["']`, "i").exec(attrs)?.[1] ?? "0") || 0));
	return { frozenCols: parseSplit("xSplit"), frozenRows: parseSplit("ySplit") };
}

function normalizeMediaForExcel(path: string, rawBytes: Uint8Array, report: SanitizationReport) {
	const ext = path.split(".").pop()?.toLowerCase() ?? "";
	if (ext === "svg") {
		const s = sanitizeSvgWithReport(utf8Decoder.decode(rawBytes));
		report.svgsSanitized += 1;
		report.externalTrackingBlocked += s.externalRefsBlocked;
		return { bytes: utf8Encoder.encode(s.svg), mimeType: "image/svg+xml" };
	}
	return transcodeOfficeImage(rawBytes, ext, IMAGE_MIME_MAP[ext] ?? "image/png");
}

function inspectOoxmlSpreadsheetExtras(zipBytes: Uint8Array, extension: OfficeExtension): OoxmlSheetExtras {
	const report = createEmptySanitizationReport();
	const freezeBySheetName = new Map<string, { frozenRows: number; frozenCols: number }>();
	const chartsBySheetName = new Map<string, SheetChartAsset[]>();
	const imagesBySheetName = new Map<string, SheetImageAsset[]>();
	const styleIndicesBySheetName = new Map<string, Map<string, number>>();
	if (isMacroEnabledExtension(extension)) report.macrosStripped = true;

	let unzipped: Record<string, Uint8Array>;
	try { unzipped = unzipSync(zipBytes); }
	catch { return { freezeBySheetName, chartsBySheetName, imagesBySheetName, cellStyles: [], styleIndicesBySheetName, theme: DEFAULT_OFFICE_THEME_COLORS, sanitizationReport: report }; }

	const { files, lowerToPath } = indexZipEntries(unzipped);
	for (const [path, bytes] of files) {
		if (isVbaExecutablePath(path)) report.macrosStripped = true;
		else if (isActiveXPath(path)) report.activeXStripped = true;
		if (path.toLowerCase().endsWith(".rels")) {
			const res = sanitizeRelationshipsXml(utf8Decoder.decode(bytes), path);
			if (res.macrosStripped) report.macrosStripped = true;
			if (res.activeXStripped) report.activeXStripped = true;
			report.externalTrackingBlocked += res.externalTrackingBlocked;
		}
	}

	const getText = (p: string): string | null => getZipText(files, lowerToPath, p);
	const themeXml = getText("xl/theme/theme1.xml");
	const theme = themeXml ? parseThemeColors(themeXml) : DEFAULT_OFFICE_THEME_COLORS;
	const wbRelsPath = "xl/_rels/workbook.xml.rels";
	const wbRels = parseRelsMap(getText(wbRelsPath), wbRelsPath, true);
	let stylesPath = "xl/styles.xml";
	for (const rel of wbRels.values()) {
		if (rel.type.toLowerCase().endsWith("/styles")) {
			stylesPath = rel.resolvedPath;
			break;
		}
	}
	const cellStyles = parseOoxmlStylesXml(getText(stylesPath), theme);
	const sheetEntries: Array<{ name: string; path: string }> = [];
	const wbDoc = parseXmlDoc(getText("xl/workbook.xml") ?? "");
	if (wbDoc) {
		for (const el of Array.from(wbDoc.getElementsByTagName("*"))) {
			if (getLocalName(el) !== "sheet") continue;
			const name = el.getAttribute("name") ?? "";
			const rel = wbRels.get(getAttrByLocalName(el, "id") ?? "");
			if (name && rel) sheetEntries.push({ name, path: rel.resolvedPath });
		}
	}

	const assignedCharts = new Set<string>();
	const assignedMedia = new Set<string>();
	const pushChart = (list: SheetChartAsset[], path: string) => {
		const lower = path.toLowerCase();
		const chartXml = !assignedCharts.has(lower) ? getText(path) : null;
		if (!chartXml) return;
		assignedCharts.add(lower);
		list.push({ id: `chart-${list.length + 1}`, title: parseOoxmlChart(chartXml, theme)?.title || `Chart ${list.length + 1}`, chartXml });
	};
	const pushMedia = (list: SheetImageAsset[], path: string) => {
		const lower = path.toLowerCase();
		if (assignedMedia.has(lower)) return;
		const actual = lowerToPath.get(lower);
		const mediaBytes = actual ? files.get(actual) : undefined;
		if (!actual || !mediaBytes) return;
		assignedMedia.add(lower);
		list.push({ id: `img-${list.length + 1}`, name: actual.split("/").pop() ?? `image-${list.length + 1}`, ...normalizeMediaForExcel(actual, mediaBytes, report) });
	};

	for (const entry of sheetEntries) {
		const actualSheet = lowerToPath.get(entry.path.toLowerCase());
		if (!actualSheet) continue;
		const sheetBytes = files.get(actualSheet);
		if (sheetBytes) {
			freezeBySheetName.set(entry.name, parseFreezePaneFromXmlHeader(sheetBytes));
			const styleIndices = scanWorksheetStyleIndices(sheetBytes, cellStyles);
			if (styleIndices.size > 0) styleIndicesBySheetName.set(entry.name, styleIndices);
		}
		const sheetRelsPath = getCompanionRelsPath(actualSheet);
		const sheetCharts: SheetChartAsset[] = [];
		const sheetImages: SheetImageAsset[] = [];
		for (const rel of parseRelsMap(getText(sheetRelsPath), sheetRelsPath, true).values()) {
			const relType = rel.type.toLowerCase();
			if (relType.includes("drawing")) {
				const dRelsPath = getCompanionRelsPath(rel.resolvedPath);
				for (const dRel of parseRelsMap(getText(dRelsPath), dRelsPath, true).values()) {
					if (dRel.type.toLowerCase().includes("chart") || /xl\/charts\/chart/i.test(dRel.resolvedPath)) pushChart(sheetCharts, dRel.resolvedPath);
					else if (dRel.type.toLowerCase().includes("image") || /xl\/media\//i.test(dRel.resolvedPath)) pushMedia(sheetImages, dRel.resolvedPath);
				}
			} else if (relType.includes("chart")) pushChart(sheetCharts, rel.resolvedPath);
		}
		if (sheetCharts.length > 0) chartsBySheetName.set(entry.name, sheetCharts);
		if (sheetImages.length > 0) imagesBySheetName.set(entry.name, sheetImages);
	}

	const firstSheet = sheetEntries[0]?.name;
	if (firstSheet) {
		const charts = chartsBySheetName.get(firstSheet) ?? [];
		const images = imagesBySheetName.get(firstSheet) ?? [];
		for (const path of files.keys()) {
			if (/^xl\/charts\/chart(?:ex)?\d*\.xml$/i.test(path)) pushChart(charts, path);
			else if (/^xl\/media\/[^/]+$/i.test(path)) pushMedia(images, path);
		}
		if (charts.length > 0) chartsBySheetName.set(firstSheet, charts);
		if (images.length > 0) imagesBySheetName.set(firstSheet, images);
	}
	return { freezeBySheetName, chartsBySheetName, imagesBySheetName, cellStyles, styleIndicesBySheetName, theme, sanitizationReport: report };
}

function hasAsciiControlChar(value: string): boolean {
	for (let i = 0; i < value.length; i += 1) {
		const code = value.charCodeAt(i);
		if (code <= 0x1f || code === 0x7f) return true;
	}
	return false;
}

const SAFE_EXTERNAL_SCHEME_RE = /^(?:https?:\/\/|mailto:)/i;

function parseSafeHyperlink(raw: RawHyperlinkShape | undefined): CellHyperlink | undefined {
	if (!raw || typeof raw.Target !== "string") return undefined;
	const target = raw.Target.trim();
	if (!target || hasAsciiControlChar(target)) return undefined;
	const rawTooltip = typeof raw.Tooltip === "string" ? raw.Tooltip : typeof raw.tooltip === "string" ? raw.tooltip : "";
	const tooltip = rawTooltip.trim() || undefined;

	if (target.startsWith("#")) {
		const body = target.slice(1).trim();
		if (!body) return undefined;
		return tooltip ? { target, tooltip, internal: true } : { target, internal: true };
	}

	if (!SAFE_EXTERNAL_SCHEME_RE.test(target)) return undefined;
	try {
		const proto = new URL(target).protocol.toLowerCase();
		if (proto !== "http:" && proto !== "https:" && proto !== "mailto:") return undefined;
	} catch {
		return undefined;
	}
	return tooltip ? { target, tooltip, internal: false } : { target, internal: false };
}

function normalizeArgbToCssHex(rgb: string | undefined): string | undefined {
	if (!rgb) return undefined;
	const c = rgb.replace(/^#/, "").trim();
	return /^[0-9a-fA-F]{6}$/.test(c) ? `#${c.toLowerCase()}` : /^[0-9a-fA-F]{8}$/.test(c) ? `#${c.slice(2).toLowerCase()}` : undefined;
}

function extractXlsxFallbackStyle(cell: XLSX.CellObject): CellStyleMeta | undefined {
	const raw = cell.s as RawCellStyleShape | undefined;
	if (!raw || typeof raw !== "object") return undefined;
	const fill = raw.fill ?? raw;
	const pattern = fill.patternType?.toLowerCase();
	const bgColor = pattern && pattern !== "none" ? normalizeArgbToCssHex(fill.fgColor?.rgb ?? fill.bgColor?.rgb) : undefined;
	const textColor = normalizeArgbToCssHex(raw.font?.color?.rgb);
	const bold = Boolean(raw.font?.bold);
	const italic = Boolean(raw.font?.italic);
	const h = raw.alignment?.horizontal?.toLowerCase();
	const align = h === "center" || h === "right" || h === "left" ? h : undefined;
	if (!bgColor && !textColor && !bold && !italic && !align) return undefined;
	return { bgColor, textColor, bold, italic, align };
}

function mergeCellStyles(
	ooxmlStyle: CellStyleMeta | undefined,
	xlsxStyle: CellStyleMeta | undefined,
	cellType: XLSX.ExcelDataType
): CellStyleMeta | undefined {
	const bold = ooxmlStyle?.bold || xlsxStyle?.bold || undefined;
	const italic = ooxmlStyle?.italic || xlsxStyle?.italic || undefined;
	const underline = ooxmlStyle?.underline || undefined;
	const strike = ooxmlStyle?.strike || undefined;
	const textColor = ooxmlStyle?.textColor ?? xlsxStyle?.textColor;
	const bgColor = ooxmlStyle?.bgColor ?? xlsxStyle?.bgColor;
	const align =
		ooxmlStyle?.align ??
		xlsxStyle?.align ??
		(cellType === "n" ? "right" : cellType === "b" ? "center" : undefined);
	const valign = ooxmlStyle?.valign;
	const wrapText = ooxmlStyle?.wrapText || undefined;
	const borders = ooxmlStyle?.borders;

	if (!bold && !italic && !underline && !strike && !textColor && !bgColor && !align && !valign && !wrapText && !borders) {
		return undefined;
	}
	const out: CellStyleMeta = {};
	if (bold) out.bold = true;
	if (italic) out.italic = true;
	if (underline) out.underline = true;
	if (strike) out.strike = true;
	if (textColor) out.textColor = textColor;
	if (bgColor) out.bgColor = bgColor;
	if (align) out.align = align;
	if (valign) out.valign = valign;
	if (wrapText) out.wrapText = true;
	if (borders) out.borders = borders;
	return out;
}

function convertXlsxCell(cell: XLSX.CellObject | undefined, ooxmlStyle?: CellStyleMeta): SheetCellData | undefined {
	if (!cell) {
		if (ooxmlStyle && (ooxmlStyle.bgColor || ooxmlStyle.borders)) {
			return { text: "", type: "z", style: ooxmlStyle };
		}
		return undefined;
	}
	const type = cell.t ?? "z";
	const hyperlink = parseSafeHyperlink(cell.l);
	const style = mergeCellStyles(ooxmlStyle, extractXlsxFallbackStyle(cell), type);
	if (type === "z" && !cell.f && cell.v === undefined) {
		if (hyperlink || (style && (style.bgColor || style.borders))) {
			return { text: "", type: "z", style, hyperlink };
		}
		return undefined;
	}
	const text = typeof cell.w === "string" ? cell.w : cell.v === undefined || cell.v === null ? "" : cell.v instanceof Date ? cell.v.toISOString().slice(0, 10) : String(cell.v);
	return {
		raw: cell.v,
		text,
		type,
		formula: cell.f ? (cell.f.startsWith("=") ? cell.f : `=${cell.f}`) : undefined,
		numFmt: cell.z !== undefined ? String(cell.z) : undefined,
		style,
		hyperlink,
	};
}

function convertWorksheetToModel(sheetName: string, ws: WorksheetWithExtras, extras: OoxmlSheetExtras | null): ParsedSheetModel {
	let rowCount = 0;
	let colCount = 0;
	const denseData = Array.isArray(ws["!data"]) ? ws["!data"] : null;
	if (ws["!ref"]) {
		const range = XLSX.utils.decode_range(ws["!ref"]);
		rowCount = Math.max(0, range.e.r + 1);
		colCount = Math.max(0, range.e.c + 1);
	} else if (denseData) {
		rowCount = denseData.length;
		for (let r = 0; r < rowCount; r += 1) { const row = denseData[r]; if (row && row.length > colCount) colCount = row.length; }
	}

	const colsInfo = ws["!cols"] ?? [];
	const colWidths = new Float64Array(colCount);
	for (let c = 0; c < colCount; c += 1) {
		const info = colsInfo[c];
		colWidths[c] = info?.hidden ? 0
			: typeof info?.wpx === "number" && info.wpx > 0 ? clamp(info.wpx, 36, 480)
				: typeof info?.wch === "number" && info.wch > 0 ? clamp(Math.round(info.wch * 8 + 16), 48, 480)
					: typeof info?.width === "number" && info.width > 0 ? clamp(Math.round(info.width * 7.5 + 14), 48, 480) : DEFAULT_COL_WIDTH_PX;
	}
	const rowsInfo = ws["!rows"] ?? [];
	const rowHeights = new Float64Array(rowCount);
	for (let r = 0; r < rowCount; r += 1) {
		const info = rowsInfo[r];
		rowHeights[r] = info?.hidden ? 0
			: typeof info?.hpx === "number" && info.hpx > 0 ? clamp(info.hpx, 18, 240)
				: typeof info?.hpt === "number" && info.hpt > 0 ? clamp(Math.round(info.hpt * 1.333), 18, 240) : DEFAULT_ROW_HEIGHT_PX;
	}

	const xmlFreeze = extras?.freezeBySheetName.get(sheetName);
	const wsFreeze = ws["!freeze"];
	const frozenRows = xmlFreeze?.frozenRows ?? (typeof wsFreeze?.ySplit === "number" ? Math.max(0, wsFreeze.ySplit) : 0);
	const frozenCols = xmlFreeze?.frozenCols ?? (typeof wsFreeze?.xSplit === "number" ? Math.max(0, wsFreeze.xSplit) : 0);

	const sheetStyleIndices = extras?.styleIndicesBySheetName.get(sheetName);
	const ooxmlStyles = extras?.cellStyles;
	const defaultStyle = ooxmlStyles && hasNonEmptyCellStyle(ooxmlStyles[0]) ? ooxmlStyles[0] : undefined;
	const cellCache = new Map<number, SheetCellData | undefined>();
	const stride = Math.max(1, colCount);
	const getCell = (r: number, c: number): SheetCellData | undefined => {
		if (r < 0 || c < 0 || r >= rowCount || c >= colCount) return undefined;
		const key = r * stride + c;
		if (cellCache.has(key)) return cellCache.get(key);
		const rawCell = denseData ? denseData[r]?.[c] : (ws[XLSX.utils.encode_cell({ r, c })] as XLSX.CellObject | undefined);
		let ooxmlStyle: CellStyleMeta | undefined;
		if (ooxmlStyles && ooxmlStyles.length > 0) {
			const styleIdx = sheetStyleIndices && sheetStyleIndices.size > 0
				? sheetStyleIndices.get(formatCellAddress(r, c))
				: undefined;
			if (styleIdx !== undefined) ooxmlStyle = ooxmlStyles[styleIdx];
			else if (rawCell && defaultStyle) ooxmlStyle = defaultStyle;
		}
		const converted = convertXlsxCell(rawCell, ooxmlStyle);
		if (cellCache.size > 20_000) cellCache.clear();
		cellCache.set(key, converted);
		return converted;
	};

	return {
		name: sheetName, rowCount, colCount,
		frozenRows: Math.min(frozenRows, rowCount), frozenCols: Math.min(frozenCols, colCount),
		merges: (ws["!merges"] ?? []).map((m): CellRange => ({ s: { r: m.s.r, c: m.s.c }, e: { r: m.e.r, c: m.e.c } })),
		colWidths, rowHeights, colOffsets: buildCumulativeOffsets(colWidths), rowOffsets: buildCumulativeOffsets(rowHeights),
		charts: extras?.chartsBySheetName.get(sheetName) ?? [], images: extras?.imagesBySheetName.get(sheetName) ?? [], getCell,
	};
}

export const decryptExcelBytesIfNeeded = (rawBytes: Uint8Array, options: ExcelLoadOptions): Promise<Uint8Array> =>
	decryptOfficeBytesIfNeeded(rawBytes, options);

export async function loadExcelWorkbook(input: ArrayBuffer | Uint8Array, options: ExcelLoadOptions): Promise<ParsedWorkbookModel> {
	const rawBytes = toUint8Array(input);
	const ext = options.extension.toLowerCase();
	if (ext === "csv" || ext === "tsv") {
		const { sheet, encoding } = parseDelimitedSheet(rawBytes, ext === "tsv" ? "\t" : ",", options.fileName.replace(/\.[^.]+$/, "") || "Sheet1");
		return { sheets: [sheet], theme: DEFAULT_OFFICE_THEME_COLORS, sanitizationReport: createEmptySanitizationReport(), detectedEncoding: encoding };
	}
	if (ext === "ods") {
		return loadOdsWorkbook(rawBytes);
	}

	const workingBytes = await decryptExcelBytesIfNeeded(rawBytes, options);
	const ooxmlExtras = isZipContainer(workingBytes) ? inspectOoxmlSpreadsheetExtras(workingBytes, options.extension) : null;
	let workbook: XLSX.WorkBook;
	try {
		workbook = XLSX.read(workingBytes, { type: "array", cellStyles: true, cellFormula: true, cellNF: true, cellDates: true, dense: true, bookVBA: true });
	} catch (error) {
		if (error instanceof Error && /password|encrypt/i.test(error.message)) {
			throw new PasswordRequiredError(options.extension, options.password ? "incorrect" : "missing", error.message);
		}
		throw new CorruptedDocumentError("Failed to parse spreadsheet workbook.", options.extension, error);
	}

	const report = ooxmlExtras?.sanitizationReport ?? createEmptySanitizationReport();
	if (isMacroEnabledExtension(options.extension) || workbook.vbaraw) report.macrosStripped = true;
	const sheets = workbook.SheetNames.flatMap((name) => {
		const ws: WorksheetWithExtras | undefined = workbook.Sheets[name];
		return ws ? [convertWorksheetToModel(name, ws, ooxmlExtras)] : [];
	});
	return { sheets, theme: ooxmlExtras?.theme ?? DEFAULT_OFFICE_THEME_COLORS, sanitizationReport: report };
}
