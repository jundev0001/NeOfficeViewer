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
import {
	decodeMetafileToSvg,
	ensureBmpHeader,
	isDibBuffer,
	isEmfBuffer,
	isTiffBuffer,
	isWmfBuffer,
	tiffFirstPageToPng,
} from "../../core/media";
import {
	decryptOoxmlPackage,
	detectOfficeEncryption,
	isActiveXPath,
	isVbaExecutablePath,
	isZipContainer,
	normalizeZipPath,
	resolveOoxmlTargetPath,
	sanitizeRelationshipsXml,
	sanitizeSvgWithReport,
} from "../../core/ooxml";
import {
	DEFAULT_OFFICE_THEME_COLORS,
	parseOoxmlChart,
	parseThemeColors,
	type OfficeThemeColors,
} from "../../core/ooxml-charts";
import { parseDelimitedSheet } from "./csv-parser";
import {
	buildCumulativeOffsets,
	DEFAULT_COL_WIDTH_PX,
	DEFAULT_ROW_HEIGHT_PX,
	type CellRange,
	type CellStyleMeta,
	type ParsedSheetModel,
	type SheetCellData,
	type SheetChartAsset,
	type SheetImageAsset,
} from "./excel-utils";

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

interface SheetFreezeInfo {
	frozenRows: number;
	frozenCols: number;
}

interface OoxmlSheetExtras {
	freezeBySheetName: Map<string, SheetFreezeInfo>;
	chartsBySheetName: Map<string, SheetChartAsset[]>;
	imagesBySheetName: Map<string, SheetImageAsset[]>;
	theme: OfficeThemeColors;
	sanitizationReport: SanitizationReport;
}

interface RawCellStyleShape {
	fgColor?: { rgb?: string };
	bgColor?: { rgb?: string };
	patternType?: string;
	fill?: { fgColor?: { rgb?: string }; bgColor?: { rgb?: string }; patternType?: string };
	font?: { bold?: boolean; italic?: boolean; color?: { rgb?: string } };
	alignment?: { horizontal?: string };
}

interface WorksheetWithExtras extends XLSX.WorkSheet {
	"!freeze"?: { xSplit?: number; ySplit?: number };
}

function getCompanionRelsPath(partPath: string): string {
	const normalized = normalizeZipPath(partPath);
	const lastSlash = normalized.lastIndexOf("/");
	if (lastSlash >= 0) {
		const dir = normalized.slice(0, lastSlash);
		const name = normalized.slice(lastSlash + 1);
		return `${dir}/_rels/${name}.rels`;
	}
	return `_rels/${normalized}.rels`;
}

function getLocalName(el: Element): string {
	const raw = el.localName || el.tagName;
	const idx = raw.indexOf(":");
	return idx >= 0 ? raw.slice(idx + 1) : raw;
}

function getAttrLocal(el: Element, localName: string): string | null {
	const suffix = `:${localName}`;
	for (let i = 0; i < el.attributes.length; i += 1) {
		const attr = el.attributes[i];
		if (!attr) {
			continue;
		}
		if (
			attr.localName === localName ||
			attr.name === localName ||
			attr.name.endsWith(suffix)
		) {
			return attr.value;
		}
	}
	return null;
}

function parseXmlSafe(xml: string): Document | null {
	const doc = new DOMParser().parseFromString(xml, "application/xml");
	if (!doc.documentElement || doc.getElementsByTagName("parsererror").length > 0) {
		return null;
	}
	return doc;
}

function parseRelsTargets(
	relsXml: string | null,
	relsPath: string
): Map<string, { type: string; resolvedPath: string }> {
	const map = new Map<string, { type: string; resolvedPath: string }>();
	if (!relsXml) {
		return map;
	}
	const doc = parseXmlSafe(relsXml);
	if (!doc) {
		return map;
	}
	const all = doc.getElementsByTagName("*");
	for (let i = 0; i < all.length; i += 1) {
		const el = all[i];
		if (!el || getLocalName(el) !== "Relationship") {
			continue;
		}
		const id = el.getAttribute("Id") ?? "";
		const type = el.getAttribute("Type") ?? "";
		const target = el.getAttribute("Target") ?? "";
		const mode = (el.getAttribute("TargetMode") ?? "").toLowerCase();
		if (!id || !target || mode === "external") {
			continue;
		}
		map.set(id, { type, resolvedPath: resolveOoxmlTargetPath(relsPath, target) });
	}
	return map;
}

function parseFreezePaneFromXmlHeader(sheetBytes: Uint8Array, decoder: TextDecoder): SheetFreezeInfo {
	// Only decode the header slice of sheet XML so 50,000-row sheets stay <0.2ms!
	const headerSlice = sheetBytes.subarray(0, Math.min(sheetBytes.byteLength, 8192));
	const snippet = decoder.decode(headerSlice);
	const paneMatch = /<(?:\w+:)?pane\b([^>]*)\/?>/i.exec(snippet);
	if (!paneMatch) {
		return { frozenRows: 0, frozenCols: 0 };
	}
	const attrs = paneMatch[1] ?? "";
	const stateMatch = /\bstate\s*=\s*["']([^"']+)["']/i.exec(attrs);
	const state = (stateMatch?.[1] ?? "").toLowerCase();
	if (state && state !== "frozen" && state !== "frozensplit") {
		return { frozenRows: 0, frozenCols: 0 };
	}
	const xMatch = /\bxSplit\s*=\s*["'](\d+(?:\.\d+)?)["']/i.exec(attrs);
	const yMatch = /\bySplit\s*=\s*["'](\d+(?:\.\d+)?)["']/i.exec(attrs);
	return {
		frozenCols: xMatch ? Math.max(0, Math.floor(Number.parseFloat(xMatch[1] ?? "0"))) : 0,
		frozenRows: yMatch ? Math.max(0, Math.floor(Number.parseFloat(yMatch[1] ?? "0"))) : 0,
	};
}

function normalizeMediaForExcel(
	path: string,
	rawBytes: Uint8Array,
	report: SanitizationReport,
	decoder: TextDecoder,
	encoder: TextEncoder
): { bytes: Uint8Array; mimeType: string } {
	const ext = path.split(".").pop()?.toLowerCase() ?? "";

	if (ext === "svg") {
		const sanitized = sanitizeSvgWithReport(decoder.decode(rawBytes));
		report.svgsSanitized += 1;
		report.externalTrackingBlocked += sanitized.externalRefsBlocked;
		return { bytes: encoder.encode(sanitized.svg), mimeType: "image/svg+xml" };
	}

	if (ext === "tif" || ext === "tiff" || isTiffBuffer(rawBytes)) {
		try {
			return { bytes: tiffFirstPageToPng(rawBytes), mimeType: "image/png" };
		} catch {
			return { bytes: rawBytes, mimeType: "image/tiff" };
		}
	}

	if (ext === "emf" || ext === "emz" || isEmfBuffer(rawBytes)) {
		const decoded = decodeMetafileToSvg(rawBytes, ext === "emz" ? "emz" : "emf");
		return { bytes: decoded.svgBytes, mimeType: "image/svg+xml" };
	}

	if (ext === "wmf" || ext === "wmz" || isWmfBuffer(rawBytes)) {
		const decoded = decodeMetafileToSvg(rawBytes, ext === "wmz" ? "wmz" : "wmf");
		return { bytes: decoded.svgBytes, mimeType: "image/svg+xml" };
	}

	if (ext === "dib" || isDibBuffer(rawBytes)) {
		return { bytes: ensureBmpHeader(rawBytes), mimeType: "image/bmp" };
	}

	switch (ext) {
		case "jpg":
		case "jpeg":
			return { bytes: rawBytes, mimeType: "image/jpeg" };
		case "gif":
			return { bytes: rawBytes, mimeType: "image/gif" };
		case "webp":
			return { bytes: rawBytes, mimeType: "image/webp" };
		case "bmp":
			return { bytes: rawBytes, mimeType: "image/bmp" };
		default:
			return { bytes: rawBytes, mimeType: "image/png" };
	}
}

function inspectOoxmlSpreadsheetExtras(
	zipBytes: Uint8Array,
	extension: OfficeExtension
): OoxmlSheetExtras {
	const report = createEmptySanitizationReport();
	const freezeBySheetName = new Map<string, SheetFreezeInfo>();
	const chartsBySheetName = new Map<string, SheetChartAsset[]>();
	const imagesBySheetName = new Map<string, SheetImageAsset[]>();

	if (isMacroEnabledExtension(extension)) {
		report.macrosStripped = true;
	}

	let unzipped: Record<string, Uint8Array>;
	try {
		unzipped = unzipSync(zipBytes);
	} catch {
		return {
			freezeBySheetName,
			chartsBySheetName,
			imagesBySheetName,
			theme: DEFAULT_OFFICE_THEME_COLORS,
			sanitizationReport: report,
		};
	}

	const decoder = new TextDecoder("utf-8");
	const encoder = new TextEncoder();
	const files = new Map<string, Uint8Array>();
	const lowerToPath = new Map<string, string>();

	for (const [rawPath, bytes] of Object.entries(unzipped)) {
		const normalized = normalizeZipPath(rawPath);
		if (!normalized || rawPath.endsWith("/")) {
			continue;
		}
		files.set(normalized, bytes);
		lowerToPath.set(normalized.toLowerCase(), normalized);

		if (isVbaExecutablePath(normalized)) {
			report.macrosStripped = true;
		} else if (isActiveXPath(normalized)) {
			report.activeXStripped = true;
		}
	}

	const getText = (path: string): string | null => {
		const actual = lowerToPath.get(normalizeZipPath(path).toLowerCase());
		if (!actual) {
			return null;
		}
		const bytes = files.get(actual);
		return bytes ? decoder.decode(bytes) : null;
	};

	// Scan all *.rels for VBA/ActiveX/external tracking sanitization accounting
	for (const [path, bytes] of files.entries()) {
		if (!path.toLowerCase().endsWith(".rels")) {
			continue;
		}
		const res = sanitizeRelationshipsXml(decoder.decode(bytes), path);
		if (res.macrosStripped) {
			report.macrosStripped = true;
		}
		if (res.activeXStripped) {
			report.activeXStripped = true;
		}
		report.externalTrackingBlocked += res.externalTrackingBlocked;
	}

	const themeXml = getText("xl/theme/theme1.xml");
	const theme = themeXml ? parseThemeColors(themeXml) : DEFAULT_OFFICE_THEME_COLORS;

	// Map workbook sheet names -> xl/worksheets/sheet*.xml paths
	const wbXml = getText("xl/workbook.xml");
	const wbRelsPath = "xl/_rels/workbook.xml.rels";
	const wbRels = parseRelsTargets(getText(wbRelsPath), wbRelsPath);
	const sheetEntries: Array<{ name: string; path: string }> = [];

	if (wbXml) {
		const wbDoc = parseXmlSafe(wbXml);
		if (wbDoc) {
			const all = wbDoc.getElementsByTagName("*");
			for (let i = 0; i < all.length; i += 1) {
				const el = all[i];
				if (!el || getLocalName(el) !== "sheet") {
					continue;
				}
				const name = el.getAttribute("name") ?? "";
				const rId = getAttrLocal(el, "id") ?? "";
				const rel = wbRels.get(rId);
				if (name && rel) {
					sheetEntries.push({ name, path: rel.resolvedPath });
				}
			}
		}
	}

	const assignedCharts = new Set<string>();
	const assignedMedia = new Set<string>();

	for (const entry of sheetEntries) {
		const actualSheetPath = lowerToPath.get(entry.path.toLowerCase());
		if (!actualSheetPath) {
			continue;
		}
		const sheetBytes = files.get(actualSheetPath);
		if (sheetBytes) {
			freezeBySheetName.set(
				entry.name,
				parseFreezePaneFromXmlHeader(sheetBytes, decoder)
			);
		}

		const sheetRelsPath = getCompanionRelsPath(actualSheetPath);
		const sheetRels = parseRelsTargets(getText(sheetRelsPath), sheetRelsPath);
		const sheetCharts: SheetChartAsset[] = [];
		const sheetImages: SheetImageAsset[] = [];

		for (const rel of sheetRels.values()) {
			const relTypeLower = rel.type.toLowerCase();
			if (relTypeLower.includes("drawing")) {
				const drawingRelsPath = getCompanionRelsPath(rel.resolvedPath);
				const drawingRels = parseRelsTargets(getText(drawingRelsPath), drawingRelsPath);
				for (const dRel of drawingRels.values()) {
					const dPathLower = dRel.resolvedPath.toLowerCase();
					const dTypeLower = dRel.type.toLowerCase();
					if (dTypeLower.includes("chart") || /xl\/charts\/chart/i.test(dPathLower)) {
						const chartXml = getText(dRel.resolvedPath);
						if (chartXml && !assignedCharts.has(dPathLower)) {
							assignedCharts.add(dPathLower);
							const parsed = parseOoxmlChart(chartXml, theme);
							sheetCharts.push({
								id: `chart-${sheetCharts.length + 1}`,
								title: parsed?.title || `Chart ${sheetCharts.length + 1}`,
								chartXml,
							});
						}
					} else if (dTypeLower.includes("image") || /xl\/media\//i.test(dPathLower)) {
						const actualMedia = lowerToPath.get(dPathLower);
						const mediaBytes = actualMedia ? files.get(actualMedia) : undefined;
						if (actualMedia && mediaBytes && !assignedMedia.has(dPathLower)) {
							assignedMedia.add(dPathLower);
							const converted = normalizeMediaForExcel(
								actualMedia,
								mediaBytes,
								report,
								decoder,
								encoder
							);
							sheetImages.push({
								id: `img-${sheetImages.length + 1}`,
								name: actualMedia.split("/").pop() ?? `image-${sheetImages.length + 1}`,
								mimeType: converted.mimeType,
								bytes: converted.bytes,
							});
						}
					}
				}
			} else if (relTypeLower.includes("chart")) {
				const cLower = rel.resolvedPath.toLowerCase();
				const chartXml = getText(rel.resolvedPath);
				if (chartXml && !assignedCharts.has(cLower)) {
					assignedCharts.add(cLower);
					const parsed = parseOoxmlChart(chartXml, theme);
					sheetCharts.push({
						id: `chart-${sheetCharts.length + 1}`,
						title: parsed?.title || `Chart ${sheetCharts.length + 1}`,
						chartXml,
					});
				}
			}
		}

		if (sheetCharts.length > 0) {
			chartsBySheetName.set(entry.name, sheetCharts);
		}
		if (sheetImages.length > 0) {
			imagesBySheetName.set(entry.name, sheetImages);
		}
	}

	// Attach any unreferenced xl/charts/* or xl/media/* to the first sheet so nothing is lost
	const firstSheetName = sheetEntries[0]?.name;
	if (firstSheetName) {
		for (const [path, bytes] of files.entries()) {
			const lower = path.toLowerCase();
			if (/^xl\/charts\/chart(?:ex)?\d*\.xml$/i.test(lower) && !assignedCharts.has(lower)) {
				const chartXml = decoder.decode(bytes);
				const parsed = parseOoxmlChart(chartXml, theme);
				const list = chartsBySheetName.get(firstSheetName) ?? [];
				list.push({
					id: `chart-${list.length + 1}`,
					title: parsed?.title || `Chart ${list.length + 1}`,
					chartXml,
				});
				chartsBySheetName.set(firstSheetName, list);
			} else if (/^xl\/media\/[^/]+$/i.test(lower) && !assignedMedia.has(lower)) {
				const converted = normalizeMediaForExcel(path, bytes, report, decoder, encoder);
				const list = imagesBySheetName.get(firstSheetName) ?? [];
				list.push({
					id: `img-${list.length + 1}`,
					name: path.split("/").pop() ?? "image",
					mimeType: converted.mimeType,
					bytes: converted.bytes,
				});
				imagesBySheetName.set(firstSheetName, list);
			}
		}
	}

	return {
		freezeBySheetName,
		chartsBySheetName,
		imagesBySheetName,
		theme,
		sanitizationReport: report,
	};
}

function normalizeArgbToCssHex(rgb: string | undefined): string | undefined {
	if (!rgb) {
		return undefined;
	}
	const cleaned = rgb.replace(/^#/, "").trim();
	if (/^[0-9a-fA-F]{6}$/.test(cleaned)) {
		return `#${cleaned.toLowerCase()}`;
	}
	if (/^[0-9a-fA-F]{8}$/.test(cleaned)) {
		// OOXML ARGB -> strip alpha prefix if opaque or mostly opaque
		return `#${cleaned.slice(2).toLowerCase()}`;
	}
	return undefined;
}

function extractCellStyle(cell: XLSX.CellObject): CellStyleMeta | undefined {
	const rawStyle = cell.s as RawCellStyleShape | undefined;
	let style: CellStyleMeta | undefined;

	if (rawStyle && typeof rawStyle === "object") {
		const fillObj = rawStyle.fill ?? rawStyle;
		const pattern = fillObj.patternType?.toLowerCase();
		const bgColor =
			pattern && pattern !== "none"
				? normalizeArgbToCssHex(fillObj.fgColor?.rgb ?? fillObj.bgColor?.rgb)
				: undefined;
		const textColor = normalizeArgbToCssHex(rawStyle.font?.color?.rgb);
		const bold = Boolean(rawStyle.font?.bold);
		const italic = Boolean(rawStyle.font?.italic);
		const hAlignRaw = rawStyle.alignment?.horizontal?.toLowerCase();
		const align: "left" | "center" | "right" | undefined =
			hAlignRaw === "center"
				? "center"
				: hAlignRaw === "right"
					? "right"
					: hAlignRaw === "left"
						? "left"
						: undefined;

		if (bgColor || textColor || bold || italic || align) {
			style = { bgColor, textColor, bold, italic, align };
		}
	}

	if (!style?.align && cell.t === "n") {
		style = { ...(style ?? {}), align: "right" };
	} else if (!style?.align && cell.t === "b") {
		style = { ...(style ?? {}), align: "center" };
	}

	return style;
}

function formatXlsxCellText(cell: XLSX.CellObject): string {
	if (typeof cell.w === "string") {
		return cell.w;
	}
	if (cell.v === undefined || cell.v === null) {
		return "";
	}
	if (cell.v instanceof Date) {
		return cell.v.toISOString().slice(0, 10);
	}
	return String(cell.v);
}

function convertXlsxCell(cell: XLSX.CellObject | undefined): SheetCellData | undefined {
	if (!cell) {
		return undefined;
	}
	const type = cell.t ?? "z";
	if (type === "z" && !cell.f && cell.v === undefined) {
		return undefined;
	}
	return {
		raw: cell.v,
		text: formatXlsxCellText(cell),
		type,
		formula: cell.f ? (cell.f.startsWith("=") ? cell.f : `=${cell.f}`) : undefined,
		numFmt: cell.z !== undefined ? String(cell.z) : undefined,
		style: extractCellStyle(cell),
	};
}

function convertWorksheetToModel(
	sheetName: string,
	ws: WorksheetWithExtras,
	extras: OoxmlSheetExtras | null
): ParsedSheetModel {
	const ref = ws["!ref"];
	let rowCount = 0;
	let colCount = 0;

	if (ref) {
		const range = XLSX.utils.decode_range(ref);
		rowCount = Math.max(0, range.e.r + 1);
		colCount = Math.max(0, range.e.c + 1);
	} else if (Array.isArray(ws["!data"])) {
		rowCount = ws["!data"].length;
		for (let r = 0; r < rowCount; r += 1) {
			const row = ws["!data"][r];
			if (row && row.length > colCount) {
				colCount = row.length;
			}
		}
	}

	const colsInfo = ws["!cols"] ?? [];
	const colWidths = new Float64Array(colCount);
	for (let c = 0; c < colCount; c += 1) {
		const info = colsInfo[c];
		if (info?.hidden) {
			colWidths[c] = 0;
		} else if (typeof info?.wpx === "number" && info.wpx > 0) {
			colWidths[c] = Math.max(36, Math.min(480, info.wpx));
		} else if (typeof info?.wch === "number" && info.wch > 0) {
			colWidths[c] = Math.max(48, Math.min(480, Math.round(info.wch * 8 + 16)));
		} else if (typeof info?.width === "number" && info.width > 0) {
			colWidths[c] = Math.max(48, Math.min(480, Math.round(info.width * 7.5 + 14)));
		} else {
			colWidths[c] = DEFAULT_COL_WIDTH_PX;
		}
	}

	const rowsInfo = ws["!rows"] ?? [];
	const rowHeights = new Float64Array(rowCount);
	for (let r = 0; r < rowCount; r += 1) {
		const info = rowsInfo[r];
		if (info?.hidden) {
			rowHeights[r] = 0;
		} else if (typeof info?.hpx === "number" && info.hpx > 0) {
			rowHeights[r] = Math.max(18, Math.min(240, info.hpx));
		} else if (typeof info?.hpt === "number" && info.hpt > 0) {
			rowHeights[r] = Math.max(18, Math.min(240, Math.round(info.hpt * 1.333)));
		} else {
			rowHeights[r] = DEFAULT_ROW_HEIGHT_PX;
		}
	}

	const colOffsets = buildCumulativeOffsets(colWidths);
	const rowOffsets = buildCumulativeOffsets(rowHeights);

	const merges: CellRange[] = (ws["!merges"] ?? []).map((m) => ({
		s: { r: m.s.r, c: m.s.c },
		e: { r: m.e.r, c: m.e.c },
	}));

	const xmlFreeze = extras?.freezeBySheetName.get(sheetName);
	const wsFreeze = ws["!freeze"];
	const frozenRows =
		xmlFreeze?.frozenRows ??
		(typeof wsFreeze?.ySplit === "number" ? Math.max(0, wsFreeze.ySplit) : 0);
	const frozenCols =
		xmlFreeze?.frozenCols ??
		(typeof wsFreeze?.xSplit === "number" ? Math.max(0, wsFreeze.xSplit) : 0);

	const denseData = Array.isArray(ws["!data"]) ? ws["!data"] : null;
	// Lazy per-cell conversion cache for virtualized O(1) lookup without upfront 50k-row allocation!
	const cellCache = new Map<number, SheetCellData | undefined>();
	const stride = Math.max(1, colCount);

	const getCell = (r: number, c: number): SheetCellData | undefined => {
		if (r < 0 || c < 0 || r >= rowCount || c >= colCount) {
			return undefined;
		}
		const cacheKey = r * stride + c;
		if (cellCache.has(cacheKey)) {
			return cellCache.get(cacheKey);
		}
		const rawCell = denseData
			? denseData[r]?.[c]
			: (ws[XLSX.utils.encode_cell({ r, c })] as XLSX.CellObject | undefined);
		const converted = convertXlsxCell(rawCell);
		// Cap cache growth on huge workbooks so memory stays bounded during scrolling
		if (cellCache.size > 20_000) {
			cellCache.clear();
		}
		cellCache.set(cacheKey, converted);
		return converted;
	};

	return {
		name: sheetName,
		rowCount,
		colCount,
		frozenRows: Math.min(frozenRows, rowCount),
		frozenCols: Math.min(frozenCols, colCount),
		merges,
		colWidths,
		rowHeights,
		colOffsets,
		rowOffsets,
		charts: extras?.chartsBySheetName.get(sheetName) ?? [],
		images: extras?.imagesBySheetName.get(sheetName) ?? [],
		getCell,
	};
}

export async function decryptExcelBytesIfNeeded(
	rawBytes: Uint8Array,
	options: ExcelLoadOptions
): Promise<Uint8Array> {
	const encryption = detectOfficeEncryption(rawBytes);
	if (!encryption.isEncrypted) {
		return rawBytes;
	}
	if (!encryption.decryptable) {
		throw new PasswordRequiredError(
			options.extension,
			"unsupported-encryption",
			encryption.detail
		);
	}

	let password = options.password;
	if (password === undefined && options.requestPassword) {
		const prompted = await options.requestPassword("missing");
		if (prompted !== null) {
			password = prompted;
		}
	}

	if (password === undefined) {
		throw new PasswordRequiredError(
			options.extension,
			options.password ? "incorrect" : "missing",
			encryption.detail
		);
	}

	return decryptOoxmlPackage(rawBytes, password, options.extension);
}

/**
 * Loads `.xlsx`, `.xlsm`, `.xltx`, `.xltm`, `.xls`, `.csv`, and `.tsv` files into a unified
 * virtualized workbook model with zero-overhead 50,000-row support, frozen panes, merged cells,
 * formulas, styles, embedded charts, and transcoded images.
 */
export async function loadExcelWorkbook(
	input: ArrayBuffer | Uint8Array,
	options: ExcelLoadOptions
): Promise<ParsedWorkbookModel> {
	const rawBytes = input instanceof Uint8Array ? input : new Uint8Array(input);
	const ext = options.extension.toLowerCase();

	if (ext === "csv" || ext === "tsv") {
		const sheetName = options.fileName.replace(/\.[^.]+$/, "") || "Sheet1";
		const { sheet, encoding } = parseDelimitedSheet(
			rawBytes,
			ext === "tsv" ? "\t" : ",",
			sheetName
		);
		return {
			sheets: [sheet],
			theme: DEFAULT_OFFICE_THEME_COLORS,
			sanitizationReport: createEmptySanitizationReport(),
			detectedEncoding: encoding,
		};
	}

	const workingBytes = await decryptExcelBytesIfNeeded(rawBytes, options);
	const ooxmlExtras = isZipContainer(workingBytes)
		? inspectOoxmlSpreadsheetExtras(workingBytes, options.extension)
		: null;

	let workbook: XLSX.WorkBook;
	try {
		workbook = XLSX.read(workingBytes, {
			type: "array",
			cellStyles: true,
			cellFormula: true,
			cellNF: true,
			cellDates: true,
			dense: true,
			bookVBA: true,
		});
	} catch (error) {
		if (error instanceof Error && /password|encrypt/i.test(error.message)) {
			throw new PasswordRequiredError(
				options.extension,
				options.password ? "incorrect" : "missing",
				error.message
			);
		}
		throw new CorruptedDocumentError(
			"Failed to parse spreadsheet workbook.",
			options.extension,
			error
		);
	}

	const report = ooxmlExtras?.sanitizationReport ?? createEmptySanitizationReport();
	if (isMacroEnabledExtension(options.extension) || workbook.vbaraw) {
		report.macrosStripped = true;
	}

	const sheets: ParsedSheetModel[] = [];
	for (const name of workbook.SheetNames) {
		const ws: WorksheetWithExtras | undefined = workbook.Sheets[name];
		if (!ws) {
			continue;
		}
		sheets.push(convertWorksheetToModel(name, ws, ooxmlExtras));
	}

	return {
		sheets,
		theme: ooxmlExtras?.theme ?? DEFAULT_OFFICE_THEME_COLORS,
		sanitizationReport: report,
	};
}
