import {
	DEFAULT_OFFICE_THEME_COLORS,
	getChartColorPalette,
	getContrastTextColor,
	resolveDrawingColorElement,
	type OfficeThemeColors,
} from "./theme-colors";
import {
	createSvg,
	findAllDescendants,
	findFirstDescendant,
	formatNumberFixed,
	getAttr,
	getDirectChildren,
	getFirstChild,
	getLocalName,
	parseXml,
	resolveDocument,
} from "./xml-utils";

export type OoxmlChartPlotType =
	| "bar"
	| "column"
	| "line"
	| "area"
	| "pie"
	| "doughnut"
	| "scatter"
	| "bubble"
	| "radar"
	| "waterfall"
	| "funnel"
	| "treemap"
	| "boxWhisker"
	| "cxFallback";

export type ChartGrouping = "clustered" | "stacked" | "percentStacked" | "standard";
export type LegendPosition = "r" | "b" | "t" | "l" | "tr" | "none";

export interface ParsedChartSeries {
	name: string;
	categories: string[];
	values: number[];
	xValues?: number[];
	bubbleSizes?: number[];
	color: string;
	pointColors: Map<number, string>;
	smooth?: boolean;
	showMarkers?: boolean;
}

export interface ParsedChartPlot {
	type: OoxmlChartPlotType;
	grouping: ChartGrouping;
	barDir?: "col" | "bar";
	holeSizePct?: number;
	scatterStyle?: string;
	axisIds: string[];
	series: ParsedChartSeries[];
}

export interface ParsedChartModel {
	isExtended: boolean;
	title: string;
	legendPosition: LegendPosition;
	plots: ParsedChartPlot[];
	categories: string[];
}

export interface ChartRenderOptions {
	theme?: OfficeThemeColors;
	doc?: Document;
	width?: number;
	height?: number;
}

const DEFAULT_WIDTH = 640;
const DEFAULT_HEIGHT = 380;
const FONT_FAMILY =
	"system-ui, -apple-system, 'Segoe UI', Roboto, 'Malgun Gothic', sans-serif";

function extractRichText(container: Element | null): string {
	if (!container) {
		return "";
	}
	const paragraphs = findAllDescendants(container, "p");
	if (paragraphs.length > 0) {
		const lines = paragraphs
			.map((p) =>
				findAllDescendants(p, "t")
					.map((t) => t.textContent ?? "")
					.join("")
			)
			.filter((line) => line.trim().length > 0);
		if (lines.length > 0) {
			return lines.join(" ").trim();
		}
	}
	const allT = findAllDescendants(container, "t");
	if (allT.length > 0) {
		return allT
			.map((t) => t.textContent ?? "")
			.join("")
			.trim();
	}
	const allV = findAllDescendants(container, "v");
	if (allV.length > 0) {
		return allV
			.map((v) => v.textContent ?? "")
			.join(" ")
			.trim();
	}
	return "";
}

function extractPointArray(cacheEl: Element | null): string[] {
	if (!cacheEl) {
		return [];
	}
	const pts = getDirectChildren(cacheEl, "pt");
	if (pts.length === 0) {
		return [];
	}

	const byIndex = new Map<number, string>();
	let maxIdx = -1;
	for (let i = 0; i < pts.length; i += 1) {
		const pt = pts[i];
		if (!pt) {
			continue;
		}
		const idxAttr = getAttr(pt, "idx");
		const idx = idxAttr !== null ? Number.parseInt(idxAttr, 10) : i;
		const safeIdx = Number.isFinite(idx) && idx >= 0 ? idx : i;
		const vEl = getFirstChild(pt, "v");
		const val = vEl?.textContent ?? pt.textContent ?? "";
		byIndex.set(safeIdx, val.trim());
		if (safeIdx > maxIdx) {
			maxIdx = safeIdx;
		}
	}

	const out: string[] = [];
	for (let idx = 0; idx <= maxIdx; idx += 1) {
		out.push(byIndex.get(idx) ?? "");
	}
	return out;
}

function extractCategories(catEl: Element | null): string[] {
	if (!catEl) {
		return [];
	}

	// Handle <c:multiLvlStrRef> / <c:multiLvlStrCache>
	const multiCache = findFirstDescendant(catEl, "multiLvlStrCache");
	if (multiCache) {
		const levels = getDirectChildren(multiCache, "lvl");
		if (levels.length > 0) {
			const levelArrays = levels.map((lvl) => extractPointArray(lvl));
			const count = Math.max(0, ...levelArrays.map((arr) => arr.length));
			const combined: string[] = [];
			for (let i = 0; i < count; i += 1) {
				const parts: string[] = [];
				for (let l = levelArrays.length - 1; l >= 0; l -= 1) {
					const val = levelArrays[l]?.[i]?.trim();
					if (val) {
						parts.push(val);
					}
				}
				combined.push(parts.join(" / "));
			}
			if (combined.length > 0) {
				return combined;
			}
		}
	}

	const strCache =
		findFirstDescendant(catEl, "strCache") ??
		findFirstDescendant(catEl, "strLit") ??
		findFirstDescendant(catEl, "numCache") ??
		findFirstDescendant(catEl, "numLit");

	return extractPointArray(strCache);
}

function extractNumericValues(valEl: Element | null): number[] {
	if (!valEl) {
		return [];
	}
	const cache =
		findFirstDescendant(valEl, "numCache") ??
		findFirstDescendant(valEl, "numLit") ??
		findFirstDescendant(valEl, "strCache") ??
		findFirstDescendant(valEl, "strLit");
	return extractPointArray(cache).map((raw) => {
		const num = Number.parseFloat(raw);
		return Number.isFinite(num) ? num : 0;
	});
}

function extractSeriesTitle(serEl: Element, fallbackIndex: number): string {
	const tx = getFirstChild(serEl, "tx");
	if (tx) {
		const directV = getFirstChild(tx, "v");
		if (directV?.textContent?.trim()) {
			return directV.textContent.trim();
		}
		const strCache = findFirstDescendant(tx, "strCache");
		if (strCache) {
			const pts = extractPointArray(strCache);
			const joined = pts.filter((p) => p.length > 0).join(" ").trim();
			if (joined) {
				return joined;
			}
		}
		const rich = extractRichText(tx);
		if (rich) {
			return rich;
		}
	}
	return `Series ${fallbackIndex + 1}`;
}

function extractSpPrColor(
	spPr: Element | null,
	theme: OfficeThemeColors,
	preferStroke = false
): string | null {
	if (!spPr) {
		return null;
	}

	const readFill = (): string | null => {
		const solidFill = getFirstChild(spPr, "solidFill");
		if (solidFill) {
			return resolveDrawingColorElement(solidFill, theme)?.css ?? null;
		}
		const gradFill = getFirstChild(spPr, "gradFill");
		if (gradFill) {
			const firstGs = findFirstDescendant(gradFill, "gs");
			return resolveDrawingColorElement(firstGs, theme)?.css ?? null;
		}
		return null;
	};

	const readStroke = (): string | null => {
		const ln = getFirstChild(spPr, "ln");
		if (!ln) {
			return null;
		}
		const lnSolid = getFirstChild(ln, "solidFill");
		return resolveDrawingColorElement(lnSolid, theme)?.css ?? null;
	};

	if (preferStroke) {
		return readStroke() ?? readFill();
	}
	return readFill() ?? readStroke();
}

function parseGrouping(raw: string | null): ChartGrouping {
	switch (raw) {
		case "stacked":
			return "stacked";
		case "percentStacked":
			return "percentStacked";
		case "clustered":
			return "clustered";
		default:
			return "standard";
	}
}

function parseStandardChartSpace(
	root: Element,
	theme: OfficeThemeColors
): ParsedChartModel | null {
	const chartEl = getFirstChild(root, "chart") ?? findFirstDescendant(root, "chart");
	if (!chartEl) {
		return null;
	}

	const titleEl = getFirstChild(chartEl, "title");
	const title = extractRichText(titleEl);

	const legendEl = getFirstChild(chartEl, "legend");
	let legendPosition: LegendPosition = "none";
	if (legendEl) {
		const posEl = getFirstChild(legendEl, "legendPos");
		const posVal = getAttr(posEl ?? legendEl, "val") ?? "r";
		if (
			posVal === "r" ||
			posVal === "b" ||
			posVal === "t" ||
			posVal === "l" ||
			posVal === "tr"
		) {
			legendPosition = posVal;
		} else {
			legendPosition = "b";
		}
	}

	const plotArea = getFirstChild(chartEl, "plotArea");
	if (!plotArea) {
		return null;
	}

	const palette = getChartColorPalette(theme);
	let globalSeriesIdx = 0;
	const plots: ParsedChartPlot[] = [];
	let sharedCategories: string[] = [];

	for (const child of getDirectChildren(plotArea)) {
		const tag = getLocalName(child);
		let plotType: OoxmlChartPlotType | null = null;
		let barDir: "col" | "bar" | undefined;
		let holeSizePct: number | undefined;
		let scatterStyle: string | undefined;

		switch (tag) {
			case "barChart":
			case "bar3DChart": {
				const dirEl = getFirstChild(child, "barDir");
				const dirVal = getAttr(dirEl ?? child, "val");
				barDir = dirVal === "bar" ? "bar" : "col";
				plotType = barDir === "bar" ? "bar" : "column";
				break;
			}
			case "lineChart":
			case "line3DChart":
				plotType = "line";
				break;
			case "areaChart":
			case "area3DChart":
				plotType = "area";
				break;
			case "pieChart":
			case "pie3DChart":
			case "ofPieChart":
				plotType = "pie";
				break;
			case "doughnutChart": {
				plotType = "doughnut";
				const holeEl = getFirstChild(child, "holeSize");
				const holeVal = Number.parseFloat(getAttr(holeEl ?? child, "val") ?? "50");
				holeSizePct = Number.isFinite(holeVal) ? Math.max(10, Math.min(85, holeVal)) : 50;
				break;
			}
			case "scatterChart": {
				plotType = "scatter";
				const styleEl = getFirstChild(child, "scatterStyle");
				scatterStyle = getAttr(styleEl ?? child, "val") ?? "marker";
				break;
			}
			case "bubbleChart":
				plotType = "bubble";
				break;
			case "radarChart":
				plotType = "radar";
				break;
			default:
				break;
		}

		if (!plotType) {
			continue;
		}

		const groupingEl = getFirstChild(child, "grouping");
		const grouping = parseGrouping(groupingEl ? getAttr(groupingEl, "val") : null);
		const axisIds = getDirectChildren(child, "axId")
			.map((ax) => getAttr(ax, "val") ?? "")
			.filter((id) => id.length > 0);

		const seriesList: ParsedChartSeries[] = [];
		const serElements = getDirectChildren(child, "ser");

		for (const serEl of serElements) {
			const name = extractSeriesTitle(serEl, globalSeriesIdx);
			const preferStroke = plotType === "line" || plotType === "radar";
			const explicitColor = extractSpPrColor(getFirstChild(serEl, "spPr"), theme, preferStroke);
			const fallbackColor = palette[globalSeriesIdx % palette.length] ?? theme.accent1;
			const color = explicitColor ?? fallbackColor;

			const pointColors = new Map<number, string>();
			for (const dPt of getDirectChildren(serEl, "dPt")) {
				const idxEl = getFirstChild(dPt, "idx");
				const idx = Number.parseInt(getAttr(idxEl ?? dPt, "val") ?? "-1", 10);
				const ptColor = extractSpPrColor(getFirstChild(dPt, "spPr"), theme, false);
				if (idx >= 0 && ptColor) {
					pointColors.set(idx, ptColor);
				}
			}

			const smoothEl = getFirstChild(serEl, "smooth");
			const smoothVal = smoothEl ? getAttr(smoothEl, "val") : null;
			const smooth = smoothVal === "1" || smoothVal === "true";

			const markerEl = getFirstChild(serEl, "marker");
			const markerSym = markerEl ? getFirstChild(markerEl, "symbol") : null;
			const showMarkers = markerSym ? getAttr(markerSym, "val") !== "none" : true;

			let categories: string[] = [];
			let values: number[] = [];
			let xValues: number[] | undefined;
			let bubbleSizes: number[] | undefined;

			if (plotType === "scatter" || plotType === "bubble") {
				xValues = extractNumericValues(getFirstChild(serEl, "xVal"));
				values = extractNumericValues(getFirstChild(serEl, "yVal"));
				if (plotType === "bubble") {
					bubbleSizes = extractNumericValues(getFirstChild(serEl, "bubbleSize"));
				}
			} else {
				categories = extractCategories(getFirstChild(serEl, "cat"));
				values = extractNumericValues(getFirstChild(serEl, "val"));
				if (categories.length > sharedCategories.length) {
					sharedCategories = categories;
				}
			}

			seriesList.push({
				name,
				categories,
				values,
				xValues,
				bubbleSizes,
				color,
				pointColors,
				smooth,
				showMarkers,
			});
			globalSeriesIdx += 1;
		}

		if (seriesList.length > 0) {
			plots.push({
				type: plotType,
				grouping,
				barDir,
				holeSizePct,
				scatterStyle,
				axisIds,
				series: seriesList,
			});
		}
	}

	if (plots.length === 0) {
		return null;
	}

	// Ensure every non-scatter series inherits shared category labels if omitted.
	if (sharedCategories.length === 0) {
		const maxLen = Math.max(
			0,
			...plots.flatMap((p) => p.series.map((s) => s.values.length))
		);
		sharedCategories = Array.from({ length: maxLen }, (_, idx) => `${idx + 1}`);
	}

	return {
		isExtended: false,
		title,
		legendPosition,
		plots,
		categories: sharedCategories,
	};
}

function extractCxPoints(dimEl: Element | null): string[] {
	if (!dimEl) {
		return [];
	}
	const lvl = getFirstChild(dimEl, "lvl") ?? dimEl;
	const pts = getDirectChildren(lvl, "pt");
	const byIdx = new Map<number, string>();
	let maxIdx = -1;
	for (let i = 0; i < pts.length; i += 1) {
		const pt = pts[i];
		if (!pt) {
			continue;
		}
		const idxAttr = getAttr(pt, "idx");
		const idx = idxAttr !== null ? Number.parseInt(idxAttr, 10) : i;
		const safeIdx = Number.isFinite(idx) && idx >= 0 ? idx : i;
		byIdx.set(safeIdx, (pt.textContent ?? "").trim());
		if (safeIdx > maxIdx) {
			maxIdx = safeIdx;
		}
	}
	const out: string[] = [];
	for (let idx = 0; idx <= maxIdx; idx += 1) {
		out.push(byIdx.get(idx) ?? "");
	}
	return out;
}

function parseExtendedChartSpace(
	root: Element,
	theme: OfficeThemeColors
): ParsedChartModel | null {
	const chartDataEl =
		getFirstChild(root, "chartData") ?? findFirstDescendant(root, "chartData");
	const dataById = new Map<string, { categories: string[]; values: number[] }>();

	if (chartDataEl) {
		for (const dataEl of getDirectChildren(chartDataEl, "data")) {
			const id = getAttr(dataEl, "id") ?? String(dataById.size);
			const strDim =
				getDirectChildren(dataEl, "strDim").find((d) => getAttr(d, "type") === "cat") ??
				getFirstChild(dataEl, "strDim");
			const numDim =
				getDirectChildren(dataEl, "numDim").find((d) => getAttr(d, "type") === "val") ??
				getFirstChild(dataEl, "numDim");

			const categories = extractCxPoints(strDim);
			const values = extractCxPoints(numDim).map((v) => {
				const n = Number.parseFloat(v);
				return Number.isFinite(n) ? n : 0;
			});
			dataById.set(id, { categories, values });
		}
	}

	const chartEl = getFirstChild(root, "chart") ?? findFirstDescendant(root, "chart");
	const title = extractRichText(chartEl ? getFirstChild(chartEl, "title") : null);

	const legendEl = chartEl ? getFirstChild(chartEl, "legend") : null;
	const legendPosRaw = legendEl ? getAttr(legendEl, "pos") : null;
	const legendPosition: LegendPosition =
		legendPosRaw === "r" ||
		legendPosRaw === "b" ||
		legendPosRaw === "t" ||
		legendPosRaw === "l" ||
		legendPosRaw === "tr"
			? legendPosRaw
			: legendEl
				? "b"
				: "none";

	const seriesNodes = chartEl ? findAllDescendants(chartEl, "series") : [];
	const palette = getChartColorPalette(theme);

	let detectedType: OoxmlChartPlotType = "cxFallback";
	const parsedSeries: ParsedChartSeries[] = [];
	let sharedCategories: string[] = [];

	for (let i = 0; i < seriesNodes.length; i += 1) {
		const serEl = seriesNodes[i];
		if (!serEl) {
			continue;
		}
		const layoutId = (getAttr(serEl, "layoutId") ?? "").toLowerCase();
		if (layoutId === "waterfall") {
			detectedType = "waterfall";
		} else if (layoutId === "funnel") {
			detectedType = "funnel";
		} else if (layoutId === "treemap" || layoutId === "sunburst") {
			detectedType = "treemap";
		} else if (layoutId === "boxwhisker") {
			detectedType = "boxWhisker";
		}

		const dataIdEl = getFirstChild(serEl, "dataId");
		const dataId = dataIdEl ? getAttr(dataIdEl, "val") : null;
		const resolvedData =
			(dataId !== null ? dataById.get(dataId) : undefined) ??
			Array.from(dataById.values())[i] ??
			Array.from(dataById.values())[0];

		const txEl = getFirstChild(serEl, "tx");
		const name = extractRichText(txEl) || `Series ${i + 1}`;
		const explicitColor = extractSpPrColor(getFirstChild(serEl, "spPr"), theme, false);
		const color = explicitColor ?? palette[i % palette.length] ?? theme.accent1;

		const cats = resolvedData?.categories ?? [];
		const vals = resolvedData?.values ?? [];
		if (cats.length > sharedCategories.length) {
			sharedCategories = cats;
		}

		parsedSeries.push({
			name,
			categories: cats,
			values: vals,
			color,
			pointColors: new Map(),
		});
	}

	if (parsedSeries.length === 0 && dataById.size > 0) {
		const first = Array.from(dataById.values())[0];
		if (first) {
			sharedCategories = first.categories;
			parsedSeries.push({
				name: title || "Data",
				categories: first.categories,
				values: first.values,
				color: palette[0] ?? theme.accent1,
				pointColors: new Map(),
			});
		}
	}

	if (parsedSeries.length === 0) {
		return null;
	}

	if (sharedCategories.length === 0) {
		const maxLen = Math.max(0, ...parsedSeries.map((s) => s.values.length));
		sharedCategories = Array.from({ length: maxLen }, (_, idx) => `${idx + 1}`);
	}

	return {
		isExtended: true,
		title,
		legendPosition,
		plots: [
			{
				type: detectedType,
				grouping: "standard",
				axisIds: [],
				series: parsedSeries,
			},
		],
		categories: sharedCategories,
	};
}

/**
 * Parses an OOXML chart XML document (`<c:chartSpace>` or Office 2016+ `<cx:chartSpace>`)
 * into a structured `ParsedChartModel`.
 */
export function parseOoxmlChart(
	chartXml: string,
	theme: OfficeThemeColors = DEFAULT_OFFICE_THEME_COLORS
): ParsedChartModel | null {
	const xmlDoc = parseXml(chartXml);
	if (!xmlDoc?.documentElement) {
		return null;
	}

	const root = xmlDoc.documentElement;
	const rootNs = root.namespaceURI ?? "";
	const isExtended =
		rootNs.includes("chartex") ||
		root.nodeName.startsWith("cx:") ||
		findFirstDescendant(root, "chartData") !== null;

	if (isExtended) {
		return parseExtendedChartSpace(root, theme);
	}
	return parseStandardChartSpace(root, theme);
}

interface AxisScale {
	min: number;
	max: number;
	ticks: number[];
}

function computeNiceScale(rawMin: number, rawMax: number, targetTicks = 5): AxisScale {
	let min = Number.isFinite(rawMin) ? rawMin : 0;
	let max = Number.isFinite(rawMax) ? rawMax : 10;
	if (min === max) {
		if (max === 0) {
			max = 10;
		} else if (max > 0) {
			min = 0;
			max = max * 1.2;
		} else {
			max = 0;
			min = min * 1.2;
		}
	}

	const span = max - min;
	const roughStep = span / Math.max(2, targetTicks);
	const magnitude = Math.pow(10, Math.floor(Math.log10(roughStep)));
	const residual = roughStep / magnitude;
	let niceStep: number;
	if (residual <= 1.5) {
		niceStep = 1 * magnitude;
	} else if (residual <= 3) {
		niceStep = 2 * magnitude;
	} else if (residual <= 7) {
		niceStep = 5 * magnitude;
	} else {
		niceStep = 10 * magnitude;
	}

	const niceMin = Math.floor(min / niceStep) * niceStep;
	const niceMax = Math.ceil(max / niceStep) * niceStep;
	const ticks: number[] = [];
	const steps = Math.min(12, Math.round((niceMax - niceMin) / niceStep));
	for (let i = 0; i <= steps; i += 1) {
		const val = niceMin + i * niceStep;
		ticks.push(Math.abs(val) < niceStep * 1e-9 ? 0 : val);
	}
	return { min: niceMin, max: niceMax, ticks };
}

function formatAxisTick(value: number, isPercent = false): string {
	if (isPercent) {
		return `${Math.round(value * 100)}%`;
	}
	const abs = Math.abs(value);
	if (abs >= 1_000_000_000) {
		return `${formatNumberFixed(value / 1_000_000_000, 1)}B`;
	}
	if (abs >= 1_000_000) {
		return `${formatNumberFixed(value / 1_000_000, 1)}M`;
	}
	if (abs >= 10_000) {
		return `${formatNumberFixed(value / 1_000, 1)}K`;
	}
	return formatNumberFixed(value, abs >= 10 ? 0 : 2);
}

function truncateLabel(text: string, maxChars: number): string {
	const cleaned = text.trim();
	if (cleaned.length <= maxChars) {
		return cleaned;
	}
	return `${cleaned.slice(0, Math.max(1, maxChars - 1))}…`;
}

function addTooltip(doc: Document, el: SVGElement, text: string): void {
	el.appendChild(createSvg(doc, "title", undefined, text));
}

function buildSmoothPath(points: ReadonlyArray<{ x: number; y: number }>): string {
	if (points.length === 0) {
		return "";
	}
	if (points.length === 1) {
		const p = points[0];
		return p ? `M ${formatNumberFixed(p.x)} ${formatNumberFixed(p.y)}` : "";
	}
	if (points.length === 2) {
		const p0 = points[0];
		const p1 = points[1];
		if (!p0 || !p1) {
			return "";
		}
		return `M ${formatNumberFixed(p0.x)} ${formatNumberFixed(p0.y)} L ${formatNumberFixed(p1.x)} ${formatNumberFixed(p1.y)}`;
	}

	const start = points[0];
	if (!start) {
		return "";
	}
	const cmds: string[] = [`M ${formatNumberFixed(start.x)} ${formatNumberFixed(start.y)}`];

	for (let i = 0; i < points.length - 1; i += 1) {
		const p0 = points[Math.max(0, i - 1)] ?? start;
		const p1 = points[i] ?? start;
		const p2 = points[i + 1] ?? p1;
		const p3 = points[Math.min(points.length - 1, i + 2)] ?? p2;

		const cp1x = p1.x + (p2.x - p0.x) / 6;
		const cp1y = p1.y + (p2.y - p0.y) / 6;
		const cp2x = p2.x - (p3.x - p1.x) / 6;
		const cp2y = p2.y - (p3.y - p1.y) / 6;

		cmds.push(
			`C ${formatNumberFixed(cp1x)} ${formatNumberFixed(cp1y)}, ${formatNumberFixed(cp2x)} ${formatNumberFixed(cp2y)}, ${formatNumberFixed(p2.x)} ${formatNumberFixed(p2.y)}`
		);
	}
	return cmds.join(" ");
}

function buildLinearPath(points: ReadonlyArray<{ x: number; y: number }>): string {
	return points
		.map(
			(p, idx) =>
				`${idx === 0 ? "M" : "L"} ${formatNumberFixed(p.x)} ${formatNumberFixed(p.y)}`
		)
		.join(" ");
}

interface LegendItem {
	label: string;
	color: string;
}

function renderLegend(
	doc: Document,
	svg: SVGSVGElement,
	items: readonly LegendItem[],
	position: LegendPosition,
	width: number,
	height: number,
	topY: number
): void {
	if (position === "none" || items.length === 0) {
		return;
	}

	const group = createSvg(doc, "g", { class: "ne-chart-legend" });

	if (position === "r" || position === "tr") {
		const startX = width - 134;
		let y = topY + 12;
		for (const item of items.slice(0, 12)) {
			group.appendChild(
				createSvg(doc, "rect", {
					x: formatNumberFixed(startX),
					y: formatNumberFixed(y - 8),
					width: 10,
					height: 10,
					rx: 2,
					fill: item.color,
				})
			);
			group.appendChild(
				createSvg(
					doc,
					"text",
					{
						x: formatNumberFixed(startX + 15),
						y: formatNumberFixed(y + 1),
						fill: "#374151",
						"font-size": 11,
						"font-family": FONT_FAMILY,
					},
					truncateLabel(item.label, 16)
				)
			);
			y += 18;
		}
	} else {
		// Horizontal legend at bottom (or top)
		const y = position === "t" ? topY + 6 : height - 14;
		const maxVisible = Math.min(items.length, 8);
		const itemWidth = Math.min(130, Math.floor((width - 48) / Math.max(1, maxVisible)));
		const totalWidth = itemWidth * maxVisible;
		let x = (width - totalWidth) / 2;

		for (let i = 0; i < maxVisible; i += 1) {
			const item = items[i];
			if (!item) {
				continue;
			}
			group.appendChild(
				createSvg(doc, "rect", {
					x: formatNumberFixed(x),
					y: formatNumberFixed(y - 9),
					width: 10,
					height: 10,
					rx: 2,
					fill: item.color,
				})
			);
			group.appendChild(
				createSvg(
					doc,
					"text",
					{
						x: formatNumberFixed(x + 14),
						y: formatNumberFixed(y),
						fill: "#374151",
						"font-size": 11,
						"font-family": FONT_FAMILY,
					},
					truncateLabel(item.label, 14)
				)
			);
			x += itemWidth;
		}
	}

	svg.appendChild(group);
}

interface PlotRect {
	x: number;
	y: number;
	w: number;
	h: number;
}

function computePlotRect(
	width: number,
	height: number,
	hasTitle: boolean,
	legendPos: LegendPosition,
	hasRightAxis = false,
	leftMarginOverride?: number
): PlotRect {
	const top = (hasTitle ? 44 : 22) + (legendPos === "t" ? 24 : 0);
	const bottom = (legendPos === "b" || legendPos === "l" ? 68 : 44);
	const left = leftMarginOverride ?? 58;
	const right =
		(legendPos === "r" || legendPos === "tr" ? 148 : 24) + (hasRightAxis ? 46 : 0);
	return {
		x: left,
		y: top,
		w: Math.max(120, width - left - right),
		h: Math.max(100, height - top - bottom),
	};
}

function renderPieOrDoughnut(
	doc: Document,
	svg: SVGSVGElement,
	plot: ParsedChartPlot,
	categories: readonly string[],
	theme: OfficeThemeColors,
	rect: PlotRect
): LegendItem[] {
	const series = plot.series[0];
	if (!series) {
		return [];
	}

	const palette = getChartColorPalette(theme);
	const values = series.values.map((v) => Math.max(0, v));
	const total = values.reduce((acc, v) => acc + v, 0);
	const cx = rect.x + rect.w / 2;
	const cy = rect.y + rect.h / 2;
	const outerR = Math.max(40, Math.min(rect.w, rect.h) * 0.43);
	const innerR =
		plot.type === "doughnut" ? outerR * ((plot.holeSizePct ?? 50) / 100) : 0;

	const sliceGroup = createSvg(doc, "g", { class: "ne-chart-pie" });
	const legendItems: LegendItem[] = [];

	if (total <= 0) {
		sliceGroup.appendChild(
			createSvg(doc, "circle", {
				cx: formatNumberFixed(cx),
				cy: formatNumberFixed(cy),
				r: formatNumberFixed(outerR),
				fill: "#e5e7eb",
			})
		);
		svg.appendChild(sliceGroup);
		return legendItems;
	}

	let currentAngle = -Math.PI / 2;

	for (let i = 0; i < values.length; i += 1) {
		const value = values[i] ?? 0;
		const label = series.categories[i] || categories[i] || `Item ${i + 1}`;
		const color = series.pointColors.get(i) ?? palette[i % palette.length] ?? theme.accent1;
		legendItems.push({ label, color });

		if (value <= 0) {
			continue;
		}

		const fraction = value / total;
		const sweep = fraction * Math.PI * 2;
		const pctText = `${Math.round(fraction * 100)}%`;

		if (fraction >= 0.9999) {
			// Full circle edge case
			const outerCircle = createSvg(doc, "circle", {
				cx: formatNumberFixed(cx),
				cy: formatNumberFixed(cy),
				r: formatNumberFixed(outerR),
				fill: color,
				stroke: "#ffffff",
				"stroke-width": 1.5,
			});
			addTooltip(doc, outerCircle, `${label}: ${formatAxisTick(value)} (${pctText})`);
			sliceGroup.appendChild(outerCircle);
			if (innerR > 0) {
				sliceGroup.appendChild(
					createSvg(doc, "circle", {
						cx: formatNumberFixed(cx),
						cy: formatNumberFixed(cy),
						r: formatNumberFixed(innerR),
						fill: "#ffffff",
					})
				);
			}
			sliceGroup.appendChild(
				createSvg(
					doc,
					"text",
					{
						x: formatNumberFixed(cx),
						y: formatNumberFixed(cy - (outerR + innerR) / 2 + 4),
						"text-anchor": "middle",
						fill: getContrastTextColor(color),
						"font-size": 11,
						"font-weight": 600,
						"font-family": FONT_FAMILY,
					},
					pctText
				)
			);
			break;
		}

		const startAngle = currentAngle;
		const endAngle = currentAngle + sweep;
		const largeArc = sweep > Math.PI ? 1 : 0;

		const x1 = cx + outerR * Math.cos(startAngle);
		const y1 = cy + outerR * Math.sin(startAngle);
		const x2 = cx + outerR * Math.cos(endAngle);
		const y2 = cy + outerR * Math.sin(endAngle);

		let d: string;
		if (innerR > 0) {
			const ix1 = cx + innerR * Math.cos(endAngle);
			const iy1 = cy + innerR * Math.sin(endAngle);
			const ix2 = cx + innerR * Math.cos(startAngle);
			const iy2 = cy + innerR * Math.sin(startAngle);
			d = [
				`M ${formatNumberFixed(x1)} ${formatNumberFixed(y1)}`,
				`A ${formatNumberFixed(outerR)} ${formatNumberFixed(outerR)} 0 ${largeArc} 1 ${formatNumberFixed(x2)} ${formatNumberFixed(y2)}`,
				`L ${formatNumberFixed(ix1)} ${formatNumberFixed(iy1)}`,
				`A ${formatNumberFixed(innerR)} ${formatNumberFixed(innerR)} 0 ${largeArc} 0 ${formatNumberFixed(ix2)} ${formatNumberFixed(iy2)}`,
				"Z",
			].join(" ");
		} else {
			d = [
				`M ${formatNumberFixed(cx)} ${formatNumberFixed(cy)}`,
				`L ${formatNumberFixed(x1)} ${formatNumberFixed(y1)}`,
				`A ${formatNumberFixed(outerR)} ${formatNumberFixed(outerR)} 0 ${largeArc} 1 ${formatNumberFixed(x2)} ${formatNumberFixed(y2)}`,
				"Z",
			].join(" ");
		}

		const path = createSvg(doc, "path", {
			d,
			fill: color,
			stroke: "#ffffff",
			"stroke-width": 1.5,
		});
		addTooltip(doc, path, `${label}: ${formatAxisTick(value)} (${pctText})`);
		sliceGroup.appendChild(path);

		if (fraction >= 0.06) {
			const midAngle = startAngle + sweep / 2;
			const labelR = innerR > 0 ? (outerR + innerR) / 2 : outerR * 0.65;
			const lx = cx + labelR * Math.cos(midAngle);
			const ly = cy + labelR * Math.sin(midAngle);
			sliceGroup.appendChild(
				createSvg(
					doc,
					"text",
					{
						x: formatNumberFixed(lx),
						y: formatNumberFixed(ly + 4),
						"text-anchor": "middle",
						fill: getContrastTextColor(color),
						"font-size": 11,
						"font-weight": 600,
						"font-family": FONT_FAMILY,
					},
					pctText
				)
			);
		}

		currentAngle = endAngle;
	}

	svg.appendChild(sliceGroup);
	return legendItems;
}

function renderScatterOrBubble(
	doc: Document,
	svg: SVGSVGElement,
	plot: ParsedChartPlot,
	rect: PlotRect
): void {
	const allX: number[] = [];
	const allY: number[] = [];
	const allSizes: number[] = [];

	for (const ser of plot.series) {
		const count = Math.max(ser.xValues?.length ?? 0, ser.values.length);
		for (let i = 0; i < count; i += 1) {
			allX.push(ser.xValues?.[i] ?? i + 1);
			allY.push(ser.values[i] ?? 0);
			if (ser.bubbleSizes?.[i] !== undefined) {
				allSizes.push(Math.abs(ser.bubbleSizes[i] ?? 1));
			}
		}
	}

	const xScale = computeNiceScale(
		Math.min(0, ...allX),
		Math.max(1, ...allX),
		5
	);
	const yScale = computeNiceScale(
		Math.min(0, ...allY),
		Math.max(1, ...allY),
		5
	);
	const maxBubbleSize = Math.max(1, ...allSizes);

	const mapX = (val: number): number =>
		rect.x + ((val - xScale.min) / Math.max(1e-9, xScale.max - xScale.min)) * rect.w;
	const mapY = (val: number): number =>
		rect.y +
		rect.h -
		((val - yScale.min) / Math.max(1e-9, yScale.max - yScale.min)) * rect.h;

	const gridGroup = createSvg(doc, "g", { class: "ne-chart-grid" });
	for (const tick of yScale.ticks) {
		const y = mapY(tick);
		gridGroup.appendChild(
			createSvg(doc, "line", {
				x1: formatNumberFixed(rect.x),
				y1: formatNumberFixed(y),
				x2: formatNumberFixed(rect.x + rect.w),
				y2: formatNumberFixed(y),
				stroke: "#e5e7eb",
				"stroke-width": 1,
			})
		);
		gridGroup.appendChild(
			createSvg(
				doc,
				"text",
				{
					x: formatNumberFixed(rect.x - 8),
					y: formatNumberFixed(y + 4),
					"text-anchor": "end",
					fill: "#6b7280",
					"font-size": 10,
					"font-family": FONT_FAMILY,
				},
				formatAxisTick(tick)
			)
		);
	}
	for (const tick of xScale.ticks) {
		const x = mapX(tick);
		gridGroup.appendChild(
			createSvg(doc, "line", {
				x1: formatNumberFixed(x),
				y1: formatNumberFixed(rect.y),
				x2: formatNumberFixed(x),
				y2: formatNumberFixed(rect.y + rect.h),
				stroke: "#f3f4f6",
				"stroke-width": 1,
			})
		);
		gridGroup.appendChild(
			createSvg(
				doc,
				"text",
				{
					x: formatNumberFixed(x),
					y: formatNumberFixed(rect.y + rect.h + 16),
					"text-anchor": "middle",
					fill: "#6b7280",
					"font-size": 10,
					"font-family": FONT_FAMILY,
				},
				formatAxisTick(tick)
			)
		);
	}
	// Axis baselines
	gridGroup.appendChild(
		createSvg(doc, "line", {
			x1: formatNumberFixed(rect.x),
			y1: formatNumberFixed(rect.y + rect.h),
			x2: formatNumberFixed(rect.x + rect.w),
			y2: formatNumberFixed(rect.y + rect.h),
			stroke: "#9ca3af",
			"stroke-width": 1,
		})
	);
	gridGroup.appendChild(
		createSvg(doc, "line", {
			x1: formatNumberFixed(rect.x),
			y1: formatNumberFixed(rect.y),
			x2: formatNumberFixed(rect.x),
			y2: formatNumberFixed(rect.y + rect.h),
			stroke: "#9ca3af",
			"stroke-width": 1,
		})
	);
	svg.appendChild(gridGroup);

	const dataGroup = createSvg(doc, "g", { class: "ne-chart-scatter" });
	const style = plot.scatterStyle ?? "marker";
	const drawLines =
		plot.type === "scatter" &&
		(style.includes("line") || style.includes("smooth"));
	const useSmooth = style.includes("smooth");

	for (const ser of plot.series) {
		const count = Math.max(ser.xValues?.length ?? 0, ser.values.length);
		const pts: Array<{ x: number; y: number; rawX: number; rawY: number; size?: number }> = [];
		for (let i = 0; i < count; i += 1) {
			const rawX = ser.xValues?.[i] ?? i + 1;
			const rawY = ser.values[i] ?? 0;
			pts.push({
				x: mapX(rawX),
				y: mapY(rawY),
				rawX,
				rawY,
				size: ser.bubbleSizes?.[i],
			});
		}

		if (drawLines && pts.length > 1) {
			dataGroup.appendChild(
				createSvg(doc, "path", {
					d: useSmooth ? buildSmoothPath(pts) : buildLinearPath(pts),
					fill: "none",
					stroke: ser.color,
					"stroke-width": 2,
				})
			);
		}

		for (const pt of pts) {
			const radius =
				plot.type === "bubble"
					? 5 + Math.sqrt(Math.max(0, pt.size ?? 1) / maxBubbleSize) * 18
					: 4.5;
			const circle = createSvg(doc, "circle", {
				cx: formatNumberFixed(pt.x),
				cy: formatNumberFixed(pt.y),
				r: formatNumberFixed(radius),
				fill: ser.color,
				"fill-opacity": plot.type === "bubble" ? 0.55 : 0.9,
				stroke: plot.type === "bubble" ? ser.color : "#ffffff",
				"stroke-width": 1.2,
			});
			const sizeNote = pt.size !== undefined ? `, size=${formatAxisTick(pt.size)}` : "";
			addTooltip(
				doc,
				circle,
				`${ser.name}: (${formatAxisTick(pt.rawX)}, ${formatAxisTick(pt.rawY)}${sizeNote})`
			);
			dataGroup.appendChild(circle);
		}
	}
	svg.appendChild(dataGroup);
}

function renderRadarChart(
	doc: Document,
	svg: SVGSVGElement,
	plot: ParsedChartPlot,
	categories: readonly string[],
	rect: PlotRect
): void {
	const axisCount = Math.max(
		3,
		categories.length,
		...plot.series.map((s) => s.values.length)
	);
	const allVals = plot.series.flatMap((s) => s.values);
	const maxVal = Math.max(1, ...allVals.map((v) => Math.max(0, v)));
	const cx = rect.x + rect.w / 2;
	const cy = rect.y + rect.h / 2;
	const radius = Math.max(40, Math.min(rect.w, rect.h) * 0.4);

	const radarGroup = createSvg(doc, "g", { class: "ne-chart-radar" });

	// Concentric grid rings
	for (let ring = 1; ring <= 4; ring += 1) {
		const r = (radius * ring) / 4;
		const ringPts: Array<{ x: number; y: number }> = [];
		for (let i = 0; i < axisCount; i += 1) {
			const angle = -Math.PI / 2 + (i * Math.PI * 2) / axisCount;
			ringPts.push({ x: cx + r * Math.cos(angle), y: cy + r * Math.sin(angle) });
		}
		radarGroup.appendChild(
			createSvg(doc, "path", {
				d: `${buildLinearPath(ringPts)} Z`,
				fill: "none",
				stroke: "#e5e7eb",
				"stroke-width": 1,
			})
		);
	}

	// Spokes and category labels
	for (let i = 0; i < axisCount; i += 1) {
		const angle = -Math.PI / 2 + (i * Math.PI * 2) / axisCount;
		const ex = cx + radius * Math.cos(angle);
		const ey = cy + radius * Math.sin(angle);
		radarGroup.appendChild(
			createSvg(doc, "line", {
				x1: formatNumberFixed(cx),
				y1: formatNumberFixed(cy),
				x2: formatNumberFixed(ex),
				y2: formatNumberFixed(ey),
				stroke: "#d1d5db",
				"stroke-width": 1,
			})
		);

		const lx = cx + (radius + 16) * Math.cos(angle);
		const ly = cy + (radius + 16) * Math.sin(angle);
		const anchor =
			Math.cos(angle) > 0.25 ? "start" : Math.cos(angle) < -0.25 ? "end" : "middle";
		radarGroup.appendChild(
			createSvg(
				doc,
				"text",
				{
					x: formatNumberFixed(lx),
					y: formatNumberFixed(ly + 4),
					"text-anchor": anchor,
					fill: "#4b5563",
					"font-size": 10,
					"font-family": FONT_FAMILY,
				},
				truncateLabel(categories[i] ?? `${i + 1}`, 12)
			)
		);
	}

	for (const ser of plot.series) {
		const pts: Array<{ x: number; y: number; value: number; cat: string }> = [];
		for (let i = 0; i < axisCount; i += 1) {
			const value = Math.max(0, ser.values[i] ?? 0);
			const r = (value / maxVal) * radius;
			const angle = -Math.PI / 2 + (i * Math.PI * 2) / axisCount;
			pts.push({
				x: cx + r * Math.cos(angle),
				y: cy + r * Math.sin(angle),
				value,
				cat: categories[i] ?? `${i + 1}`,
			});
		}

		radarGroup.appendChild(
			createSvg(doc, "path", {
				d: `${buildLinearPath(pts)} Z`,
				fill: ser.color,
				"fill-opacity": 0.18,
				stroke: ser.color,
				"stroke-width": 2,
			})
		);

		for (const pt of pts) {
			const dot = createSvg(doc, "circle", {
				cx: formatNumberFixed(pt.x),
				cy: formatNumberFixed(pt.y),
				r: 3.5,
				fill: ser.color,
				stroke: "#ffffff",
				"stroke-width": 1,
			});
			addTooltip(doc, dot, `${ser.name} — ${pt.cat}: ${formatAxisTick(pt.value)}`);
			radarGroup.appendChild(dot);
		}
	}

	svg.appendChild(radarGroup);
}

function percentScale(min: number) {
	return min < 0
		? { min: -1, max: 1, ticks: [-1, -0.5, 0, 0.5, 1] }
		: { min: 0, max: 1, ticks: [0, 0.25, 0.5, 0.75, 1] };
}

function renderHorizontalBarChart(
	doc: Document,
	svg: SVGSVGElement,
	plot: ParsedChartPlot,
	categories: readonly string[],
	rect: PlotRect
): void {
	const catCount = Math.max(
		categories.length,
		...plot.series.map((s) => s.values.length)
	);
	if (catCount === 0) {
		return;
	}

	const isStacked =
		plot.grouping === "stacked" || plot.grouping === "percentStacked";
	const isPercent = plot.grouping === "percentStacked";

	let minVal = 0;
	let maxVal = 0;
	if (isPercent) {
		minVal = computePlotYExtent(plot, catCount).min;
		maxVal = 1;
	} else if (isStacked) {
		for (let c = 0; c < catCount; c += 1) {
			let posSum = 0;
			let negSum = 0;
			for (const ser of plot.series) {
				const v = ser.values[c] ?? 0;
				if (v >= 0) {
					posSum += v;
				} else {
					negSum += v;
				}
			}
			maxVal = Math.max(maxVal, posSum);
			minVal = Math.min(minVal, negSum);
		}
	} else {
		for (const ser of plot.series) {
			for (const v of ser.values) {
				maxVal = Math.max(maxVal, v);
				minVal = Math.min(minVal, v);
			}
		}
	}

	const scale = isPercent
		? percentScale(minVal)
		: computeNiceScale(minVal, maxVal, 5);
	const mapX = (val: number): number =>
		rect.x + ((val - scale.min) / Math.max(1e-9, scale.max - scale.min)) * rect.w;
	const zeroX = mapX(0);

	const gridGroup = createSvg(doc, "g", { class: "ne-chart-grid" });
	for (const tick of scale.ticks) {
		const x = mapX(tick);
		gridGroup.appendChild(
			createSvg(doc, "line", {
				x1: formatNumberFixed(x),
				y1: formatNumberFixed(rect.y),
				x2: formatNumberFixed(x),
				y2: formatNumberFixed(rect.y + rect.h),
				stroke: "#e5e7eb",
				"stroke-width": 1,
			})
		);
		gridGroup.appendChild(
			createSvg(
				doc,
				"text",
				{
					x: formatNumberFixed(x),
					y: formatNumberFixed(rect.y + rect.h + 15),
					"text-anchor": "middle",
					fill: "#6b7280",
					"font-size": 10,
					"font-family": FONT_FAMILY,
				},
				formatAxisTick(tick, isPercent)
			)
		);
	}
	gridGroup.appendChild(
		createSvg(doc, "line", {
			x1: formatNumberFixed(zeroX),
			y1: formatNumberFixed(rect.y),
			x2: formatNumberFixed(zeroX),
			y2: formatNumberFixed(rect.y + rect.h),
			stroke: "#9ca3af",
			"stroke-width": 1,
		})
	);
	svg.appendChild(gridGroup);

	const slotH = rect.h / catCount;
	const barGroup = createSvg(doc, "g", { class: "ne-chart-bars" });

	for (let c = 0; c < catCount; c += 1) {
		const slotTop = rect.y + c * slotH;
		const label = categories[c] ?? `${c + 1}`;
		barGroup.appendChild(
			createSvg(
				doc,
				"text",
				{
					x: formatNumberFixed(rect.x - 8),
					y: formatNumberFixed(slotTop + slotH / 2 + 4),
					"text-anchor": "end",
					fill: "#374151",
					"font-size": 10.5,
					"font-family": FONT_FAMILY,
				},
				truncateLabel(label, 14)
			)
		);

		if (isStacked) {
			const barH = Math.max(6, Math.min(28, slotH * 0.65));
			const y = slotTop + (slotH - barH) / 2;
			const catTotal = isPercent
				? plot.series.reduce((acc, s) => acc + Math.abs(s.values[c] ?? 0), 0) || 1
				: 1;
			let posAcc = 0;
			let negAcc = 0;

			for (const ser of plot.series) {
				const raw = ser.values[c] ?? 0;
				const v = raw / catTotal;
				const start = v >= 0 ? posAcc : negAcc + v;
				const end = v >= 0 ? posAcc + v : negAcc;
				if (v >= 0) {
					posAcc += v;
				} else {
					negAcc += v;
				}

				const x1 = mapX(start);
				const x2 = mapX(end);
				const rEl = createSvg(doc, "rect", {
					x: formatNumberFixed(Math.min(x1, x2)),
					y: formatNumberFixed(y),
					width: formatNumberFixed(Math.max(1, Math.abs(x2 - x1))),
					height: formatNumberFixed(barH),
					rx: 2,
					fill: ser.pointColors.get(c) ?? ser.color,
				});
				addTooltip(doc, rEl, `${ser.name} — ${label}: ${formatAxisTick(raw)}`);
				barGroup.appendChild(rEl);
			}
		} else {
			const seriesCount = Math.max(1, plot.series.length);
			const groupPad = slotH * 0.16;
			const usableH = slotH - groupPad * 2;
			const barH = Math.max(4, Math.min(24, (usableH / seriesCount) * 0.85));
			const totalClusterH = barH * seriesCount + Math.max(0, seriesCount - 1) * 2;
			let y = slotTop + (slotH - totalClusterH) / 2;

			for (const ser of plot.series) {
				const raw = ser.values[c] ?? 0;
				const xVal = mapX(raw);
				const rEl = createSvg(doc, "rect", {
					x: formatNumberFixed(Math.min(zeroX, xVal)),
					y: formatNumberFixed(y),
					width: formatNumberFixed(Math.max(1, Math.abs(xVal - zeroX))),
					height: formatNumberFixed(barH),
					rx: 2,
					fill: ser.pointColors.get(c) ?? ser.color,
				});
				addTooltip(doc, rEl, `${ser.name} — ${label}: ${formatAxisTick(raw)}`);
				barGroup.appendChild(rEl);
				y += barH + 2;
			}
		}
	}

	svg.appendChild(barGroup);
}

function renderExtendedSpecialChart(
	doc: Document,
	svg: SVGSVGElement,
	plot: ParsedChartPlot,
	categories: readonly string[],
	theme: OfficeThemeColors,
	rect: PlotRect
): void {
	const ser = plot.series[0];
	if (!ser) {
		return;
	}
	const values = ser.values;
	const count = Math.max(categories.length, values.length);
	if (count === 0) {
		return;
	}
	const palette = getChartColorPalette(theme);

	if (plot.type === "funnel") {
		const maxAbs = Math.max(1e-9, ...values.map((v) => Math.abs(v)));
		const rowH = rect.h / count;
		const group = createSvg(doc, "g", { class: "ne-chart-funnel" });
		for (let i = 0; i < count; i += 1) {
			const v = Math.abs(values[i] ?? 0);
			const label = categories[i] ?? `Stage ${i + 1}`;
			const barW = Math.max(24, (v / maxAbs) * rect.w * 0.85);
			const x = rect.x + (rect.w - barW) / 2;
			const y = rect.y + i * rowH + 3;
			const h = Math.max(12, rowH - 6);
			const color = palette[i % palette.length] ?? ser.color;
			const rEl = createSvg(doc, "rect", {
				x: formatNumberFixed(x),
				y: formatNumberFixed(y),
				width: formatNumberFixed(barW),
				height: formatNumberFixed(h),
				rx: 4,
				fill: color,
			});
			addTooltip(doc, rEl, `${label}: ${formatAxisTick(v)}`);
			group.appendChild(rEl);
			group.appendChild(
				createSvg(
					doc,
					"text",
					{
						x: formatNumberFixed(rect.x + rect.w / 2),
						y: formatNumberFixed(y + h / 2 + 4),
						"text-anchor": "middle",
						fill: getContrastTextColor(color),
						"font-size": 11,
						"font-weight": 600,
						"font-family": FONT_FAMILY,
					},
					`${truncateLabel(label, 14)}: ${formatAxisTick(v)}`
				)
			);
		}
		svg.appendChild(group);
		return;
	}

	if (plot.type === "treemap") {
		const positive = values.map((v) => Math.max(0.01, Math.abs(v)));
		const total = positive.reduce((a, b) => a + b, 0) || 1;
		const group = createSvg(doc, "g", { class: "ne-chart-treemap" });
		const rows = Math.max(1, Math.ceil(Math.sqrt(count / 2)));
		const perRow = Math.ceil(count / rows);

		let idx = 0;
		let curY = rect.y;
		for (let r = 0; r < rows && idx < count; r += 1) {
			const rowIndices: number[] = [];
			let rowSum = 0;
			for (let k = 0; k < perRow && idx < count; k += 1) {
				rowIndices.push(idx);
				rowSum += positive[idx] ?? 0;
				idx += 1;
			}
			const rowH =
				r === rows - 1
					? rect.y + rect.h - curY
					: Math.max(24, (rowSum / total) * rect.h);
			let curX = rect.x;
			for (const itemIdx of rowIndices) {
				const itemVal = positive[itemIdx] ?? 0;
				const itemW = Math.max(16, (itemVal / Math.max(1e-9, rowSum)) * rect.w);
				const color = palette[itemIdx % palette.length] ?? ser.color;
				const label = categories[itemIdx] ?? `Tile ${itemIdx + 1}`;
				const tile = createSvg(doc, "rect", {
					x: formatNumberFixed(curX),
					y: formatNumberFixed(curY),
					width: formatNumberFixed(Math.max(1, itemW - 2)),
					height: formatNumberFixed(Math.max(1, rowH - 2)),
					rx: 3,
					fill: color,
					stroke: "#ffffff",
					"stroke-width": 1.5,
				});
				addTooltip(doc, tile, `${label}: ${formatAxisTick(values[itemIdx] ?? 0)}`);
				group.appendChild(tile);
				if (itemW > 36 && rowH > 20) {
					group.appendChild(
						createSvg(
							doc,
							"text",
							{
								x: formatNumberFixed(curX + itemW / 2),
								y: formatNumberFixed(curY + rowH / 2 + 4),
								"text-anchor": "middle",
								fill: getContrastTextColor(color),
								"font-size": 10.5,
								"font-weight": 600,
								"font-family": FONT_FAMILY,
							},
							truncateLabel(label, Math.max(4, Math.floor(itemW / 8)))
						)
					);
				}
				curX += itemW;
			}
			curY += rowH;
		}
		svg.appendChild(group);
		return;
	}

	if (plot.type === "waterfall") {
		let running = 0;
		const segments: Array<{ start: number; end: number; delta: number; label: string }> = [];
		let minV = 0;
		let maxV = 0;
		for (let i = 0; i < count; i += 1) {
			const delta = values[i] ?? 0;
			const start = running;
			const end = running + delta;
			running = end;
			minV = Math.min(minV, start, end);
			maxV = Math.max(maxV, start, end);
			segments.push({ start, end, delta, label: categories[i] ?? `${i + 1}` });
		}
		const scale = computeNiceScale(minV, maxV, 5);
		const mapY = (v: number): number =>
			rect.y + rect.h - ((v - scale.min) / Math.max(1e-9, scale.max - scale.min)) * rect.h;

		const group = createSvg(doc, "g", { class: "ne-chart-waterfall" });
		for (const tick of scale.ticks) {
			const y = mapY(tick);
			group.appendChild(
				createSvg(doc, "line", {
					x1: formatNumberFixed(rect.x),
					y1: formatNumberFixed(y),
					x2: formatNumberFixed(rect.x + rect.w),
					y2: formatNumberFixed(y),
					stroke: "#e5e7eb",
					"stroke-width": 1,
				})
			);
			group.appendChild(
				createSvg(
					doc,
					"text",
					{
						x: formatNumberFixed(rect.x - 8),
						y: formatNumberFixed(y + 4),
						"text-anchor": "end",
						fill: "#6b7280",
						"font-size": 10,
						"font-family": FONT_FAMILY,
					},
					formatAxisTick(tick)
				)
			);
		}

		const slotW = rect.w / count;
		const barW = Math.max(12, Math.min(44, slotW * 0.62));
		for (let i = 0; i < segments.length; i += 1) {
			const seg = segments[i];
			if (!seg) {
				continue;
			}
			const x = rect.x + i * slotW + (slotW - barW) / 2;
			const yTop = mapY(Math.max(seg.start, seg.end));
			const yBot = mapY(Math.min(seg.start, seg.end));
			const color = seg.delta >= 0 ? theme.accent1 : theme.accent2;
			const bar = createSvg(doc, "rect", {
				x: formatNumberFixed(x),
				y: formatNumberFixed(yTop),
				width: formatNumberFixed(barW),
				height: formatNumberFixed(Math.max(2, yBot - yTop)),
				rx: 2,
				fill: color,
			});
			addTooltip(
				doc,
				bar,
				`${seg.label}: ${seg.delta >= 0 ? "+" : ""}${formatAxisTick(seg.delta)} (total ${formatAxisTick(seg.end)})`
			);
			group.appendChild(bar);
			if (i < segments.length - 1) {
				const nextX = rect.x + (i + 1) * slotW + (slotW - barW) / 2;
				const connY = mapY(seg.end);
				group.appendChild(
					createSvg(doc, "line", {
						x1: formatNumberFixed(x + barW),
						y1: formatNumberFixed(connY),
						x2: formatNumberFixed(nextX),
						y2: formatNumberFixed(connY),
						stroke: "#9ca3af",
						"stroke-dasharray": "3 2",
						"stroke-width": 1,
					})
				);
			}
			group.appendChild(
				createSvg(
					doc,
					"text",
					{
						x: formatNumberFixed(x + barW / 2),
						y: formatNumberFixed(rect.y + rect.h + 15),
						"text-anchor": "middle",
						fill: "#4b5563",
						"font-size": 10,
						"font-family": FONT_FAMILY,
					},
					truncateLabel(seg.label, 10)
				)
			);
		}
		svg.appendChild(group);
		return;
	}

	// Default cx fallback (including boxWhisker summary bars): crisp horizontal bar summary
	renderHorizontalBarChart(doc, svg, { ...plot, type: "bar", grouping: "clustered" }, categories, rect);
}

function computePlotYExtent(plot: ParsedChartPlot, catCount: number): { min: number; max: number } {
	if (plot.grouping === "percentStacked") {
		const hasNegative = plot.series.some((ser) => ser.values.some((v) => v < 0));
		return { min: hasNegative ? -1 : 0, max: 1 };
	}
	if (plot.grouping === "stacked") {
		let min = 0;
		let max = 0;
		for (let c = 0; c < catCount; c += 1) {
			let posSum = 0;
			let negSum = 0;
			for (const ser of plot.series) {
				const v = ser.values[c] ?? 0;
				if (v >= 0) {
					posSum += v;
				} else {
					negSum += v;
				}
			}
			max = Math.max(max, posSum);
			min = Math.min(min, negSum);
		}
		return { min, max };
	}

	let min = 0;
	let max = 0;
	for (const ser of plot.series) {
		for (const v of ser.values) {
			if (v < min) {
				min = v;
			}
			if (v > max) {
				max = v;
			}
		}
	}
	return { min, max };
}

/**
 * Renders one or more Cartesian category plots (Column, Line, Area, and Combo Bar+Line overlays)
 * onto a shared plot area with clean gridlines, axes, and optional secondary Y-axis.
 */
function renderCartesianComboPlots(
	doc: Document,
	svg: SVGSVGElement,
	plots: readonly ParsedChartPlot[],
	categories: readonly string[],
	rect: PlotRect
): void {
	const catCount = Math.max(
		categories.length,
		...plots.flatMap((p) => p.series.map((s) => s.values.length))
	);
	if (catCount === 0) {
		return;
	}

	// Detect whether any secondary plot uses a distinct Y-axis ID (dual-axis combo chart).
	const primaryAxisKey = plots[0]?.axisIds[1] ?? plots[0]?.axisIds.join(",") ?? "";
	const primaryPlots: ParsedChartPlot[] = [];
	const secondaryPlots: ParsedChartPlot[] = [];

	for (const p of plots) {
		const key = p.axisIds[1] ?? p.axisIds.join(",") ?? "";
		if (
			plots.length > 1 &&
			primaryAxisKey.length > 0 &&
			key.length > 0 &&
			key !== primaryAxisKey
		) {
			secondaryPlots.push(p);
		} else {
			primaryPlots.push(p);
		}
	}

	const primaryPercent = primaryPlots.every((p) => p.grouping === "percentStacked");
	const primaryExtent = primaryPlots.reduce(
		(acc, p) => {
			const e = computePlotYExtent(p, catCount);
			return { min: Math.min(acc.min, e.min), max: Math.max(acc.max, e.max) };
		},
		{ min: 0, max: 0 }
	);
	const primaryScale = primaryPercent
		? percentScale(primaryExtent.min)
		: computeNiceScale(primaryExtent.min, primaryExtent.max, 5);

	const secondaryPercent = secondaryPlots.every((p) => p.grouping === "percentStacked");
	const secondaryScale =
		secondaryPlots.length > 0
			? (() => {
					const ext = secondaryPlots.reduce(
						(acc, p) => {
							const e = computePlotYExtent(p, catCount);
							return { min: Math.min(acc.min, e.min), max: Math.max(acc.max, e.max) };
						},
						{ min: 0, max: 0 }
					);
					return secondaryPercent ? percentScale(ext.min) : computeNiceScale(ext.min, ext.max, 5);
				})()
			: null;

	const makeMapY = (scale: AxisScale) => (val: number): number =>
		rect.y +
		rect.h -
		((val - scale.min) / Math.max(1e-9, scale.max - scale.min)) * rect.h;

	const mapPrimaryY = makeMapY(primaryScale);
	const mapSecondaryY = secondaryScale ? makeMapY(secondaryScale) : mapPrimaryY;

	// 1. Gridlines + Y-axis labels
	const gridGroup = createSvg(doc, "g", { class: "ne-chart-grid" });
	for (const tick of primaryScale.ticks) {
		const y = mapPrimaryY(tick);
		gridGroup.appendChild(
			createSvg(doc, "line", {
				x1: formatNumberFixed(rect.x),
				y1: formatNumberFixed(y),
				x2: formatNumberFixed(rect.x + rect.w),
				y2: formatNumberFixed(y),
				stroke: "#e5e7eb",
				"stroke-width": 1,
			})
		);
		gridGroup.appendChild(
			createSvg(
				doc,
				"text",
				{
					x: formatNumberFixed(rect.x - 8),
					y: formatNumberFixed(y + 4),
					"text-anchor": "end",
					fill: "#6b7280",
					"font-size": 10,
					"font-family": FONT_FAMILY,
				},
				formatAxisTick(tick, primaryPercent)
			)
		);
	}

	if (secondaryScale) {
		for (const tick of secondaryScale.ticks) {
			const y = mapSecondaryY(tick);
			gridGroup.appendChild(
				createSvg(
					doc,
					"text",
					{
						x: formatNumberFixed(rect.x + rect.w + 8),
						y: formatNumberFixed(y + 4),
						"text-anchor": "start",
						fill: "#6b7280",
						"font-size": 10,
						"font-family": FONT_FAMILY,
					},
					formatAxisTick(tick, secondaryPercent)
				)
			);
		}
	}

	const zeroY = mapPrimaryY(0);
	gridGroup.appendChild(
		createSvg(doc, "line", {
			x1: formatNumberFixed(rect.x),
			y1: formatNumberFixed(zeroY),
			x2: formatNumberFixed(rect.x + rect.w),
			y2: formatNumberFixed(zeroY),
			stroke: "#9ca3af",
			"stroke-width": 1,
		})
	);
	svg.appendChild(gridGroup);

	// 2. X-axis category labels
	const slotW = rect.w / catCount;
	const labelStep = Math.max(1, Math.ceil(catCount / 10));
	const xAxisGroup = createSvg(doc, "g", { class: "ne-chart-xaxis" });
	for (let c = 0; c < catCount; c += labelStep) {
		const cx = rect.x + c * slotW + slotW / 2;
		xAxisGroup.appendChild(
			createSvg(
				doc,
				"text",
				{
					x: formatNumberFixed(cx),
					y: formatNumberFixed(rect.y + rect.h + 16),
					"text-anchor": "middle",
					fill: "#4b5563",
					"font-size": 10.5,
					"font-family": FONT_FAMILY,
				},
				truncateLabel(categories[c] ?? `${c + 1}`, Math.max(6, Math.floor(slotW / 7)))
			)
		);
	}
	svg.appendChild(xAxisGroup);

	// 3. Render layers in clean z-order: areas -> columns -> lines
	const zOrder = (type: OoxmlChartPlotType): number => {
		if (type === "area") {
			return 0;
		}
		if (type === "column" || type === "bar") {
			return 1;
		}
		return 2;
	};

	const orderedPlots = [...plots].sort((a, b) => zOrder(a.type) - zOrder(b.type));

	for (const plot of orderedPlots) {
		const isSecondary = secondaryPlots.includes(plot);
		const mapY = isSecondary ? mapSecondaryY : mapPrimaryY;
		const plotZeroY = mapY(0);

		if (plot.type === "column" || plot.type === "bar") {
			const isStacked =
				plot.grouping === "stacked" || plot.grouping === "percentStacked";
			const isPercent = plot.grouping === "percentStacked";
			const barGroup = createSvg(doc, "g", { class: "ne-chart-columns" });

			for (let c = 0; c < catCount; c += 1) {
				const slotLeft = rect.x + c * slotW;
				const catLabel = categories[c] ?? `${c + 1}`;

				if (isStacked) {
					const barW = Math.max(8, Math.min(44, slotW * 0.6));
					const x = slotLeft + (slotW - barW) / 2;
					const catTotal = isPercent
						? plot.series.reduce((acc, s) => acc + Math.abs(s.values[c] ?? 0), 0) || 1
						: 1;
					let posAcc = 0;
					let negAcc = 0;

					for (const ser of plot.series) {
						const raw = ser.values[c] ?? 0;
						const v = raw / catTotal;
						const yStart = v >= 0 ? posAcc : negAcc + v;
						const yEnd = v >= 0 ? posAcc + v : negAcc;
						if (v >= 0) {
							posAcc += v;
						} else {
							negAcc += v;
						}
						const topY = mapY(yEnd);
						const botY = mapY(yStart);
						const rEl = createSvg(doc, "rect", {
							x: formatNumberFixed(x),
							y: formatNumberFixed(Math.min(topY, botY)),
							width: formatNumberFixed(barW),
							height: formatNumberFixed(Math.max(1, Math.abs(botY - topY))),
							rx: 2,
							fill: ser.pointColors.get(c) ?? ser.color,
						});
						addTooltip(doc, rEl, `${ser.name} — ${catLabel}: ${formatAxisTick(raw)}`);
						barGroup.appendChild(rEl);
					}
				} else {
					const serCount = Math.max(1, plot.series.length);
					const clusterPad = slotW * 0.16;
					const usableW = slotW - clusterPad * 2;
					const gap = serCount > 1 ? 2 : 0;
					const barW = Math.max(
						4,
						Math.min(36, (usableW - gap * (serCount - 1)) / serCount)
					);
					const totalW = barW * serCount + gap * (serCount - 1);
					let x = slotLeft + (slotW - totalW) / 2;

					for (const ser of plot.series) {
						const raw = ser.values[c] ?? 0;
						const valY = mapY(raw);
						const topY = Math.min(valY, plotZeroY);
						const h = Math.max(1, Math.abs(plotZeroY - valY));
						const rEl = createSvg(doc, "rect", {
							x: formatNumberFixed(x),
							y: formatNumberFixed(topY),
							width: formatNumberFixed(barW),
							height: formatNumberFixed(h),
							rx: 2,
							fill: ser.pointColors.get(c) ?? ser.color,
						});
						addTooltip(doc, rEl, `${ser.name} — ${catLabel}: ${formatAxisTick(raw)}`);
						barGroup.appendChild(rEl);
						x += barW + gap;
					}
				}
			}

			svg.appendChild(barGroup);
		} else if (plot.type === "area" || plot.type === "line") {
			const isArea = plot.type === "area";
			const isStacked =
				plot.grouping === "stacked" || plot.grouping === "percentStacked";
			const isPercent = plot.grouping === "percentStacked";
			const lineGroup = createSvg(doc, "g", {
				class: isArea ? "ne-chart-areas" : "ne-chart-lines",
			});

			const prevTop = Array<number>(catCount).fill(0);
			const negativeTop = isPercent ? Array<number>(catCount).fill(0) : undefined;

			for (const ser of plot.series) {
				const topPts: Array<{ x: number; y: number; raw: number; cat: string }> = [];
				const basePts: Array<{ x: number; y: number }> = [];

				for (let c = 0; c < catCount; c += 1) {
					const raw = ser.values[c] ?? 0;
					const catTotal = isPercent
						? plot.series.reduce((acc, s) => acc + Math.abs(s.values[c] ?? 0), 0) || 1
						: 1;
					const v = raw / catTotal;
					const stack = negativeTop && v < 0 ? negativeTop : prevTop;
					const baseVal = isStacked ? (stack[c] ?? 0) : 0;
					const topVal = baseVal + v;
					if (isStacked) {
						stack[c] = topVal;
					}
					const x = rect.x + c * slotW + slotW / 2;
					topPts.push({ x, y: mapY(topVal), raw, cat: categories[c] ?? `${c + 1}` });
					basePts.push({ x, y: mapY(baseVal) });
				}

				if (topPts.length === 0) {
					continue;
				}

				const lineD = ser.smooth ? buildSmoothPath(topPts) : buildLinearPath(topPts);

				if (isArea && topPts.length > 1) {
					const reversedBase = [...basePts]
						.reverse()
						.map((p) => `L ${formatNumberFixed(p.x)} ${formatNumberFixed(p.y)}`)
						.join(" ");
					lineGroup.appendChild(
						createSvg(doc, "path", {
							d: `${lineD} ${reversedBase} Z`,
							fill: ser.color,
							"fill-opacity": 0.22,
							stroke: "none",
						})
					);
				}

				lineGroup.appendChild(
					createSvg(doc, "path", {
						d: lineD,
						fill: "none",
						stroke: ser.color,
						"stroke-width": 2.4,
						"stroke-linecap": "round",
						"stroke-linejoin": "round",
					})
				);

				if (ser.showMarkers !== false || topPts.length === 1) {
					for (const pt of topPts) {
						const marker = createSvg(doc, "circle", {
							cx: formatNumberFixed(pt.x),
							cy: formatNumberFixed(pt.y),
							r: 3.8,
							fill: ser.color,
							stroke: "#ffffff",
							"stroke-width": 1.4,
						});
						addTooltip(
							doc,
							marker,
							`${ser.name} — ${pt.cat}: ${formatAxisTick(pt.raw)}`
						);
						lineGroup.appendChild(marker);
					}
				}
			}

			svg.appendChild(lineGroup);
		}
	}
}

/**
 * Renders a `ParsedChartModel` into a crisp, responsive vector `<svg class="ne-chart ne-preserve-color">`.
 */
export function renderParsedChartToSvg(
	model: ParsedChartModel,
	options?: ChartRenderOptions
): SVGSVGElement {
	const doc = resolveDocument(options?.doc);
	const theme = options?.theme ?? DEFAULT_OFFICE_THEME_COLORS;
	const width = options?.width ?? DEFAULT_WIDTH;
	const height = options?.height ?? DEFAULT_HEIGHT;

	const svg = createSvg(doc, "svg", {
		viewBox: `0 0 ${width} ${height}`,
		class: "ne-chart ne-preserve-color",
		role: "img",
		"aria-label": model.title || "Chart",
	});

	// Clean white card canvas inside SVG
	svg.appendChild(
		createSvg(doc, "rect", {
			x: 0,
			y: 0,
			width,
			height,
			rx: 6,
			fill: "#ffffff",
			stroke: "#e5e7eb",
			"stroke-width": 1,
		})
	);

	const hasTitle = model.title.trim().length > 0;
	if (hasTitle) {
		svg.appendChild(
			createSvg(
				doc,
				"text",
				{
					x: formatNumberFixed(width / 2),
					y: 26,
					"text-anchor": "middle",
					fill: "#111827",
					"font-size": 15,
					"font-weight": 600,
					"font-family": FONT_FAMILY,
					class: "ne-chart-title",
				},
				truncateLabel(model.title, 64)
			)
		);
	}

	const primaryPlot = model.plots[0];
	if (!primaryPlot) {
		return svg;
	}

	// Determine effective legend items & position
	const effectiveLegendPos: LegendPosition =
		model.legendPosition !== "none"
			? model.legendPosition
			: model.plots.flatMap((p) => p.series).length > 1 ||
				  primaryPlot.type === "pie" ||
				  primaryPlot.type === "doughnut"
				? "b"
				: "none";

	const isSinglePlot = model.plots.length === 1;
	let legendItems: LegendItem[] = model.plots.flatMap((p) =>
		p.series.map((s) => ({ label: s.name, color: s.color }))
	);

	if (isSinglePlot && (primaryPlot.type === "pie" || primaryPlot.type === "doughnut")) {
		const rect = computePlotRect(width, height, hasTitle, effectiveLegendPos, false, 24);
		legendItems = renderPieOrDoughnut(doc, svg, primaryPlot, model.categories, theme, rect);
	} else if (isSinglePlot && (primaryPlot.type === "scatter" || primaryPlot.type === "bubble")) {
		const rect = computePlotRect(width, height, hasTitle, effectiveLegendPos);
		renderScatterOrBubble(doc, svg, primaryPlot, rect);
	} else if (isSinglePlot && primaryPlot.type === "radar") {
		const rect = computePlotRect(width, height, hasTitle, effectiveLegendPos, false, 32);
		renderRadarChart(doc, svg, primaryPlot, model.categories, rect);
	} else if (isSinglePlot && primaryPlot.type === "bar") {
		const rect = computePlotRect(width, height, hasTitle, effectiveLegendPos, false, 96);
		renderHorizontalBarChart(doc, svg, primaryPlot, model.categories, rect);
	} else if (
		isSinglePlot &&
		(primaryPlot.type === "waterfall" ||
			primaryPlot.type === "funnel" ||
			primaryPlot.type === "treemap" ||
			primaryPlot.type === "boxWhisker" ||
			primaryPlot.type === "cxFallback")
	) {
		const leftPad =
			primaryPlot.type === "boxWhisker" || primaryPlot.type === "cxFallback" ? 96 : 58;
		const rect = computePlotRect(width, height, hasTitle, effectiveLegendPos, false, leftPad);
		renderExtendedSpecialChart(doc, svg, primaryPlot, model.categories, theme, rect);
	} else {
		// Single or combo Cartesian category plots (column + line + area)
		const primaryKey = primaryPlot.axisIds[1] ?? primaryPlot.axisIds.join(",") ?? "";
		const hasSecondaryAxis =
			model.plots.length > 1 &&
			primaryKey.length > 0 &&
			model.plots.some((p) => {
				const k = p.axisIds[1] ?? p.axisIds.join(",") ?? "";
				return k.length > 0 && k !== primaryKey;
			});
		const rect = computePlotRect(width, height, hasTitle, effectiveLegendPos, hasSecondaryAxis);
		renderCartesianComboPlots(doc, svg, model.plots, model.categories, rect);
	}

	renderLegend(
		doc,
		svg,
		legendItems,
		effectiveLegendPos,
		width,
		height,
		hasTitle ? 44 : 22
	);

	return svg;
}

/**
 * Parses OOXML chart XML (`<c:chartSpace>` or `<cx:chartSpace>`) and renders it directly
 * to a vector `<svg class="ne-chart ne-preserve-color">` DOM element.
 */
export function renderOoxmlChartToSvg(
	chartXml: string,
	options?: ChartRenderOptions
): SVGSVGElement | null {
	const theme = options?.theme ?? DEFAULT_OFFICE_THEME_COLORS;
	const model = parseOoxmlChart(chartXml, theme);
	if (!model) {
		return null;
	}
	return renderParsedChartToSvg(model, { ...options, theme });
}
