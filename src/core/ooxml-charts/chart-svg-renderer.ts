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
	getAttr,
	getDirectChildren,
	getFirstChild,
	getLocalName,
	numF,
	parseXml,
	resolveDocument,
	svgLine,
	svgText,
} from "./xml-utils";

export type OoxmlChartPlotType =
	| "bar" | "column" | "line" | "area" | "pie" | "doughnut" | "scatter" | "bubble"
	| "radar" | "waterfall" | "funnel" | "treemap" | "boxWhisker" | "cxFallback";
export type ChartGrouping = "clustered" | "stacked" | "percentStacked" | "standard";
export type LegendPosition = "r" | "b" | "t" | "l" | "tr" | "none";

export interface ParsedChartSeries {
	name: string; categories: string[]; values: number[]; xValues?: number[]; bubbleSizes?: number[];
	color: string; pointColors: Map<number, string>; smooth?: boolean; showMarkers?: boolean;
}
export interface ParsedChartPlot {
	type: OoxmlChartPlotType; grouping: ChartGrouping; barDir?: "col" | "bar";
	holeSizePct?: number; scatterStyle?: string; axisIds: string[]; series: ParsedChartSeries[];
}
export interface ParsedChartModel {
	isExtended: boolean; title: string; legendPosition: LegendPosition;
	plots: ParsedChartPlot[]; categories: string[];
}
export interface ChartRenderOptions { theme?: OfficeThemeColors; doc?: Document; width?: number; height?: number; }

interface AxisScale { min: number; max: number; ticks: number[]; }
interface LegendItem { label: string; color: string; }
interface PlotRect { x: number; y: number; w: number; h: number; }

const LEGEND_POSITIONS = new Set<string>(["r", "b", "t", "l", "tr"]);
const addTooltip = (doc: Document, el: SVGElement, text: string): void => { el.appendChild(createSvg(doc, "title", undefined, text)); };
const truncate = (s: string, max: number): string => { const c = s.trim(); return c.length <= max ? c : `${c.slice(0, Math.max(1, max - 1))}…`; };

function extractRichText(el: Element | null): string {
	if (!el) return "";
	const ps = findAllDescendants(el, "p");
	if (ps.length > 0) {
		const lines = ps.map((p) => findAllDescendants(p, "t").map((t) => t.textContent ?? "").join("")).filter((l) => l.trim());
		if (lines.length > 0) return lines.join(" ").trim();
	}
	const allT = findAllDescendants(el, "t");
	if (allT.length > 0) return allT.map((t) => t.textContent ?? "").join("").trim();
	return findAllDescendants(el, "v").map((v) => v.textContent ?? "").join(" ").trim();
}

function extractPoints(container: Element | null, checkVChild = true): string[] {
	if (!container) return [];
	const pts = getDirectChildren(container, "pt");
	if (pts.length === 0) return [];
	const byIdx = new Map<number, string>();
	let maxIdx = -1;
	pts.forEach((pt, i) => {
		const rawIdx = getAttr(pt, "idx");
		const parsed = rawIdx !== null ? Number.parseInt(rawIdx, 10) : i;
		const idx = Number.isFinite(parsed) && parsed >= 0 ? parsed : i;
		const val = (checkVChild ? getFirstChild(pt, "v")?.textContent : undefined) ?? pt.textContent ?? "";
		byIdx.set(idx, val.trim());
		if (idx > maxIdx) maxIdx = idx;
	});
	return Array.from({ length: maxIdx + 1 }, (_, i) => byIdx.get(i) ?? "");
}

function extractCategories(catEl: Element | null): string[] {
	if (!catEl) return [];
	const multi = findFirstDescendant(catEl, "multiLvlStrCache");
	if (multi) {
		const lvls = getDirectChildren(multi, "lvl").map((l) => extractPoints(l));
		const count = Math.max(0, ...lvls.map((a) => a.length));
		if (count > 0) {
			return Array.from({ length: count }, (_, i) => {
				const parts: string[] = [];
				for (let l = lvls.length - 1; l >= 0; l -= 1) { const v = lvls[l]?.[i]?.trim(); if (v) parts.push(v); }
				return parts.join(" / ");
			});
		}
	}
	const cache = findFirstDescendant(catEl, "strCache") ?? findFirstDescendant(catEl, "strLit")
		?? findFirstDescendant(catEl, "numCache") ?? findFirstDescendant(catEl, "numLit");
	return extractPoints(cache);
}

function extractNums(valEl: Element | null): number[] {
	if (!valEl) return [];
	const cache = findFirstDescendant(valEl, "numCache") ?? findFirstDescendant(valEl, "numLit")
		?? findFirstDescendant(valEl, "strCache") ?? findFirstDescendant(valEl, "strLit");
	return extractPoints(cache).map((r) => { const n = Number.parseFloat(r); return Number.isFinite(n) ? n : 0; });
}

function extractSpPrColor(spPr: Element | null, theme: OfficeThemeColors, preferStroke = false): string | null {
	if (!spPr) return null;
	const fill = (): string | null => {
		const sf = getFirstChild(spPr, "solidFill");
		if (sf) return resolveDrawingColorElement(sf, theme)?.css ?? null;
		const gf = getFirstChild(spPr, "gradFill");
		return gf ? (resolveDrawingColorElement(findFirstDescendant(gf, "gs"), theme)?.css ?? null) : null;
	};
	const stroke = (): string | null => {
		const ln = getFirstChild(spPr, "ln");
		return ln ? (resolveDrawingColorElement(getFirstChild(ln, "solidFill"), theme)?.css ?? null) : null;
	};
	return preferStroke ? (stroke() ?? fill()) : (fill() ?? stroke());
}

function parseLegendPos(el: Element | null, attrName: string, childName?: string): LegendPosition {
	if (!el) return "none";
	const raw = getAttr((childName ? getFirstChild(el, childName) : null) ?? el, attrName) ?? (childName ? "r" : "");
	return LEGEND_POSITIONS.has(raw) ? (raw as LegendPosition) : "b";
}

function parseStandardChart(root: Element, theme: OfficeThemeColors): ParsedChartModel | null {
	const chartEl = getFirstChild(root, "chart") ?? findFirstDescendant(root, "chart");
	const plotArea = chartEl ? getFirstChild(chartEl, "plotArea") : null;
	if (!chartEl || !plotArea) return null;

	const title = extractRichText(getFirstChild(chartEl, "title"));
	const legendPosition = parseLegendPos(getFirstChild(chartEl, "legend"), "val", "legendPos");
	const palette = getChartColorPalette(theme);
	const plots: ParsedChartPlot[] = [];
	let sharedCategories: string[] = [];
	let serIdx = 0;

	for (const child of getDirectChildren(plotArea)) {
		const tag = getLocalName(child);
		let plotType: OoxmlChartPlotType | null = null;
		let barDir: "col" | "bar" | undefined, holeSizePct: number | undefined, scatterStyle: string | undefined;

		if (tag === "barChart" || tag === "bar3DChart") {
			barDir = getAttr(getFirstChild(child, "barDir") ?? child, "val") === "bar" ? "bar" : "col";
			plotType = barDir === "bar" ? "bar" : "column";
		} else if (tag === "lineChart" || tag === "line3DChart") plotType = "line";
		else if (tag === "areaChart" || tag === "area3DChart") plotType = "area";
		else if (tag === "pieChart" || tag === "pie3DChart" || tag === "ofPieChart") plotType = "pie";
		else if (tag === "doughnutChart") {
			plotType = "doughnut";
			const hv = Number.parseFloat(getAttr(getFirstChild(child, "holeSize") ?? child, "val") ?? "50");
			holeSizePct = Number.isFinite(hv) ? Math.max(10, Math.min(85, hv)) : 50;
		} else if (tag === "scatterChart") {
			plotType = "scatter";
			scatterStyle = getAttr(getFirstChild(child, "scatterStyle") ?? child, "val") ?? "marker";
		} else if (tag === "bubbleChart") plotType = "bubble";
		else if (tag === "radarChart") plotType = "radar";
		if (!plotType) continue;

		const rawGrp = getAttr(getFirstChild(child, "grouping") ?? child, "val");
		const grouping: ChartGrouping = rawGrp === "stacked" || rawGrp === "percentStacked" || rawGrp === "clustered" ? rawGrp : "standard";
		const axisIds = getDirectChildren(child, "axId").map((ax) => getAttr(ax, "val") ?? "").filter(Boolean);
		const series: ParsedChartSeries[] = [];

		for (const serEl of getDirectChildren(child, "ser")) {
			const tx = getFirstChild(serEl, "tx");
			const strCache = tx ? findFirstDescendant(tx, "strCache") : null;
			const name = (tx ? getFirstChild(tx, "v")?.textContent?.trim() : "")
				|| (strCache ? extractPoints(strCache).filter(Boolean).join(" ").trim() : "")
				|| extractRichText(tx) || `Series ${serIdx + 1}`;
			const color = extractSpPrColor(getFirstChild(serEl, "spPr"), theme, plotType === "line" || plotType === "radar")
				?? palette[serIdx % palette.length] ?? theme.accent1;
			const pointColors = new Map<number, string>();
			for (const dPt of getDirectChildren(serEl, "dPt")) {
				const idx = Number.parseInt(getAttr(getFirstChild(dPt, "idx") ?? dPt, "val") ?? "-1", 10);
				const c = extractSpPrColor(getFirstChild(dPt, "spPr"), theme, false);
				if (idx >= 0 && c) pointColors.set(idx, c);
			}
			const smVal = getAttr(getFirstChild(serEl, "smooth") ?? serEl, "val");
			const mSym = getFirstChild(getFirstChild(serEl, "marker") ?? serEl, "symbol");
			const isXY = plotType === "scatter" || plotType === "bubble";
			const categories = isXY ? [] : extractCategories(getFirstChild(serEl, "cat"));
			const values = extractNums(getFirstChild(serEl, isXY ? "yVal" : "val"));
			if (!isXY && categories.length > sharedCategories.length) sharedCategories = categories;

			series.push({
				name, categories, values,
				xValues: isXY ? extractNums(getFirstChild(serEl, "xVal")) : undefined,
				bubbleSizes: plotType === "bubble" ? extractNums(getFirstChild(serEl, "bubbleSize")) : undefined,
				color, pointColors,
				smooth: smVal === "1" || smVal === "true",
				showMarkers: mSym ? getAttr(mSym, "val") !== "none" : true,
			});
			serIdx += 1;
		}
		if (series.length > 0) plots.push({ type: plotType, grouping, barDir, holeSizePct, scatterStyle, axisIds, series });
	}
	if (plots.length === 0) return null;
	if (sharedCategories.length === 0) {
		const maxLen = Math.max(0, ...plots.flatMap((p) => p.series.map((s) => s.values.length)));
		sharedCategories = Array.from({ length: maxLen }, (_, i) => `${i + 1}`);
	}
	return { isExtended: false, title, legendPosition, plots, categories: sharedCategories };
}

function parseExtendedChart(root: Element, theme: OfficeThemeColors): ParsedChartModel | null {
	const dataEl = getFirstChild(root, "chartData") ?? findFirstDescendant(root, "chartData");
	const dataById = new Map<string, { categories: string[]; values: number[] }>();
	if (dataEl) {
		for (const d of getDirectChildren(dataEl, "data")) {
			const id = getAttr(d, "id") ?? String(dataById.size);
			const strDim = getDirectChildren(d, "strDim").find((x) => getAttr(x, "type") === "cat") ?? getFirstChild(d, "strDim");
			const numDim = getDirectChildren(d, "numDim").find((x) => getAttr(x, "type") === "val") ?? getFirstChild(d, "numDim");
			const categories = extractPoints(strDim ? (getFirstChild(strDim, "lvl") ?? strDim) : null, false);
			const values = extractPoints(numDim ? (getFirstChild(numDim, "lvl") ?? numDim) : null, false).map((v) => { const n = Number.parseFloat(v); return Number.isFinite(n) ? n : 0; });
			dataById.set(id, { categories, values });
		}
	}
	const chartEl = getFirstChild(root, "chart") ?? findFirstDescendant(root, "chart");
	const title = extractRichText(chartEl ? getFirstChild(chartEl, "title") : null);
	const legendPosition = parseLegendPos(chartEl ? getFirstChild(chartEl, "legend") : null, "pos");
	const palette = getChartColorPalette(theme);
	const dataValues = Array.from(dataById.values());
	let detectedType: OoxmlChartPlotType = "cxFallback";
	const series: ParsedChartSeries[] = [];
	let sharedCategories: string[] = [];

	(chartEl ? findAllDescendants(chartEl, "series") : []).forEach((serEl, i) => {
		const lid = (getAttr(serEl, "layoutId") ?? "").toLowerCase();
		if (lid === "waterfall" || lid === "funnel") detectedType = lid;
		else if (lid === "treemap" || lid === "sunburst") detectedType = "treemap";
		else if (lid === "boxwhisker") detectedType = "boxWhisker";

		const did = getAttr(getFirstChild(serEl, "dataId") ?? serEl, "val");
		const data = (did !== null ? dataById.get(did) : undefined) ?? dataValues[i] ?? dataValues[0];
		const cats = data?.categories ?? [], vals = data?.values ?? [];
		if (cats.length > sharedCategories.length) sharedCategories = cats;
		series.push({
			name: extractRichText(getFirstChild(serEl, "tx")) || `Series ${i + 1}`,
			categories: cats, values: vals,
			color: extractSpPrColor(getFirstChild(serEl, "spPr"), theme, false) ?? palette[i % palette.length] ?? theme.accent1,
			pointColors: new Map(),
		});
	});
	if (series.length === 0 && dataValues[0]) {
		sharedCategories = dataValues[0].categories;
		series.push({ name: title || "Data", categories: dataValues[0].categories, values: dataValues[0].values, color: palette[0] ?? theme.accent1, pointColors: new Map() });
	}
	if (series.length === 0) return null;
	if (sharedCategories.length === 0) {
		sharedCategories = Array.from({ length: Math.max(0, ...series.map((s) => s.values.length)) }, (_, i) => `${i + 1}`);
	}
	return { isExtended: true, title, legendPosition, plots: [{ type: detectedType, grouping: "standard", axisIds: [], series }], categories: sharedCategories };
}

export function parseOoxmlChart(chartXml: string, theme: OfficeThemeColors = DEFAULT_OFFICE_THEME_COLORS): ParsedChartModel | null {
	const doc = parseXml(chartXml);
	const root = doc?.documentElement;
	if (!root) return null;
	const isExt = (root.namespaceURI ?? "").includes("chartex") || root.nodeName.startsWith("cx:") || findFirstDescendant(root, "chartData") !== null;
	return isExt ? parseExtendedChart(root, theme) : parseStandardChart(root, theme);
}

function computeNiceScale(rawMin: number, rawMax: number, targetTicks = 5): AxisScale {
	let min = Number.isFinite(rawMin) ? rawMin : 0, max = Number.isFinite(rawMax) ? rawMax : 10;
	if (min === max) {
		if (max === 0) max = 10;
		else if (max > 0) { min = 0; max *= 1.2; }
		else { max = 0; min *= 1.2; }
	}
	const rough = (max - min) / Math.max(2, targetTicks);
	const mag = Math.pow(10, Math.floor(Math.log10(rough)));
	const res = rough / mag;
	const step = (res <= 1.5 ? 1 : res <= 3 ? 2 : res <= 7 ? 5 : 10) * mag;
	const niceMin = Math.floor(min / step) * step, niceMax = Math.ceil(max / step) * step;
	const steps = Math.min(12, Math.round((niceMax - niceMin) / step));
	const ticks = Array.from({ length: steps + 1 }, (_, i) => {
		const v = niceMin + i * step;
		return Math.abs(v) < step * 1e-9 ? 0 : v;
	});
	return { min: niceMin, max: niceMax, ticks };
}

const percentScale = (min: number, max: number): AxisScale => ({
	min, max, ticks: Array.from({ length: Math.round((max - min) * 4) + 1 }, (_, i) => min + i / 4),
});

function formatTick(v: number, isPercent = false): string {
	if (isPercent) return `${Math.round(v * 100)}%`;
	const a = Math.abs(v);
	if (a >= 1e9) return `${numF(v / 1e9, 1)}B`;
	if (a >= 1e6) return `${numF(v / 1e6, 1)}M`;
	if (a >= 1e4) return `${numF(v / 1e3, 1)}K`;
	return numF(v, a >= 10 ? 0 : 2);
}

function buildPath(pts: ReadonlyArray<{ x: number; y: number }>, smooth = false): string {
	if (pts.length === 0) return "";
	if (!smooth || pts.length <= 2) return pts.map((p, i) => `${i === 0 ? "M" : "L"} ${numF(p.x)} ${numF(p.y)}`).join(" ");
	const first = pts[0];
	if (!first) return "";
	const cmds = [`M ${numF(first.x)} ${numF(first.y)}`];
	for (let i = 0; i < pts.length - 1; i += 1) {
		const p0 = pts[Math.max(0, i - 1)] ?? first, p1 = pts[i] ?? first;
		const p2 = pts[i + 1] ?? p1, p3 = pts[Math.min(pts.length - 1, i + 2)] ?? p2;
		cmds.push(`C ${numF(p1.x + (p2.x - p0.x) / 6)} ${numF(p1.y + (p2.y - p0.y) / 6)}, ${numF(p2.x - (p3.x - p1.x) / 6)} ${numF(p2.y - (p3.y - p1.y) / 6)}, ${numF(p2.x)} ${numF(p2.y)}`);
	}
	return cmds.join(" ");
}

function computePlotExtent(plot: ParsedChartPlot, catCount: number): { min: number; max: number } {
	if (plot.grouping === "percentStacked") {
		const hasNeg = plot.series.some((s) => s.values.some((v) => v < 0));
		const hasPos = plot.series.some((s) => s.values.some((v) => v > 0));
		return { min: hasNeg ? -1 : 0, max: hasNeg && !hasPos ? 0 : 1 };
	}
	let min = 0, max = 0;
	if (plot.grouping === "stacked") {
		for (let c = 0; c < catCount; c += 1) {
			let pos = 0, neg = 0;
			for (const s of plot.series) { const v = s.values[c] ?? 0; if (v >= 0) pos += v; else neg += v; }
			if (pos > max) max = pos;
			if (neg < min) min = neg;
		}
		return { min, max };
	}
	for (const s of plot.series) for (const v of s.values) { if (v < min) min = v; if (v > max) max = v; }
	return { min, max };
}

function computePlotRect(w: number, h: number, hasTitle: boolean, legendPos: LegendPosition, hasRightAxis = false, leftOverride?: number): PlotRect {
	const top = (hasTitle ? 44 : 22) + (legendPos === "t" ? 24 : 0);
	const bottom = legendPos === "b" || legendPos === "l" ? 68 : 44;
	const left = leftOverride ?? 58;
	const right = (legendPos === "r" || legendPos === "tr" ? 148 : 24) + (hasRightAxis ? 46 : 0);
	return { x: left, y: top, w: Math.max(120, w - left - right), h: Math.max(100, h - top - bottom) };
}

function renderLegend(doc: Document, svg: SVGSVGElement, items: readonly LegendItem[], pos: LegendPosition, w: number, h: number, topY: number): void {
	if (pos === "none" || items.length === 0) return;
	const g = createSvg(doc, "g", { class: "ne-chart-legend" });
	if (pos === "r" || pos === "tr") {
		const sx = w - 134;
		items.slice(0, 12).forEach((item, i) => {
			const y = topY + 12 + i * 18;
			g.appendChild(createSvg(doc, "rect", { x: numF(sx), y: numF(y - 8), width: 10, height: 10, rx: 2, fill: item.color }));
			g.appendChild(svgText(doc, sx + 15, y + 1, truncate(item.label, 16), { fill: "#374151", "font-size": 11 }));
		});
	} else {
		const y = pos === "t" ? topY + 6 : h - 14;
		const visible = items.slice(0, 8);
		const itemW = Math.min(130, Math.floor((w - 48) / Math.max(1, visible.length)));
		let x = (w - itemW * visible.length) / 2;
		for (const item of visible) {
			g.appendChild(createSvg(doc, "rect", { x: numF(x), y: numF(y - 9), width: 10, height: 10, rx: 2, fill: item.color }));
			g.appendChild(svgText(doc, x + 14, y, truncate(item.label, 14), { fill: "#374151", "font-size": 11 }));
			x += itemW;
		}
	}
	svg.appendChild(g);
}

function renderPie(doc: Document, svg: SVGSVGElement, plot: ParsedChartPlot, categories: readonly string[], theme: OfficeThemeColors, rect: PlotRect): LegendItem[] {
	const ser = plot.series[0];
	if (!ser) return [];
	const palette = getChartColorPalette(theme);
	const vals = ser.values.map((v) => Math.max(0, v));
	const total = vals.reduce((a, b) => a + b, 0);
	const cx = rect.x + rect.w / 2, cy = rect.y + rect.h / 2;
	const outerR = Math.max(40, Math.min(rect.w, rect.h) * 0.43);
	const innerR = plot.type === "doughnut" ? outerR * ((plot.holeSizePct ?? 50) / 100) : 0;
	const g = createSvg(doc, "g", { class: "ne-chart-pie" });
	const legend: LegendItem[] = [];

	if (total <= 0) {
		g.appendChild(createSvg(doc, "circle", { cx: numF(cx), cy: numF(cy), r: numF(outerR), fill: "#e5e7eb" }));
		svg.appendChild(g);
		return legend;
	}
	let angle = -Math.PI / 2;
	for (let i = 0; i < vals.length; i += 1) {
		const val = vals[i] ?? 0;
		const label = ser.categories[i] || categories[i] || `Item ${i + 1}`;
		const color = ser.pointColors.get(i) ?? palette[i % palette.length] ?? theme.accent1;
		legend.push({ label, color });
		if (val <= 0) continue;
		const frac = val / total, sweep = frac * Math.PI * 2, pct = `${Math.round(frac * 100)}%`;
		if (frac >= 0.9999) {
			const cEl = createSvg(doc, "circle", { cx: numF(cx), cy: numF(cy), r: numF(outerR), fill: color, stroke: "#ffffff", "stroke-width": 1.5 });
			addTooltip(doc, cEl, `${label}: ${formatTick(val)} (${pct})`);
			g.appendChild(cEl);
			if (innerR > 0) g.appendChild(createSvg(doc, "circle", { cx: numF(cx), cy: numF(cy), r: numF(innerR), fill: "#ffffff" }));
			g.appendChild(svgText(doc, cx, cy - (outerR + innerR) / 2 + 4, pct, { "text-anchor": "middle", fill: getContrastTextColor(color), "font-size": 11, "font-weight": 600 }));
			break;
		}
		const a0 = angle, a1 = angle + sweep, large = sweep > Math.PI ? 1 : 0;
		const x1 = cx + outerR * Math.cos(a0), y1 = cy + outerR * Math.sin(a0);
		const x2 = cx + outerR * Math.cos(a1), y2 = cy + outerR * Math.sin(a1);
		const d = innerR > 0
			? `M ${numF(x1)} ${numF(y1)} A ${numF(outerR)} ${numF(outerR)} 0 ${large} 1 ${numF(x2)} ${numF(y2)} L ${numF(cx + innerR * Math.cos(a1))} ${numF(cy + innerR * Math.sin(a1))} A ${numF(innerR)} ${numF(innerR)} 0 ${large} 0 ${numF(cx + innerR * Math.cos(a0))} ${numF(cy + innerR * Math.sin(a0))} Z`
			: `M ${numF(cx)} ${numF(cy)} L ${numF(x1)} ${numF(y1)} A ${numF(outerR)} ${numF(outerR)} 0 ${large} 1 ${numF(x2)} ${numF(y2)} Z`;
		const path = createSvg(doc, "path", { d, fill: color, stroke: "#ffffff", "stroke-width": 1.5 });
		addTooltip(doc, path, `${label}: ${formatTick(val)} (${pct})`);
		g.appendChild(path);
		if (frac >= 0.06) {
			const mid = a0 + sweep / 2, lr = innerR > 0 ? (outerR + innerR) / 2 : outerR * 0.65;
			g.appendChild(svgText(doc, cx + lr * Math.cos(mid), cy + lr * Math.sin(mid) + 4, pct, { "text-anchor": "middle", fill: getContrastTextColor(color), "font-size": 11, "font-weight": 600 }));
		}
		angle = a1;
	}
	svg.appendChild(g);
	return legend;
}

function renderScatter(doc: Document, svg: SVGSVGElement, plot: ParsedChartPlot, rect: PlotRect): void {
	const xs: number[] = [], ys: number[] = [], sizes: number[] = [];
	for (const s of plot.series) {
		const n = Math.max(s.xValues?.length ?? 0, s.values.length);
		for (let i = 0; i < n; i += 1) {
			xs.push(s.xValues?.[i] ?? i + 1); ys.push(s.values[i] ?? 0);
			if (s.bubbleSizes?.[i] !== undefined) sizes.push(Math.abs(s.bubbleSizes[i] ?? 1));
		}
	}
	const xS = computeNiceScale(Math.min(0, ...xs), Math.max(1, ...xs));
	const yS = computeNiceScale(Math.min(0, ...ys), Math.max(1, ...ys));
	const maxSize = Math.max(1, ...sizes);
	const mapX = (v: number): number => rect.x + ((v - xS.min) / Math.max(1e-9, xS.max - xS.min)) * rect.w;
	const mapY = (v: number): number => rect.y + rect.h - ((v - yS.min) / Math.max(1e-9, yS.max - yS.min)) * rect.h;

	const grid = createSvg(doc, "g", { class: "ne-chart-grid" });
	for (const t of yS.ticks) {
		const y = mapY(t);
		grid.appendChild(svgLine(doc, rect.x, y, rect.x + rect.w, y, { stroke: "#e5e7eb", "stroke-width": 1 }));
		grid.appendChild(svgText(doc, rect.x - 8, y + 4, formatTick(t), { "text-anchor": "end", fill: "#6b7280", "font-size": 10 }));
	}
	for (const t of xS.ticks) {
		const x = mapX(t);
		grid.appendChild(svgLine(doc, x, rect.y, x, rect.y + rect.h, { stroke: "#f3f4f6", "stroke-width": 1 }));
		grid.appendChild(svgText(doc, x, rect.y + rect.h + 16, formatTick(t), { "text-anchor": "middle", fill: "#6b7280", "font-size": 10 }));
	}
	grid.appendChild(svgLine(doc, rect.x, rect.y + rect.h, rect.x + rect.w, rect.y + rect.h, { stroke: "#9ca3af", "stroke-width": 1 }));
	grid.appendChild(svgLine(doc, rect.x, rect.y, rect.x, rect.y + rect.h, { stroke: "#9ca3af", "stroke-width": 1 }));
	svg.appendChild(grid);

	const g = createSvg(doc, "g", { class: "ne-chart-scatter" });
	const style = plot.scatterStyle ?? "marker";
	const drawLine = plot.type === "scatter" && (style.includes("line") || style.includes("smooth"));
	for (const s of plot.series) {
		const n = Math.max(s.xValues?.length ?? 0, s.values.length);
		const pts = Array.from({ length: n }, (_, i) => {
			const rx = s.xValues?.[i] ?? i + 1, ry = s.values[i] ?? 0;
			return { x: mapX(rx), y: mapY(ry), rx, ry, sz: s.bubbleSizes?.[i] };
		});
		if (drawLine && pts.length > 1) {
			g.appendChild(createSvg(doc, "path", { d: buildPath(pts, style.includes("smooth")), fill: "none", stroke: s.color, "stroke-width": 2 }));
		}
		for (const pt of pts) {
			const r = plot.type === "bubble" ? 5 + Math.sqrt(Math.max(0, pt.sz ?? 1) / maxSize) * 18 : 4.5;
			const c = createSvg(doc, "circle", {
				cx: numF(pt.x), cy: numF(pt.y), r: numF(r), fill: s.color,
				"fill-opacity": plot.type === "bubble" ? 0.55 : 0.9, stroke: plot.type === "bubble" ? s.color : "#ffffff", "stroke-width": 1.2,
			});
			addTooltip(doc, c, `${s.name}: (${formatTick(pt.rx)}, ${formatTick(pt.ry)}${pt.sz !== undefined ? `, size=${formatTick(pt.sz)}` : ""})`);
			g.appendChild(c);
		}
	}
	svg.appendChild(g);
}

function renderRadar(doc: Document, svg: SVGSVGElement, plot: ParsedChartPlot, categories: readonly string[], rect: PlotRect): void {
	const count = Math.max(3, categories.length, ...plot.series.map((s) => s.values.length));
	const maxV = Math.max(1, ...plot.series.flatMap((s) => s.values.map((v) => Math.max(0, v))));
	const cx = rect.x + rect.w / 2, cy = rect.y + rect.h / 2, rad = Math.max(40, Math.min(rect.w, rect.h) * 0.4);
	const g = createSvg(doc, "g", { class: "ne-chart-radar" });
	const ang = (i: number): number => -Math.PI / 2 + (i * Math.PI * 2) / count;

	for (let ring = 1; ring <= 4; ring += 1) {
		const r = (rad * ring) / 4;
		const pts = Array.from({ length: count }, (_, i) => ({ x: cx + r * Math.cos(ang(i)), y: cy + r * Math.sin(ang(i)) }));
		g.appendChild(createSvg(doc, "path", { d: `${buildPath(pts)} Z`, fill: "none", stroke: "#e5e7eb", "stroke-width": 1 }));
	}
	for (let i = 0; i < count; i += 1) {
		const a = ang(i);
		g.appendChild(svgLine(doc, cx, cy, cx + rad * Math.cos(a), cy + rad * Math.sin(a), { stroke: "#d1d5db", "stroke-width": 1 }));
		const anchor = Math.cos(a) > 0.25 ? "start" : Math.cos(a) < -0.25 ? "end" : "middle";
		g.appendChild(svgText(doc, cx + (rad + 16) * Math.cos(a), cy + (rad + 16) * Math.sin(a) + 4, truncate(categories[i] ?? `${i + 1}`, 12), { "text-anchor": anchor, fill: "#4b5563", "font-size": 10 }));
	}
	for (const s of plot.series) {
		const pts = Array.from({ length: count }, (_, i) => {
			const v = Math.max(0, s.values[i] ?? 0), r = (v / maxV) * rad, a = ang(i);
			return { x: cx + r * Math.cos(a), y: cy + r * Math.sin(a), v, cat: categories[i] ?? `${i + 1}` };
		});
		g.appendChild(createSvg(doc, "path", { d: `${buildPath(pts)} Z`, fill: s.color, "fill-opacity": 0.18, stroke: s.color, "stroke-width": 2 }));
		for (const pt of pts) {
			const dot = createSvg(doc, "circle", { cx: numF(pt.x), cy: numF(pt.y), r: 3.5, fill: s.color, stroke: "#ffffff", "stroke-width": 1 });
			addTooltip(doc, dot, `${s.name} — ${pt.cat}: ${formatTick(pt.v)}`);
			g.appendChild(dot);
		}
	}
	svg.appendChild(g);
}

function renderHorizontalBars(doc: Document, svg: SVGSVGElement, plot: ParsedChartPlot, categories: readonly string[], rect: PlotRect): void {
	const catCount = Math.max(categories.length, ...plot.series.map((s) => s.values.length));
	if (catCount === 0) return;
	const isStacked = plot.grouping === "stacked" || plot.grouping === "percentStacked";
	const isPercent = plot.grouping === "percentStacked";
	const ext = computePlotExtent(plot, catCount);
	const scale = isPercent ? percentScale(ext.min, ext.max) : computeNiceScale(ext.min, ext.max);
	const mapX = (v: number): number => rect.x + ((v - scale.min) / Math.max(1e-9, scale.max - scale.min)) * rect.w;
	const zeroX = mapX(0);

	const grid = createSvg(doc, "g", { class: "ne-chart-grid" });
	for (const t of scale.ticks) {
		const x = mapX(t);
		grid.appendChild(svgLine(doc, x, rect.y, x, rect.y + rect.h, { stroke: "#e5e7eb", "stroke-width": 1 }));
		grid.appendChild(svgText(doc, x, rect.y + rect.h + 15, formatTick(t, isPercent), { "text-anchor": "middle", fill: "#6b7280", "font-size": 10 }));
	}
	grid.appendChild(svgLine(doc, zeroX, rect.y, zeroX, rect.y + rect.h, { stroke: "#9ca3af", "stroke-width": 1 }));
	svg.appendChild(grid);

	const slotH = rect.h / catCount;
	const g = createSvg(doc, "g", { class: "ne-chart-bars" });
	for (let c = 0; c < catCount; c += 1) {
		const top = rect.y + c * slotH, label = categories[c] ?? `${c + 1}`;
		g.appendChild(svgText(doc, rect.x - 8, top + slotH / 2 + 4, truncate(label, 14), { "text-anchor": "end", fill: "#374151", "font-size": 10.5 }));
		if (isStacked) {
			const barH = Math.max(6, Math.min(28, slotH * 0.65)), y = top + (slotH - barH) / 2;
			const catTotal = isPercent ? plot.series.reduce((a, s) => a + Math.abs(s.values[c] ?? 0), 0) || 1 : 1;
			let pos = 0, neg = 0;
			for (const s of plot.series) {
				const raw = s.values[c] ?? 0, v = isPercent ? raw / catTotal : raw;
				const x1 = mapX(v >= 0 ? pos : neg + v), x2 = mapX(v >= 0 ? pos + v : neg);
				if (v >= 0) pos += v; else neg += v;
				const r = createSvg(doc, "rect", { x: numF(Math.min(x1, x2)), y: numF(y), width: numF(Math.max(1, Math.abs(x2 - x1))), height: numF(barH), rx: 2, fill: s.pointColors.get(c) ?? s.color });
				addTooltip(doc, r, `${s.name} — ${label}: ${formatTick(raw)}`);
				g.appendChild(r);
			}
		} else {
			const sc = Math.max(1, plot.series.length);
			const barH = Math.max(4, Math.min(24, ((slotH * 0.68) / sc) * 0.85));
			let y = top + (slotH - (barH * sc + Math.max(0, sc - 1) * 2)) / 2;
			for (const s of plot.series) {
				const raw = s.values[c] ?? 0, xv = mapX(raw);
				const r = createSvg(doc, "rect", { x: numF(Math.min(zeroX, xv)), y: numF(y), width: numF(Math.max(1, Math.abs(xv - zeroX))), height: numF(barH), rx: 2, fill: s.pointColors.get(c) ?? s.color });
				addTooltip(doc, r, `${s.name} — ${label}: ${formatTick(raw)}`);
				g.appendChild(r);
				y += barH + 2;
			}
		}
	}
	svg.appendChild(g);
}

function renderExtendedSpecial(doc: Document, svg: SVGSVGElement, plot: ParsedChartPlot, categories: readonly string[], theme: OfficeThemeColors, rect: PlotRect): void {
	const ser = plot.series[0];
	const count = ser ? Math.max(categories.length, ser.values.length) : 0;
	if (!ser || count === 0) return;
	const vals = ser.values, palette = getChartColorPalette(theme);

	if (plot.type === "funnel") {
		const maxAbs = Math.max(1e-9, ...vals.map((v) => Math.abs(v))), rowH = rect.h / count;
		const g = createSvg(doc, "g", { class: "ne-chart-funnel" });
		for (let i = 0; i < count; i += 1) {
			const v = Math.abs(vals[i] ?? 0), label = categories[i] ?? `Stage ${i + 1}`;
			const bw = Math.max(24, (v / maxAbs) * rect.w * 0.85), y = rect.y + i * rowH + 3, h = Math.max(12, rowH - 6);
			const color = palette[i % palette.length] ?? ser.color;
			const r = createSvg(doc, "rect", { x: numF(rect.x + (rect.w - bw) / 2), y: numF(y), width: numF(bw), height: numF(h), rx: 4, fill: color });
			addTooltip(doc, r, `${label}: ${formatTick(v)}`);
			g.appendChild(r);
			g.appendChild(svgText(doc, rect.x + rect.w / 2, y + h / 2 + 4, `${truncate(label, 14)}: ${formatTick(v)}`, { "text-anchor": "middle", fill: getContrastTextColor(color), "font-size": 11, "font-weight": 600 }));
		}
		svg.appendChild(g);
		return;
	}
	if (plot.type === "treemap") {
		const pos = vals.map((v) => Math.max(0.01, Math.abs(v))), total = pos.reduce((a, b) => a + b, 0) || 1;
		const g = createSvg(doc, "g", { class: "ne-chart-treemap" });
		const rows = Math.max(1, Math.ceil(Math.sqrt(count / 2))), perRow = Math.ceil(count / rows);
		let idx = 0, curY = rect.y;
		for (let r = 0; r < rows && idx < count; r += 1) {
			const idxs: number[] = [];
			let rowSum = 0;
			for (let k = 0; k < perRow && idx < count; k += 1) { idxs.push(idx); rowSum += pos[idx] ?? 0; idx += 1; }
			const rowH = r === rows - 1 ? rect.y + rect.h - curY : Math.max(24, (rowSum / total) * rect.h);
			let curX = rect.x;
			for (const j of idxs) {
				const itemW = Math.max(16, ((pos[j] ?? 0) / Math.max(1e-9, rowSum)) * rect.w);
				const color = palette[j % palette.length] ?? ser.color, label = categories[j] ?? `Tile ${j + 1}`;
				const tile = createSvg(doc, "rect", { x: numF(curX), y: numF(curY), width: numF(Math.max(1, itemW - 2)), height: numF(Math.max(1, rowH - 2)), rx: 3, fill: color, stroke: "#ffffff", "stroke-width": 1.5 });
				addTooltip(doc, tile, `${label}: ${formatTick(vals[j] ?? 0)}`);
				g.appendChild(tile);
				if (itemW > 36 && rowH > 20) g.appendChild(svgText(doc, curX + itemW / 2, curY + rowH / 2 + 4, truncate(label, Math.max(4, Math.floor(itemW / 8))), { "text-anchor": "middle", fill: getContrastTextColor(color), "font-size": 10.5, "font-weight": 600 }));
				curX += itemW;
			}
			curY += rowH;
		}
		svg.appendChild(g);
		return;
	}
	if (plot.type === "waterfall") {
		let running = 0, minV = 0, maxV = 0;
		const segs = Array.from({ length: count }, (_, i) => {
			const delta = vals[i] ?? 0, start = running, end = running + delta;
			running = end; minV = Math.min(minV, start, end); maxV = Math.max(maxV, start, end);
			return { start, end, delta, label: categories[i] ?? `${i + 1}` };
		});
		const scale = computeNiceScale(minV, maxV);
		const mapY = (v: number): number => rect.y + rect.h - ((v - scale.min) / Math.max(1e-9, scale.max - scale.min)) * rect.h;
		const g = createSvg(doc, "g", { class: "ne-chart-waterfall" });
		for (const t of scale.ticks) {
			const y = mapY(t);
			g.appendChild(svgLine(doc, rect.x, y, rect.x + rect.w, y, { stroke: "#e5e7eb", "stroke-width": 1 }));
			g.appendChild(svgText(doc, rect.x - 8, y + 4, formatTick(t), { "text-anchor": "end", fill: "#6b7280", "font-size": 10 }));
		}
		const slotW = rect.w / count, barW = Math.max(12, Math.min(44, slotW * 0.62));
		segs.forEach((seg, i) => {
			const x = rect.x + i * slotW + (slotW - barW) / 2, yTop = mapY(Math.max(seg.start, seg.end)), yBot = mapY(Math.min(seg.start, seg.end));
			const bar = createSvg(doc, "rect", { x: numF(x), y: numF(yTop), width: numF(barW), height: numF(Math.max(2, yBot - yTop)), rx: 2, fill: seg.delta >= 0 ? theme.accent1 : theme.accent2 });
			addTooltip(doc, bar, `${seg.label}: ${seg.delta >= 0 ? "+" : ""}${formatTick(seg.delta)} (total ${formatTick(seg.end)})`);
			g.appendChild(bar);
			if (i < segs.length - 1) {
				const cy = mapY(seg.end);
				g.appendChild(svgLine(doc, x + barW, cy, rect.x + (i + 1) * slotW + (slotW - barW) / 2, cy, { stroke: "#9ca3af", "stroke-dasharray": "3 2", "stroke-width": 1 }));
			}
			g.appendChild(svgText(doc, x + barW / 2, rect.y + rect.h + 15, truncate(seg.label, 10), { "text-anchor": "middle", fill: "#4b5563", "font-size": 10 }));
		});
		svg.appendChild(g);
		return;
	}
	renderHorizontalBars(doc, svg, { ...plot, type: "bar", grouping: "clustered" }, categories, rect);
}

function renderCartesianCombo(doc: Document, svg: SVGSVGElement, plots: readonly ParsedChartPlot[], categories: readonly string[], rect: PlotRect): void {
	const catCount = Math.max(categories.length, ...plots.flatMap((p) => p.series.map((s) => s.values.length)));
	if (catCount === 0) return;

	const axisKey = (p: ParsedChartPlot): string => p.axisIds[1] ?? p.axisIds.join(",") ?? "";
	const primaryKey = plots[0] ? axisKey(plots[0]) : "";
	const primaryPlots: ParsedChartPlot[] = [], secondaryPlots: ParsedChartPlot[] = [];
	for (const p of plots) {
		const k = axisKey(p);
		if (plots.length > 1 && primaryKey && k && k !== primaryKey) secondaryPlots.push(p); else primaryPlots.push(p);
	}
	const makeScale = (list: ParsedChartPlot[]): { scale: AxisScale; pct: boolean } => {
		const pct = list.every((p) => p.grouping === "percentStacked");
		const ext = list.reduce((a, p) => { const e = computePlotExtent(p, catCount); return { min: Math.min(a.min, e.min), max: Math.max(a.max, e.max) }; }, { min: 0, max: 0 });
		return { scale: pct ? percentScale(ext.min, ext.max) : computeNiceScale(ext.min, ext.max), pct };
	};
	const pri = makeScale(primaryPlots);
	const sec = secondaryPlots.length > 0 ? makeScale(secondaryPlots) : null;
	const makeMapY = (s: AxisScale) => (v: number): number => rect.y + rect.h - ((v - s.min) / Math.max(1e-9, s.max - s.min)) * rect.h;
	const mapPriY = makeMapY(pri.scale), mapSecY = sec ? makeMapY(sec.scale) : mapPriY;

	const grid = createSvg(doc, "g", { class: "ne-chart-grid" });
	for (const t of pri.scale.ticks) {
		const y = mapPriY(t);
		grid.appendChild(svgLine(doc, rect.x, y, rect.x + rect.w, y, { stroke: "#e5e7eb", "stroke-width": 1 }));
		grid.appendChild(svgText(doc, rect.x - 8, y + 4, formatTick(t, pri.pct), { "text-anchor": "end", fill: "#6b7280", "font-size": 10 }));
	}
	if (sec) {
		for (const t of sec.scale.ticks) grid.appendChild(svgText(doc, rect.x + rect.w + 8, mapSecY(t) + 4, formatTick(t, sec.pct), { "text-anchor": "start", fill: "#6b7280", "font-size": 10 }));
	}
	const zeroY = mapPriY(0);
	grid.appendChild(svgLine(doc, rect.x, zeroY, rect.x + rect.w, zeroY, { stroke: "#9ca3af", "stroke-width": 1 }));
	svg.appendChild(grid);

	const slotW = rect.w / catCount, labelStep = Math.max(1, Math.ceil(catCount / 10));
	const xAxis = createSvg(doc, "g", { class: "ne-chart-xaxis" });
	for (let c = 0; c < catCount; c += labelStep) {
		xAxis.appendChild(svgText(doc, rect.x + c * slotW + slotW / 2, rect.y + rect.h + 16, truncate(categories[c] ?? `${c + 1}`, Math.max(6, Math.floor(slotW / 7))), { "text-anchor": "middle", fill: "#4b5563", "font-size": 10.5 }));
	}
	svg.appendChild(xAxis);

	const zOrd = (t: OoxmlChartPlotType): number => (t === "area" ? 0 : t === "column" || t === "bar" ? 1 : 2);
	for (const plot of [...plots].sort((a, b) => zOrd(a.type) - zOrd(b.type))) {
		const mapY = secondaryPlots.includes(plot) ? mapSecY : mapPriY;
		const plotZeroY = mapY(0);
		const isStacked = plot.grouping === "stacked" || plot.grouping === "percentStacked";
		const isPercent = plot.grouping === "percentStacked";

		if (plot.type === "column" || plot.type === "bar") {
			const g = createSvg(doc, "g", { class: "ne-chart-columns" });
			for (let c = 0; c < catCount; c += 1) {
				const slotL = rect.x + c * slotW, cat = categories[c] ?? `${c + 1}`;
				if (isStacked) {
					const barW = Math.max(8, Math.min(44, slotW * 0.6)), x = slotL + (slotW - barW) / 2;
					const catTotal = isPercent ? plot.series.reduce((a, s) => a + Math.abs(s.values[c] ?? 0), 0) || 1 : 1;
					let pos = 0, neg = 0;
					for (const s of plot.series) {
						const raw = s.values[c] ?? 0, v = isPercent ? raw / catTotal : raw;
						const y1 = mapY(v >= 0 ? pos + v : neg), y2 = mapY(v >= 0 ? pos : neg + v);
						if (v >= 0) pos += v; else neg += v;
						const r = createSvg(doc, "rect", { x: numF(x), y: numF(Math.min(y1, y2)), width: numF(barW), height: numF(Math.max(1, Math.abs(y2 - y1))), rx: 2, fill: s.pointColors.get(c) ?? s.color });
						addTooltip(doc, r, `${s.name} — ${cat}: ${formatTick(raw)}`);
						g.appendChild(r);
					}
				} else {
					const sc = Math.max(1, plot.series.length), gap = sc > 1 ? 2 : 0;
					const barW = Math.max(4, Math.min(36, (slotW * 0.68 - gap * (sc - 1)) / sc));
					let x = slotL + (slotW - (barW * sc + gap * (sc - 1))) / 2;
					for (const s of plot.series) {
						const raw = s.values[c] ?? 0, vy = mapY(raw);
						const r = createSvg(doc, "rect", { x: numF(x), y: numF(Math.min(vy, plotZeroY)), width: numF(barW), height: numF(Math.max(1, Math.abs(plotZeroY - vy))), rx: 2, fill: s.pointColors.get(c) ?? s.color });
						addTooltip(doc, r, `${s.name} — ${cat}: ${formatTick(raw)}`);
						g.appendChild(r);
						x += barW + gap;
					}
				}
			}
			svg.appendChild(g);
		} else if (plot.type === "area" || plot.type === "line") {
			const isArea = plot.type === "area";
			const g = createSvg(doc, "g", { class: isArea ? "ne-chart-areas" : "ne-chart-lines" });
			const posStack = Array<number>(catCount).fill(0), negStack = Array<number>(catCount).fill(0);
			for (const s of plot.series) {
				const topPts: Array<{ x: number; y: number; raw: number; cat: string }> = [];
				const basePts: Array<{ x: number; y: number }> = [];
				for (let c = 0; c < catCount; c += 1) {
					const raw = s.values[c] ?? 0;
					const catTotal = isPercent ? plot.series.reduce((a, x) => a + Math.abs(x.values[c] ?? 0), 0) || 1 : 1;
					const v = isPercent ? raw / catTotal : raw;
					const stack = isPercent && v < 0 ? negStack : posStack;
					const baseV = isStacked ? (stack[c] ?? 0) : 0, topV = baseV + v;
					if (isStacked) stack[c] = topV;
					const x = rect.x + c * slotW + slotW / 2;
					topPts.push({ x, y: mapY(topV), raw, cat: categories[c] ?? `${c + 1}` });
					basePts.push({ x, y: mapY(baseV) });
				}
				if (topPts.length === 0) continue;
				const d = buildPath(topPts, s.smooth);
				if (isArea && topPts.length > 1) {
					const rev = [...basePts].reverse().map((p) => `L ${numF(p.x)} ${numF(p.y)}`).join(" ");
					g.appendChild(createSvg(doc, "path", { d: `${d} ${rev} Z`, fill: s.color, "fill-opacity": 0.22, stroke: "none" }));
				}
				g.appendChild(createSvg(doc, "path", { d, fill: "none", stroke: s.color, "stroke-width": 2.4, "stroke-linecap": "round", "stroke-linejoin": "round" }));
				if (s.showMarkers !== false || topPts.length === 1) {
					for (const pt of topPts) {
						const m = createSvg(doc, "circle", { cx: numF(pt.x), cy: numF(pt.y), r: 3.8, fill: s.color, stroke: "#ffffff", "stroke-width": 1.4 });
						addTooltip(doc, m, `${s.name} — ${pt.cat}: ${formatTick(pt.raw)}`);
						g.appendChild(m);
					}
				}
			}
			svg.appendChild(g);
		}
	}
}

export function renderParsedChartToSvg(model: ParsedChartModel, options?: ChartRenderOptions): SVGSVGElement {
	const doc = resolveDocument(options?.doc);
	const theme = options?.theme ?? DEFAULT_OFFICE_THEME_COLORS;
	const width = options?.width ?? 640, height = options?.height ?? 380;
	const svg = createSvg(doc, "svg", {
		viewBox: `0 0 ${width} ${height}`, class: "ne-chart ne-preserve-color", role: "img", "aria-label": model.title || "Chart",
	});
	svg.appendChild(createSvg(doc, "rect", { x: 0, y: 0, width, height, rx: 6, fill: "#ffffff", stroke: "#e5e7eb", "stroke-width": 1 }));

	const hasTitle = model.title.trim().length > 0;
	if (hasTitle) {
		svg.appendChild(svgText(doc, width / 2, 26, truncate(model.title, 64), { "text-anchor": "middle", fill: "#111827", "font-size": 15, "font-weight": 600, class: "ne-chart-title" }));
	}
	const primary = model.plots[0];
	if (!primary) return svg;

	const legendPos: LegendPosition = model.legendPosition !== "none"
		? model.legendPosition
		: model.plots.flatMap((p) => p.series).length > 1 || primary.type === "pie" || primary.type === "doughnut" ? "b" : "none";
	let legendItems: LegendItem[] = model.plots.flatMap((p) => p.series.map((s) => ({ label: s.name, color: s.color })));
	const single = model.plots.length === 1;

	if (single && (primary.type === "pie" || primary.type === "doughnut")) {
		legendItems = renderPie(doc, svg, primary, model.categories, theme, computePlotRect(width, height, hasTitle, legendPos, false, 24));
	} else if (single && (primary.type === "scatter" || primary.type === "bubble")) {
		renderScatter(doc, svg, primary, computePlotRect(width, height, hasTitle, legendPos));
	} else if (single && primary.type === "radar") {
		renderRadar(doc, svg, primary, model.categories, computePlotRect(width, height, hasTitle, legendPos, false, 32));
	} else if (single && primary.type === "bar") {
		renderHorizontalBars(doc, svg, primary, model.categories, computePlotRect(width, height, hasTitle, legendPos, false, 96));
	} else if (single && ["waterfall", "funnel", "treemap", "boxWhisker", "cxFallback"].includes(primary.type)) {
		const left = primary.type === "boxWhisker" || primary.type === "cxFallback" ? 96 : 58;
		renderExtendedSpecial(doc, svg, primary, model.categories, theme, computePlotRect(width, height, hasTitle, legendPos, false, left));
	} else {
		const pk = primary.axisIds[1] ?? primary.axisIds.join(",") ?? "";
		const hasSec = model.plots.length > 1 && Boolean(pk) && model.plots.some((p) => { const k = p.axisIds[1] ?? p.axisIds.join(",") ?? ""; return Boolean(k) && k !== pk; });
		renderCartesianCombo(doc, svg, model.plots, model.categories, computePlotRect(width, height, hasTitle, legendPos, hasSec));
	}
	renderLegend(doc, svg, legendItems, legendPos, width, height, hasTitle ? 44 : 22);
	return svg;
}

export function renderOoxmlChartToSvg(chartXml: string, options?: ChartRenderOptions): SVGSVGElement | null {
	const theme = options?.theme ?? DEFAULT_OFFICE_THEME_COLORS;
	const model = parseOoxmlChart(chartXml, theme);
	return model ? renderParsedChartToSvg(model, { ...options, theme }) : null;
}
