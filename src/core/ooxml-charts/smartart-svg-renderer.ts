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
	polyPath,
	resolveDocument,
	svgLine,
	svgText,
} from "./xml-utils";

export interface SmartArtGradientStop { offsetPct: number; color: string; alpha: number; }
export interface SmartArtFill { kind: "none" | "solid" | "gradient"; color?: string; alpha?: number; angleDeg?: number; stops?: SmartArtGradientStop[]; }
export interface SmartArtStroke { color: string; alpha: number; widthPx: number; dashArray?: string; }
export interface SmartArtTextRun { text: string; bold?: boolean; italic?: boolean; fontSizePt?: number; color?: string; }
export interface SmartArtTextParagraph { alignment: "left" | "center" | "right"; runs: SmartArtTextRun[]; }
export interface SmartArtShape {
	id: string; name: string; x: number; y: number; cx: number; cy: number;
	rotationDeg: number; flipH: boolean; flipV: boolean; preset: string;
	adjustments: Map<string, number>; fill: SmartArtFill; stroke: SmartArtStroke | null;
	paragraphs: SmartArtTextParagraph[];
}
export interface SmartArtDataNode { id: string; text: string; children: SmartArtDataNode[]; }
export interface SmartArtRenderOptions { theme?: OfficeThemeColors; doc?: Document; maxWidth?: number; padding?: number; }
export interface SmartArtInput extends SmartArtRenderOptions { drawingXml?: string | null; dataXml?: string | null; }

const EMU_PER_PX = 9525;
const DASH_MAP: Readonly<Record<string, string>> = {
	dash: "6 4", sysDash: "6 4", dot: "2 3", sysDot: "2 3", dashDot: "6 3 2 3", lgDash: "10 4",
};
const ROUND_RECT_PRESETS = new Set(["roundRect", "round2SameRect", "round1Rect", "flowChartAlternateProcess", "flowChartTerminator"]);
let gradientCounter = 0;

function numAttr(el: Element | null, name: string, fallback = 0): number {
	const raw = el ? getAttr(el, name) : null;
	const n = raw !== null ? Number.parseFloat(raw) : NaN;
	return Number.isFinite(n) ? n : fallback;
}

function parseShapeFill(spPr: Element | null, styleEl: Element | null, theme: OfficeThemeColors): SmartArtFill {
	if (spPr) {
		if (getFirstChild(spPr, "noFill")) return { kind: "none" };
		const solid = resolveDrawingColorElement(getFirstChild(spPr, "solidFill"), theme);
		if (solid) return { kind: "solid", color: solid.hex, alpha: solid.alpha };
		const grad = getFirstChild(spPr, "gradFill");
		if (grad) {
			const gsLst = getFirstChild(grad, "gsLst");
			const stops: SmartArtGradientStop[] = [];
			for (const gs of gsLst ? getDirectChildren(gsLst, "gs") : []) {
				const c = resolveDrawingColorElement(gs, theme);
				if (c) stops.push({ offsetPct: Math.max(0, Math.min(100, numAttr(gs, "pos", 0) / 1000)), color: c.hex, alpha: c.alpha });
			}
			stops.sort((a, b) => a.offsetPct - b.offsetPct);
			const lin = getFirstChild(grad, "lin");
			if (stops.length >= 2) return { kind: "gradient", angleDeg: lin ? numAttr(lin, "ang", 0) / 60000 : 0, stops };
			if (stops[0]) return { kind: "solid", color: stops[0].color, alpha: stops[0].alpha };
		}
	}
	const fillRef = styleEl ? getFirstChild(styleEl, "fillRef") : null;
	if (fillRef && numAttr(fillRef, "idx", 0) > 0) {
		const c = resolveDrawingColorElement(fillRef, theme);
		if (c) return { kind: "solid", color: c.hex, alpha: c.alpha };
	}
	return { kind: "none" };
}

function parseShapeStroke(spPr: Element | null, styleEl: Element | null, theme: OfficeThemeColors): SmartArtStroke | null {
	const ln = spPr ? getFirstChild(spPr, "ln") : null;
	if (ln) {
		if (getFirstChild(ln, "noFill")) return null;
		const c = resolveDrawingColorElement(getFirstChild(ln, "solidFill"), theme);
		if (c) {
			const dash = getFirstChild(ln, "prstDash");
			return {
				color: c.hex, alpha: c.alpha,
				widthPx: Math.max(0.75, numAttr(ln, "w", 12700) / 12700),
				dashArray: DASH_MAP[dash ? (getAttr(dash, "val") ?? "") : ""],
			};
		}
	}
	const lnRef = styleEl ? getFirstChild(styleEl, "lnRef") : null;
	if (lnRef && numAttr(lnRef, "idx", 0) > 0) {
		const c = resolveDrawingColorElement(lnRef, theme);
		if (c) return { color: c.hex, alpha: c.alpha, widthPx: 1.2 };
	}
	return null;
}

function parseTextBody(txBody: Element | null, styleEl: Element | null, theme: OfficeThemeColors): SmartArtTextParagraph[] {
	if (!txBody) return [];
	const defaultColor = styleEl ? resolveDrawingColorElement(getFirstChild(styleEl, "fontRef"), theme)?.hex : undefined;
	const paragraphs: SmartArtTextParagraph[] = [];
	for (const pEl of getDirectChildren(txBody, "p")) {
		const algn = getAttr(getFirstChild(pEl, "pPr") ?? pEl, "algn");
		const alignment: "left" | "center" | "right" = algn === "l" ? "left" : algn === "r" ? "right" : "center";
		const runs: SmartArtTextRun[] = [];
		for (const child of getDirectChildren(pEl)) {
			const tag = getLocalName(child);
			if (tag === "r" || tag === "fld") {
				const text = getFirstChild(child, "t")?.textContent ?? "";
				if (!text) continue;
				const rPr = getFirstChild(child, "rPr");
				const sz = numAttr(rPr, "sz", 0);
				const b = rPr ? getAttr(rPr, "b") : null;
				const it = rPr ? getAttr(rPr, "i") : null;
				runs.push({
					text,
					bold: b === "1" || b === "true",
					italic: it === "1" || it === "true",
					fontSizePt: sz > 0 ? sz / 100 : undefined,
					color: resolveDrawingColorElement(rPr ? getFirstChild(rPr, "solidFill") : null, theme)?.hex ?? defaultColor,
				});
			} else if (tag === "br") runs.push({ text: "\n" });
		}
		if (runs.length > 0) paragraphs.push({ alignment, runs });
	}
	return paragraphs;
}

interface GroupTx { ox: number; oy: number; sx: number; sy: number; }

function collectShapes(container: Element, theme: OfficeThemeColors, tx: GroupTx, out: SmartArtShape[]): void {
	for (const child of getDirectChildren(container)) {
		const tag = getLocalName(child);
		if (tag === "grpSp") {
			const xfrm = getFirstChild(getFirstChild(child, "grpSpPr") ?? child, "xfrm");
			let nextTx = tx;
			if (xfrm) {
				const off = getFirstChild(xfrm, "off"), ext = getFirstChild(xfrm, "ext");
				const chOff = getFirstChild(xfrm, "chOff"), chExt = getFirstChild(xfrm, "chExt");
				const ex = numAttr(ext, "cx", 0), ey = numAttr(ext, "cy", 0);
				const cex = numAttr(chExt, "cx", ex || 1), cey = numAttr(chExt, "cy", ey || 1);
				const sx = cex > 0 && ex > 0 ? ex / cex : 1, sy = cey > 0 && ey > 0 ? ey / cey : 1;
				nextTx = {
					ox: tx.ox + (numAttr(off, "x", 0) - numAttr(chOff, "x", 0) * sx) * tx.sx,
					oy: tx.oy + (numAttr(off, "y", 0) - numAttr(chOff, "y", 0) * sy) * tx.sy,
					sx: tx.sx * sx, sy: tx.sy * sy,
				};
			}
			collectShapes(child, theme, nextTx, out);
			continue;
		}
		if (tag !== "sp" && tag !== "cxnSp") continue;
		const spPr = getFirstChild(child, "spPr");
		const xfrm = spPr ? getFirstChild(spPr, "xfrm") : null;
		if (!xfrm) continue;
		const off = getFirstChild(xfrm, "off"), ext = getFirstChild(xfrm, "ext");
		const cx = numAttr(ext, "cx", 0) * tx.sx, cy = numAttr(ext, "cy", 0) * tx.sy;
		if (cx <= 0 && cy <= 0) continue;

		const nv = getFirstChild(child, "nvSpPr") ?? getFirstChild(child, "nvCxnSpPr");
		const cNvPr = nv ? getFirstChild(nv, "cNvPr") : null;
		const id = (cNvPr ? getAttr(cNvPr, "id") : null) ?? String(out.length + 1);
		const name = (cNvPr ? getAttr(cNvPr, "name") : null) ?? `Shape ${id}`;
		const prstGeom = spPr ? getFirstChild(spPr, "prstGeom") : null;
		const preset = (prstGeom ? getAttr(prstGeom, "prst") : null) ?? (tag === "cxnSp" ? "line" : "rect");
		const adjustments = new Map<string, number>();
		const avLst = prstGeom ? getFirstChild(prstGeom, "avLst") : null;
		if (avLst) {
			for (const gd of getDirectChildren(avLst, "gd")) {
				const gn = getAttr(gd, "name"), m = /val\s+(-?\d+)/.exec(getAttr(gd, "fmla") ?? "");
				if (gn && m?.[1]) adjustments.set(gn, Number.parseInt(m[1], 10));
			}
		}
		const styleEl = getFirstChild(child, "style");
		const fill = parseShapeFill(spPr, styleEl, theme);
		const stroke = parseShapeStroke(spPr, styleEl, theme);
		const paragraphs = parseTextBody(getFirstChild(child, "txBody"), styleEl, theme);
		if (fill.kind === "none" && !stroke && paragraphs.length === 0) continue;

		out.push({
			id, name,
			x: tx.ox + numAttr(off, "x", 0) * tx.sx, y: tx.oy + numAttr(off, "y", 0) * tx.sy, cx, cy,
			rotationDeg: numAttr(xfrm, "rot", 0) / 60000,
			flipH: getAttr(xfrm, "flipH") === "1" || getAttr(xfrm, "flipH") === "true",
			flipV: getAttr(xfrm, "flipV") === "1" || getAttr(xfrm, "flipV") === "true",
			preset, adjustments, fill, stroke, paragraphs,
		});
	}
}

export function parseSmartArtDrawing(drawingXml: string, theme: OfficeThemeColors = DEFAULT_OFFICE_THEME_COLORS): SmartArtShape[] {
	const xmlDoc = parseXml(drawingXml);
	if (!xmlDoc?.documentElement) return [];
	const shapes: SmartArtShape[] = [];
	collectShapes(findFirstDescendant(xmlDoc.documentElement, "spTree") ?? xmlDoc.documentElement, theme, { ox: 0, oy: 0, sx: 1, sy: 1 }, shapes);
	return shapes;
}

function buildGeometry(
	doc: Document,
	shape: SmartArtShape,
	x: number, y: number, w: number, h: number,
	fillAttr: string, fillOpacity: number | undefined, stroke: SmartArtStroke | null
): SVGElement {
	const common: Record<string, string | number | undefined> = {
		fill: fillAttr,
		"fill-opacity": fillOpacity !== undefined && fillOpacity < 0.999 ? numF(fillOpacity, 3) : undefined,
		stroke: stroke ? stroke.color : "none",
		"stroke-opacity": stroke && stroke.alpha < 0.999 ? numF(stroke.alpha, 3) : undefined,
		"stroke-width": stroke ? numF(stroke.widthPx) : undefined,
		"stroke-dasharray": stroke?.dashArray,
		"stroke-linejoin": "round",
	};
	const p = shape.preset;
	if (p === "line" || p === "straightConnector1") {
		return svgLine(doc, x, y, x + w, y + h, {
			stroke: stroke?.color ?? (fillAttr !== "none" ? fillAttr : "#6b7280"),
			"stroke-width": numF(stroke?.widthPx ?? 1.5),
			"stroke-dasharray": stroke?.dashArray,
		});
	}
	if (p === "ellipse" || p === "flowChartConnector") {
		return createSvg(doc, "ellipse", { cx: numF(x + w / 2), cy: numF(y + h / 2), rx: numF(w / 2), ry: numF(h / 2), ...common });
	}
	if (p === "rect" || p === "flowChartProcess") {
		return createSvg(doc, "rect", { x: numF(x), y: numF(y), width: numF(w), height: numF(h), ...common });
	}
	if (ROUND_RECT_PRESETS.has(p)) {
		const adj = shape.adjustments.get("adj");
		const f = p === "flowChartTerminator" ? 0.5 : adj !== undefined ? Math.max(0, Math.min(0.5, adj / 100000)) : 0.16667;
		const r = numF(Math.min(w, h) * f);
		return createSvg(doc, "rect", { x: numF(x), y: numF(y), width: numF(w), height: numF(h), rx: r, ry: r, ...common });
	}

	let pts: Array<[number, number]> | null = null;
	if (p === "chevron" || p === "homePlate") {
		const adj = shape.adjustments.get("adj");
		const tip = adj !== undefined ? Math.min(w * 0.45, (adj / 100000) * Math.min(w, h)) : Math.min(w * 0.25, h * 0.45);
		pts = [[x, y], [x + w - tip, y], [x + w, y + h / 2], [x + w - tip, y + h], [x, y + h]];
		if (p === "chevron") pts.push([x + tip, y + h / 2]);
	} else if (p === "rightArrow" || p === "notchedRightArrow" || p === "leftArrow") {
		const hw = Math.min(w * 0.4, h * 0.55), pad = h * 0.22;
		pts = p === "leftArrow"
			? [[x + w, y + pad], [x + hw, y + pad], [x + hw, y], [x, y + h / 2], [x + hw, y + h], [x + hw, y + h - pad], [x + w, y + h - pad]]
			: [[x, y + pad], [x + w - hw, y + pad], [x + w - hw, y], [x + w, y + h / 2], [x + w - hw, y + h], [x + w - hw, y + h - pad], [x, y + h - pad]];
		if (p === "notchedRightArrow") pts.push([x + hw * 0.45, y + h / 2]);
	} else if (p === "downArrow" || p === "upArrow") {
		const hh = Math.min(h * 0.4, w * 0.55), pad = w * 0.22;
		pts = p === "downArrow"
			? [[x + pad, y], [x + w - pad, y], [x + w - pad, y + h - hh], [x + w, y + h - hh], [x + w / 2, y + h], [x, y + h - hh], [x + pad, y + h - hh]]
			: [[x + w / 2, y], [x + w, y + hh], [x + w - pad, y + hh], [x + w - pad, y + h], [x + pad, y + h], [x + pad, y + hh], [x, y + hh]];
	} else if (p === "diamond" || p === "flowChartDecision") {
		pts = [[x + w / 2, y], [x + w, y + h / 2], [x + w / 2, y + h], [x, y + h / 2]];
	} else if (p === "parallelogram" || p === "flowChartInputOutput") {
		const s = Math.min(w * 0.22, h * 0.4);
		pts = [[x + s, y], [x + w, y], [x + w - s, y + h], [x, y + h]];
	} else if (p === "hexagon" || p === "flowChartPreparation") {
		const ins = Math.min(w * 0.22, h * 0.45);
		pts = [[x + ins, y], [x + w - ins, y], [x + w, y + h / 2], [x + w - ins, y + h], [x + ins, y + h], [x, y + h / 2]];
	} else if (p === "triangle" || p === "flowChartExtract") {
		pts = [[x + w / 2, y], [x + w, y + h], [x, y + h]];
	} else if (p === "trapezoid" || p === "flowChartManualOperation") {
		const ins = Math.min(w * 0.18, h * 0.35);
		pts = [[x + ins, y], [x + w - ins, y], [x + w, y + h], [x, y + h]];
	}
	if (pts) return createSvg(doc, "path", { d: polyPath(pts), ...common });
	const r = numF(Math.min(w, h) * 0.08);
	return createSvg(doc, "rect", { x: numF(x), y: numF(y), width: numF(w), height: numF(h), rx: r, ry: r, ...common });
}

function charWidth(c: number, fontSize: number): number {
	return ((c >= 0xac00 && c <= 0xd7a3) || (c >= 0x4e00 && c <= 0x9fff) || (c >= 0x3000 && c <= 0x30ff) || (c >= 0xff00 && c <= 0xffef))
		? fontSize * 0.96 : fontSize * 0.56;
}

function measureWidth(text: string, fontSize: number): number {
	let w = 0;
	for (let i = 0; i < text.length; i += 1) w += charWidth(text.charCodeAt(i), fontSize);
	return w;
}

function wrapText(text: string, maxW: number, fontSize: number): string[] {
	const out: string[] = [];
	const usable = Math.max(fontSize * 2, maxW);
	for (const rawLine of text.split("\n")) {
		const trimmed = rawLine.trim();
		if (!trimmed) continue;
		let cur = "", curW = 0;
		for (const tok of trimmed.split(/(\s+)/)) {
			if (!tok) continue;
			const tw = measureWidth(tok, fontSize);
			if (cur.length > 0 && curW + tw > usable) {
				out.push(cur.trim());
				cur = tok.trimStart();
				curW = measureWidth(cur, fontSize);
			} else if (cur.length === 0 && tw > usable) {
				let piece = "", pw = 0;
				for (let i = 0; i < tok.length; i += 1) {
					const cw = charWidth(tok.charCodeAt(i), fontSize);
					if (piece.length > 0 && pw + cw > usable) { out.push(piece); piece = tok[i] ?? ""; pw = cw; }
					else { piece += tok[i] ?? ""; pw += cw; }
				}
				cur = piece; curW = pw;
			} else { cur += tok; curW += tw; }
		}
		if (cur.trim()) out.push(cur.trim());
	}
	return out;
}

function renderShapeText(
	doc: Document, parent: SVGElement, shape: SmartArtShape,
	x: number, y: number, w: number, h: number, scaleRatio: number
): void {
	if (shape.paragraphs.length === 0) return;
	const fallbackColor = shape.fill.kind === "solid" && shape.fill.color
		? getContrastTextColor(shape.fill.color)
		: shape.fill.kind === "gradient" && shape.fill.stops?.[0]
			? getContrastTextColor(shape.fill.stops[0].color) : "#1f2937";
	const padX = shape.preset === "chevron" || shape.preset === "homePlate" ? Math.min(w * 0.22, 22) : Math.min(w * 0.1, 10);
	const usableW = Math.max(24, w - padX * 2);
	const lines: Array<{ text: string; alignment: "left" | "center" | "right"; fontSize: number; bold: boolean; italic: boolean; color: string }> = [];

	for (const para of shape.paragraphs) {
		const joined = para.runs.map((r) => r.text).join("").trim();
		if (!joined) continue;
		const first = para.runs[0];
		const fontSize = Math.max(9, Math.min(18, (first?.fontSizePt ?? 12) * 1.15 * scaleRatio));
		for (const line of wrapText(joined, usableW, fontSize)) {
			lines.push({ text: line, alignment: para.alignment, fontSize, bold: Boolean(first?.bold), italic: Boolean(first?.italic), color: first?.color ?? fallbackColor });
		}
	}
	if (lines.length === 0) return;
	const totalH = lines.reduce((sum, l) => sum + l.fontSize * 1.28, 0);
	let curY = y + (h - totalH) / 2;
	for (const line of lines) {
		const anchor = line.alignment === "left" ? "start" : line.alignment === "right" ? "end" : "middle";
		const tx = line.alignment === "left" ? x + padX : line.alignment === "right" ? x + w - padX : x + w / 2;
		parent.appendChild(svgText(doc, tx, curY + line.fontSize * 0.92, line.text, {
			"text-anchor": anchor, fill: line.color, "font-size": numF(line.fontSize, 1),
			"font-weight": line.bold ? 700 : 500, "font-style": line.italic ? "italic" : undefined,
		}));
		curY += line.fontSize * 1.28;
	}
}

export function renderSmartArtDrawingToSvg(drawingXml: string, options?: SmartArtRenderOptions): SVGSVGElement | null {
	const theme = options?.theme ?? DEFAULT_OFFICE_THEME_COLORS;
	const shapes = parseSmartArtDrawing(drawingXml, theme);
	if (shapes.length === 0) return null;

	const doc = resolveDocument(options?.doc);
	const maxWidth = options?.maxWidth ?? 640, padding = options?.padding ?? 16;
	let minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
	for (const s of shapes) {
		minX = Math.min(minX, s.x); minY = Math.min(minY, s.y);
		maxX = Math.max(maxX, s.x + s.cx); maxY = Math.max(maxY, s.y + s.cy);
	}
	const rawW = Math.max(1, (maxX - minX) / EMU_PER_PX), rawH = Math.max(1, (maxY - minY) / EMU_PER_PX);
	const scale = Math.min(1.5, (maxWidth - padding * 2) / rawW);
	const viewW = Math.round(rawW * scale + padding * 2), viewH = Math.max(80, Math.round(rawH * scale + padding * 2));

	const svg = createSvg(doc, "svg", { viewBox: `0 0 ${viewW} ${viewH}`, class: "ne-smartart ne-preserve-color", role: "img", "aria-label": "SmartArt diagram" });
	const defs = createSvg(doc, "defs");
	const contentGroup = createSvg(doc, "g", { class: "ne-smartart-shapes" });
	let hasDefs = false;

	for (const shape of shapes) {
		const sx = padding + ((shape.x - minX) / EMU_PER_PX) * scale;
		const sy = padding + ((shape.y - minY) / EMU_PER_PX) * scale;
		const sw = Math.max(1, (shape.cx / EMU_PER_PX) * scale), sh = Math.max(1, (shape.cy / EMU_PER_PX) * scale);

		let fillAttr = "none", fillOpacity: number | undefined;
		if (shape.fill.kind === "solid" && shape.fill.color) {
			fillAttr = shape.fill.color; fillOpacity = shape.fill.alpha;
		} else if (shape.fill.kind === "gradient" && shape.fill.stops) {
			gradientCounter += 1;
			const gradId = `ne-sa-grad-${gradientCounter}`;
			const rad = ((shape.fill.angleDeg ?? 0) * Math.PI) / 180;
			const dx = Math.cos(rad) * 50, dy = Math.sin(rad) * 50;
			const lg = createSvg(doc, "linearGradient", {
				id: gradId, x1: `${numF(50 - dx, 1)}%`, y1: `${numF(50 - dy, 1)}%`, x2: `${numF(50 + dx, 1)}%`, y2: `${numF(50 + dy, 1)}%`,
			});
			for (const st of shape.fill.stops) {
				lg.appendChild(createSvg(doc, "stop", { offset: `${numF(st.offsetPct, 1)}%`, "stop-color": st.color, "stop-opacity": st.alpha < 0.999 ? numF(st.alpha, 3) : undefined }));
			}
			defs.appendChild(lg); hasDefs = true; fillAttr = `url(#${gradId})`;
		}

		const group = createSvg(doc, "g", { class: "ne-smartart-shape", "data-preset": shape.preset });
		const geom = buildGeometry(doc, shape, sx, sy, sw, sh, fillAttr, fillOpacity, shape.stroke);
		const cx = sx + sw / 2, cy = sy + sh / 2;
		const xforms: string[] = [];
		if (Math.abs(shape.rotationDeg) > 0.01) xforms.push(`rotate(${numF(shape.rotationDeg, 1)} ${numF(cx)} ${numF(cy)})`);
		if (shape.flipH || shape.flipV) xforms.push(`translate(${numF(cx)} ${numF(cy)}) scale(${shape.flipH ? -1 : 1} ${shape.flipV ? -1 : 1}) translate(${numF(-cx)} ${numF(-cy)})`);
		if (xforms.length > 0) geom.setAttribute("transform", xforms.join(" "));

		group.appendChild(geom);
		renderShapeText(doc, group, shape, sx, sy, sw, sh, Math.min(1.15, Math.max(0.75, scale)));
		contentGroup.appendChild(group);
	}
	if (hasDefs) svg.appendChild(defs);
	svg.appendChild(contentGroup);
	return svg;
}

export function parseSmartArtDataTree(dataXml: string): SmartArtDataNode[] {
	const xmlDoc = parseXml(dataXml);
	const ptLst = xmlDoc?.documentElement ? findFirstDescendant(xmlDoc.documentElement, "ptLst") : null;
	if (!xmlDoc?.documentElement || !ptLst) return [];

	const nodes = new Map<string, SmartArtDataNode>();
	const ordered: string[] = [];
	const docIds = new Set<string>();
	for (const pt of getDirectChildren(ptLst, "pt")) {
		const id = getAttr(pt, "modelId");
		if (!id) continue;
		const type = getAttr(pt, "type") ?? "node";
		if (type === "doc") { docIds.add(id); continue; }
		if (type === "pres" || type === "parTrans" || type === "sibTrans") continue;
		const tBlock = getFirstChild(pt, "t");
		const text = tBlock ? findAllDescendants(tBlock, "t").map((el) => el.textContent ?? "").join("").trim() : "";
		if (!text) continue;
		nodes.set(id, { id, text, children: [] });
		ordered.push(id);
	}
	if (nodes.size === 0) return [];

	const childIds = new Set<string>();
	const cxnLst = findFirstDescendant(xmlDoc.documentElement, "cxnLst");
	if (cxnLst) {
		for (const cxn of getDirectChildren(cxnLst, "cxn")) {
			if ((getAttr(cxn, "type") ?? "parOf") !== "parOf") continue;
			const src = getAttr(cxn, "srcId"), dst = getAttr(cxn, "destId");
			if (!src || !dst || docIds.has(src)) continue;
			const p = nodes.get(src), c = nodes.get(dst);
			if (p && c && p !== c && !childIds.has(dst)) { p.children.push(c); childIds.add(dst); }
		}
	}
	return ordered.filter((id) => !childIds.has(id)).map((id) => nodes.get(id)).filter((n): n is SmartArtDataNode => Boolean(n));
}

export function renderSmartArtDataFallbackToSvg(dataXml: string, options?: SmartArtRenderOptions): SVGSVGElement | null {
	const roots = parseSmartArtDataTree(dataXml);
	if (roots.length === 0) return null;

	const doc = resolveDocument(options?.doc);
	const theme = options?.theme ?? DEFAULT_OFFICE_THEME_COLORS;
	const palette = getChartColorPalette(theme);
	const width = options?.maxWidth ?? 640, padding = options?.padding ?? 18, gapX = 14, rootH = 44, childH = 34, childGapY = 10;
	const maxChildren = Math.max(0, ...roots.map((r) => r.children.length));
	const boxW = Math.max(90, (width - padding * 2 - gapX * Math.max(0, roots.length - 1)) / Math.max(1, roots.length));
	const totalH = padding * 2 + rootH + (maxChildren > 0 ? 18 + maxChildren * childH + (maxChildren - 1) * childGapY : 0);

	const svg = createSvg(doc, "svg", {
		viewBox: `0 0 ${Math.round(width)} ${Math.round(totalH)}`,
		class: "ne-smartart ne-smartart-fallback ne-preserve-color", role: "img", "aria-label": "SmartArt diagram",
	});

	roots.forEach((root, i) => {
		const color = palette[i % palette.length] ?? theme.accent1;
		const x = padding + i * (boxW + gapX), y = padding;
		if (i < roots.length - 1) {
			svg.appendChild(svgLine(doc, x + boxW + 2, y + rootH / 2, x + boxW + gapX - 2, y + rootH / 2, { stroke: "#9ca3af", "stroke-width": 1.6 }));
		}
		svg.appendChild(createSvg(doc, "rect", { x: numF(x), y: numF(y), width: numF(boxW), height: numF(rootH), rx: 6, fill: color }));
		svg.appendChild(svgText(doc, x + boxW / 2, y + rootH / 2 + 4, root.text, { "text-anchor": "middle", fill: getContrastTextColor(color), "font-size": 12, "font-weight": 600 }));

		root.children.forEach((child, c) => {
			const cy = y + rootH + 18 + c * (childH + childGapY);
			svg.appendChild(svgLine(doc, x + boxW / 2, c === 0 ? y + rootH : cy - childGapY, x + boxW / 2, cy, { stroke: color, "stroke-width": 1.4 }));
			svg.appendChild(createSvg(doc, "rect", { x: numF(x + 4), y: numF(cy), width: numF(boxW - 8), height: numF(childH), rx: 5, fill: "#f9fafb", stroke: color, "stroke-width": 1.4 }));
			svg.appendChild(svgText(doc, x + boxW / 2, cy + childH / 2 + 4, child.text, { "text-anchor": "middle", fill: "#1f2937", "font-size": 11 }));
		});
	});
	return svg;
}

export function renderSmartArtToSvg(input: SmartArtInput): SVGSVGElement | null {
	const opts: SmartArtRenderOptions = { theme: input.theme, doc: input.doc, maxWidth: input.maxWidth, padding: input.padding };
	if (input.drawingXml) {
		const rendered = renderSmartArtDrawingToSvg(input.drawingXml, opts);
		if (rendered) return rendered;
	}
	return input.dataXml ? renderSmartArtDataFallbackToSvg(input.dataXml, opts) : null;
}
