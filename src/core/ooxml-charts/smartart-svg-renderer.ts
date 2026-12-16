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

export interface SmartArtGradientStop {
	offsetPct: number;
	color: string;
	alpha: number;
}

export interface SmartArtFill {
	kind: "none" | "solid" | "gradient";
	color?: string;
	alpha?: number;
	angleDeg?: number;
	stops?: SmartArtGradientStop[];
}

export interface SmartArtStroke {
	color: string;
	alpha: number;
	widthPx: number;
	dashArray?: string;
}

export interface SmartArtTextRun {
	text: string;
	bold?: boolean;
	italic?: boolean;
	fontSizePt?: number;
	color?: string;
}

export interface SmartArtTextParagraph {
	alignment: "left" | "center" | "right";
	runs: SmartArtTextRun[];
}

export interface SmartArtShape {
	id: string;
	name: string;
	x: number;
	y: number;
	cx: number;
	cy: number;
	rotationDeg: number;
	flipH: boolean;
	flipV: boolean;
	preset: string;
	adjustments: Map<string, number>;
	fill: SmartArtFill;
	stroke: SmartArtStroke | null;
	paragraphs: SmartArtTextParagraph[];
}

export interface SmartArtDataNode {
	id: string;
	text: string;
	children: SmartArtDataNode[];
}

export interface SmartArtRenderOptions {
	theme?: OfficeThemeColors;
	doc?: Document;
	maxWidth?: number;
	padding?: number;
}

const FONT_FAMILY =
	"system-ui, -apple-system, 'Segoe UI', Roboto, 'Malgun Gothic', sans-serif";
const EMU_PER_PX = 9525; // 914400 EMU/inch / 96 px/inch

let gradientCounter = 0;

function parseNumberAttr(el: Element | null, name: string, fallback = 0): number {
	if (!el) {
		return fallback;
	}
	const raw = getAttr(el, name);
	if (raw === null) {
		return fallback;
	}
	const parsed = Number.parseFloat(raw);
	return Number.isFinite(parsed) ? parsed : fallback;
}

function parseDashStyle(prstDashVal: string | null): string | undefined {
	switch (prstDashVal) {
		case "dash":
		case "sysDash":
			return "6 4";
		case "dot":
		case "sysDot":
			return "2 3";
		case "dashDot":
			return "6 3 2 3";
		case "lgDash":
			return "10 4";
		default:
			return undefined;
	}
}

function parseShapeFill(
	spPr: Element | null,
	styleEl: Element | null,
	theme: OfficeThemeColors
): SmartArtFill {
	if (spPr) {
		if (getFirstChild(spPr, "noFill")) {
			return { kind: "none" };
		}

		const solidFill = getFirstChild(spPr, "solidFill");
		if (solidFill) {
			const resolved = resolveDrawingColorElement(solidFill, theme);
			if (resolved) {
				return { kind: "solid", color: resolved.hex, alpha: resolved.alpha };
			}
		}

		const gradFill = getFirstChild(spPr, "gradFill");
		if (gradFill) {
			const gsLst = getFirstChild(gradFill, "gsLst");
			const gsNodes = gsLst ? getDirectChildren(gsLst, "gs") : [];
			const stops: SmartArtGradientStop[] = [];
			for (const gs of gsNodes) {
				const pos = parseNumberAttr(gs, "pos", 0) / 1000; // 0..100000 -> 0..100%
				const resolved = resolveDrawingColorElement(gs, theme);
				if (resolved) {
					stops.push({
						offsetPct: Math.max(0, Math.min(100, pos)),
						color: resolved.hex,
						alpha: resolved.alpha,
					});
				}
			}
			stops.sort((a, b) => a.offsetPct - b.offsetPct);
			const lin = getFirstChild(gradFill, "lin");
			const angleDeg = lin ? parseNumberAttr(lin, "ang", 0) / 60000 : 0;
			if (stops.length >= 2) {
				return { kind: "gradient", angleDeg, stops };
			}
			if (stops.length === 1 && stops[0]) {
				return { kind: "solid", color: stops[0].color, alpha: stops[0].alpha };
			}
		}
	}

	// Fallback to <dsp:style><a:fillRef>
	if (styleEl) {
		const fillRef = getFirstChild(styleEl, "fillRef");
		const idx = parseNumberAttr(fillRef, "idx", 0);
		if (fillRef && idx > 0) {
			const resolved = resolveDrawingColorElement(fillRef, theme);
			if (resolved) {
				return { kind: "solid", color: resolved.hex, alpha: resolved.alpha };
			}
		}
	}

	return { kind: "none" };
}

function parseShapeStroke(
	spPr: Element | null,
	styleEl: Element | null,
	theme: OfficeThemeColors
): SmartArtStroke | null {
	const ln = spPr ? getFirstChild(spPr, "ln") : null;
	if (ln) {
		if (getFirstChild(ln, "noFill")) {
			return null;
		}
		const solidFill = getFirstChild(ln, "solidFill");
		const resolved = resolveDrawingColorElement(solidFill, theme);
		if (resolved) {
			const widthEmu = parseNumberAttr(ln, "w", 12700);
			const prstDash = getFirstChild(ln, "prstDash");
			return {
				color: resolved.hex,
				alpha: resolved.alpha,
				widthPx: Math.max(0.75, widthEmu / 12700),
				dashArray: parseDashStyle(prstDash ? getAttr(prstDash, "val") : null),
			};
		}
	}

	if (styleEl) {
		const lnRef = getFirstChild(styleEl, "lnRef");
		const idx = parseNumberAttr(lnRef, "idx", 0);
		if (lnRef && idx > 0) {
			const resolved = resolveDrawingColorElement(lnRef, theme);
			if (resolved) {
				return {
					color: resolved.hex,
					alpha: resolved.alpha,
					widthPx: 1.2,
				};
			}
		}
	}

	return null;
}

function parseTextBody(
	txBody: Element | null,
	styleEl: Element | null,
	theme: OfficeThemeColors
): SmartArtTextParagraph[] {
	if (!txBody) {
		return [];
	}

	let defaultFontColor: string | undefined;
	if (styleEl) {
		const fontRef = getFirstChild(styleEl, "fontRef");
		const resolved = resolveDrawingColorElement(fontRef, theme);
		if (resolved) {
			defaultFontColor = resolved.hex;
		}
	}

	const paragraphs: SmartArtTextParagraph[] = [];
	for (const pEl of getDirectChildren(txBody, "p")) {
		const pPr = getFirstChild(pEl, "pPr");
		const algn = pPr ? getAttr(pPr, "algn") : null;
		const alignment: "left" | "center" | "right" =
			algn === "l" ? "left" : algn === "r" ? "right" : "center";

		const runs: SmartArtTextRun[] = [];
		for (const child of getDirectChildren(pEl)) {
			const childTag = getLocalName(child);
			if (childTag === "r" || childTag === "fld") {
				const tEl = getFirstChild(child, "t");
				const text = tEl?.textContent ?? "";
				if (!text) {
					continue;
				}
				const rPr = getFirstChild(child, "rPr");
				const szHundredths = parseNumberAttr(rPr, "sz", 0);
				const boldAttr = rPr ? getAttr(rPr, "b") : null;
				const italicAttr = rPr ? getAttr(rPr, "i") : null;
				const solidFill = rPr ? getFirstChild(rPr, "solidFill") : null;
				const runColor =
					resolveDrawingColorElement(solidFill, theme)?.hex ?? defaultFontColor;

				runs.push({
					text,
					bold: boldAttr === "1" || boldAttr === "true",
					italic: italicAttr === "1" || italicAttr === "true",
					fontSizePt: szHundredths > 0 ? szHundredths / 100 : undefined,
					color: runColor,
				});
			} else if (childTag === "br") {
				runs.push({ text: "\n" });
			}
		}

		if (runs.length > 0) {
			paragraphs.push({ alignment, runs });
		}
	}

	return paragraphs;
}

interface GroupTransform {
	offsetX: number;
	offsetY: number;
	scaleX: number;
	scaleY: number;
}

const IDENTITY_TRANSFORM: GroupTransform = {
	offsetX: 0,
	offsetY: 0,
	scaleX: 1,
	scaleY: 1,
};

function collectShapesFromTree(
	container: Element,
	theme: OfficeThemeColors,
	transform: GroupTransform,
	out: SmartArtShape[]
): void {
	for (const child of getDirectChildren(container)) {
		const tag = getLocalName(child);

		if (tag === "grpSp") {
			const grpSpPr = getFirstChild(child, "grpSpPr");
			const xfrm = grpSpPr ? getFirstChild(grpSpPr, "xfrm") : null;
			let nextTransform = transform;
			if (xfrm) {
				const off = getFirstChild(xfrm, "off");
				const ext = getFirstChild(xfrm, "ext");
				const chOff = getFirstChild(xfrm, "chOff");
				const chExt = getFirstChild(xfrm, "chExt");

				const ox = parseNumberAttr(off, "x", 0);
				const oy = parseNumberAttr(off, "y", 0);
				const ex = parseNumberAttr(ext, "cx", 0);
				const ey = parseNumberAttr(ext, "cy", 0);
				const cox = parseNumberAttr(chOff, "x", 0);
				const coy = parseNumberAttr(chOff, "y", 0);
				const cex = parseNumberAttr(chExt, "cx", ex || 1);
				const cey = parseNumberAttr(chExt, "cy", ey || 1);

				const sx = cex > 0 && ex > 0 ? ex / cex : 1;
				const sy = cey > 0 && ey > 0 ? ey / cey : 1;

				nextTransform = {
					offsetX: transform.offsetX + (ox - cox * sx) * transform.scaleX,
					offsetY: transform.offsetY + (oy - coy * sy) * transform.scaleY,
					scaleX: transform.scaleX * sx,
					scaleY: transform.scaleY * sy,
				};
			}
			collectShapesFromTree(child, theme, nextTransform, out);
			continue;
		}

		if (tag !== "sp" && tag !== "cxnSp") {
			continue;
		}

		const nvSpPr =
			getFirstChild(child, "nvSpPr") ?? getFirstChild(child, "nvCxnSpPr");
		const cNvPr = nvSpPr ? getFirstChild(nvSpPr, "cNvPr") : null;
		const id = (cNvPr ? getAttr(cNvPr, "id") : null) ?? String(out.length + 1);
		const name = (cNvPr ? getAttr(cNvPr, "name") : null) ?? `Shape ${id}`;

		const spPr = getFirstChild(child, "spPr");
		const xfrm = spPr ? getFirstChild(spPr, "xfrm") : null;
		if (!xfrm) {
			continue;
		}

		const off = getFirstChild(xfrm, "off");
		const ext = getFirstChild(xfrm, "ext");
		const rawX = parseNumberAttr(off, "x", 0);
		const rawY = parseNumberAttr(off, "y", 0);
		const rawCx = parseNumberAttr(ext, "cx", 0);
		const rawCy = parseNumberAttr(ext, "cy", 0);

		const x = transform.offsetX + rawX * transform.scaleX;
		const y = transform.offsetY + rawY * transform.scaleY;
		const cx = rawCx * transform.scaleX;
		const cy = rawCy * transform.scaleY;
		if (cx <= 0 && cy <= 0) {
			continue;
		}

		const rot = parseNumberAttr(xfrm, "rot", 0) / 60000;
		const flipH = getAttr(xfrm, "flipH") === "1" || getAttr(xfrm, "flipH") === "true";
		const flipV = getAttr(xfrm, "flipV") === "1" || getAttr(xfrm, "flipV") === "true";

		const prstGeom = spPr ? getFirstChild(spPr, "prstGeom") : null;
		const preset =
			(prstGeom ? getAttr(prstGeom, "prst") : null) ??
			(tag === "cxnSp" ? "line" : "rect");

		const adjustments = new Map<string, number>();
		const avLst = prstGeom ? getFirstChild(prstGeom, "avLst") : null;
		if (avLst) {
			for (const gd of getDirectChildren(avLst, "gd")) {
				const gdName = getAttr(gd, "name");
				const fmla = getAttr(gd, "fmla");
				if (gdName && fmla) {
					const valMatch = /val\s+(-?\d+)/.exec(fmla);
					if (valMatch?.[1]) {
						adjustments.set(gdName, Number.parseInt(valMatch[1], 10));
					}
				}
			}
		}

		const styleEl = getFirstChild(child, "style");
		const fill = parseShapeFill(spPr, styleEl, theme);
		const stroke = parseShapeStroke(spPr, styleEl, theme);
		const txBody = getFirstChild(child, "txBody");
		const paragraphs = parseTextBody(txBody, styleEl, theme);

		// Skip completely invisible spacer shapes with no fill, no stroke, and no text.
		if (fill.kind === "none" && !stroke && paragraphs.length === 0) {
			continue;
		}

		out.push({
			id,
			name,
			x,
			y,
			cx,
			cy,
			rotationDeg: rot,
			flipH,
			flipV,
			preset,
			adjustments,
			fill,
			stroke,
			paragraphs,
		});
	}
}

/**
 * Parses an Office SmartArt `diagrams/drawing*.xml` (`<dsp:drawing>`) into normalized shapes.
 */
export function parseSmartArtDrawing(
	drawingXml: string,
	theme: OfficeThemeColors = DEFAULT_OFFICE_THEME_COLORS
): SmartArtShape[] {
	const xmlDoc = parseXml(drawingXml);
	if (!xmlDoc?.documentElement) {
		return [];
	}

	const spTree =
		findFirstDescendant(xmlDoc.documentElement, "spTree") ?? xmlDoc.documentElement;
	const shapes: SmartArtShape[] = [];
	collectShapesFromTree(spTree, theme, IDENTITY_TRANSFORM, shapes);
	return shapes;
}

function buildGeometryElement(
	doc: Document,
	shape: SmartArtShape,
	x: number,
	y: number,
	w: number,
	h: number,
	fillAttr: string,
	fillOpacity: number | undefined,
	stroke: SmartArtStroke | null
): SVGElement {
	const commonAttrs: Record<string, string | number | undefined> = {
		fill: fillAttr,
		"fill-opacity": fillOpacity !== undefined && fillOpacity < 0.999 ? formatNumberFixed(fillOpacity, 3) : undefined,
		stroke: stroke ? stroke.color : "none",
		"stroke-opacity": stroke && stroke.alpha < 0.999 ? formatNumberFixed(stroke.alpha, 3) : undefined,
		"stroke-width": stroke ? formatNumberFixed(stroke.widthPx) : undefined,
		"stroke-dasharray": stroke?.dashArray,
		"stroke-linejoin": "round",
	};

	const prst = shape.preset;

	if (prst === "line" || prst === "straightConnector1") {
		return createSvg(doc, "line", {
			x1: formatNumberFixed(x),
			y1: formatNumberFixed(y),
			x2: formatNumberFixed(x + w),
			y2: formatNumberFixed(y + h),
			stroke: stroke?.color ?? (fillAttr !== "none" ? fillAttr : "#6b7280"),
			"stroke-width": formatNumberFixed(stroke?.widthPx ?? 1.5),
			"stroke-dasharray": stroke?.dashArray,
		});
	}

	if (prst === "ellipse" || prst === "flowChartConnector") {
		return createSvg(doc, "ellipse", {
			cx: formatNumberFixed(x + w / 2),
			cy: formatNumberFixed(y + h / 2),
			rx: formatNumberFixed(w / 2),
			ry: formatNumberFixed(h / 2),
			...commonAttrs,
		});
	}

	if (prst === "rect" || prst === "flowChartProcess") {
		return createSvg(doc, "rect", {
			x: formatNumberFixed(x),
			y: formatNumberFixed(y),
			width: formatNumberFixed(w),
			height: formatNumberFixed(h),
			...commonAttrs,
		});
	}

	if (
		prst === "roundRect" ||
		prst === "round2SameRect" ||
		prst === "round1Rect" ||
		prst === "flowChartAlternateProcess" ||
		prst === "flowChartTerminator"
	) {
		const adjRaw = shape.adjustments.get("adj");
		const factor =
			prst === "flowChartTerminator"
				? 0.5
				: adjRaw !== undefined
					? Math.max(0, Math.min(0.5, adjRaw / 100000))
					: 0.16667;
		const r = Math.min(w, h) * factor;
		return createSvg(doc, "rect", {
			x: formatNumberFixed(x),
			y: formatNumberFixed(y),
			width: formatNumberFixed(w),
			height: formatNumberFixed(h),
			rx: formatNumberFixed(r),
			ry: formatNumberFixed(r),
			...commonAttrs,
		});
	}

	let d: string;

	if (prst === "chevron" || prst === "homePlate") {
		const adjRaw = shape.adjustments.get("adj");
		const tipDepth =
			adjRaw !== undefined
				? Math.min(w * 0.45, (adjRaw / 100000) * Math.min(w, h))
				: Math.min(w * 0.25, h * 0.45);
		const isHomePlate = prst === "homePlate";
		const pts = isHomePlate
			? [
					[x, y],
					[x + w - tipDepth, y],
					[x + w, y + h / 2],
					[x + w - tipDepth, y + h],
					[x, y + h],
				]
			: [
					[x, y],
					[x + w - tipDepth, y],
					[x + w, y + h / 2],
					[x + w - tipDepth, y + h],
					[x, y + h],
					[x + tipDepth, y + h / 2],
				];
		d = `${pts.map((p, idx) => `${idx === 0 ? "M" : "L"} ${formatNumberFixed(p[0] ?? 0)} ${formatNumberFixed(p[1] ?? 0)}`).join(" ")} Z`;
	} else if (
		prst === "rightArrow" ||
		prst === "notchedRightArrow" ||
		prst === "leftArrow" ||
		prst === "upArrow" ||
		prst === "downArrow"
	) {
		if (prst === "rightArrow" || prst === "notchedRightArrow") {
			const headW = Math.min(w * 0.4, h * 0.55);
			const shaftPad = h * 0.22;
			const notch = prst === "notchedRightArrow" ? headW * 0.45 : 0;
			const pts = [
				[x, y + shaftPad],
				[x + w - headW, y + shaftPad],
				[x + w - headW, y],
				[x + w, y + h / 2],
				[x + w - headW, y + h],
				[x + w - headW, y + h - shaftPad],
				[x, y + h - shaftPad],
				...(notch > 0 ? [[x + notch, y + h / 2]] : []),
			];
			d = `${pts.map((p, idx) => `${idx === 0 ? "M" : "L"} ${formatNumberFixed(p[0] ?? 0)} ${formatNumberFixed(p[1] ?? 0)}`).join(" ")} Z`;
		} else if (prst === "leftArrow") {
			const headW = Math.min(w * 0.4, h * 0.55);
			const shaftPad = h * 0.22;
			const pts = [
				[x + w, y + shaftPad],
				[x + headW, y + shaftPad],
				[x + headW, y],
				[x, y + h / 2],
				[x + headW, y + h],
				[x + headW, y + h - shaftPad],
				[x + w, y + h - shaftPad],
			];
			d = `${pts.map((p, idx) => `${idx === 0 ? "M" : "L"} ${formatNumberFixed(p[0] ?? 0)} ${formatNumberFixed(p[1] ?? 0)}`).join(" ")} Z`;
		} else if (prst === "downArrow") {
			const headH = Math.min(h * 0.4, w * 0.55);
			const shaftPad = w * 0.22;
			const pts = [
				[x + shaftPad, y],
				[x + w - shaftPad, y],
				[x + w - shaftPad, y + h - headH],
				[x + w, y + h - headH],
				[x + w / 2, y + h],
				[x, y + h - headH],
				[x + shaftPad, y + h - headH],
			];
			d = `${pts.map((p, idx) => `${idx === 0 ? "M" : "L"} ${formatNumberFixed(p[0] ?? 0)} ${formatNumberFixed(p[1] ?? 0)}`).join(" ")} Z`;
		} else {
			const headH = Math.min(h * 0.4, w * 0.55);
			const shaftPad = w * 0.22;
			const pts = [
				[x + w / 2, y],
				[x + w, y + headH],
				[x + w - shaftPad, y + headH],
				[x + w - shaftPad, y + h],
				[x + shaftPad, y + h],
				[x + shaftPad, y + headH],
				[x, y + headH],
			];
			d = `${pts.map((p, idx) => `${idx === 0 ? "M" : "L"} ${formatNumberFixed(p[0] ?? 0)} ${formatNumberFixed(p[1] ?? 0)}`).join(" ")} Z`;
		}
	} else if (prst === "diamond" || prst === "flowChartDecision") {
		d = `M ${formatNumberFixed(x + w / 2)} ${formatNumberFixed(y)} L ${formatNumberFixed(x + w)} ${formatNumberFixed(y + h / 2)} L ${formatNumberFixed(x + w / 2)} ${formatNumberFixed(y + h)} L ${formatNumberFixed(x)} ${formatNumberFixed(y + h / 2)} Z`;
	} else if (prst === "parallelogram" || prst === "flowChartInputOutput") {
		const skew = Math.min(w * 0.22, h * 0.4);
		d = `M ${formatNumberFixed(x + skew)} ${formatNumberFixed(y)} L ${formatNumberFixed(x + w)} ${formatNumberFixed(y)} L ${formatNumberFixed(x + w - skew)} ${formatNumberFixed(y + h)} L ${formatNumberFixed(x)} ${formatNumberFixed(y + h)} Z`;
	} else if (prst === "hexagon" || prst === "flowChartPreparation") {
		const inset = Math.min(w * 0.22, h * 0.45);
		d = `M ${formatNumberFixed(x + inset)} ${formatNumberFixed(y)} L ${formatNumberFixed(x + w - inset)} ${formatNumberFixed(y)} L ${formatNumberFixed(x + w)} ${formatNumberFixed(y + h / 2)} L ${formatNumberFixed(x + w - inset)} ${formatNumberFixed(y + h)} L ${formatNumberFixed(x + inset)} ${formatNumberFixed(y + h)} L ${formatNumberFixed(x)} ${formatNumberFixed(y + h / 2)} Z`;
	} else if (prst === "triangle" || prst === "flowChartExtract") {
		d = `M ${formatNumberFixed(x + w / 2)} ${formatNumberFixed(y)} L ${formatNumberFixed(x + w)} ${formatNumberFixed(y + h)} L ${formatNumberFixed(x)} ${formatNumberFixed(y + h)} Z`;
	} else if (prst === "trapezoid" || prst === "flowChartManualOperation") {
		const inset = Math.min(w * 0.18, h * 0.35);
		d = `M ${formatNumberFixed(x + inset)} ${formatNumberFixed(y)} L ${formatNumberFixed(x + w - inset)} ${formatNumberFixed(y)} L ${formatNumberFixed(x + w)} ${formatNumberFixed(y + h)} L ${formatNumberFixed(x)} ${formatNumberFixed(y + h)} Z`;
	} else {
		// Graceful rounded-rect fallback for other presets
		const r = Math.min(w, h) * 0.08;
		return createSvg(doc, "rect", {
			x: formatNumberFixed(x),
			y: formatNumberFixed(y),
			width: formatNumberFixed(w),
			height: formatNumberFixed(h),
			rx: formatNumberFixed(r),
			ry: formatNumberFixed(r),
			...commonAttrs,
		});
	}

	return createSvg(doc, "path", {
		d,
		...commonAttrs,
	});
}

function estimateCharWidth(ch: string, fontSize: number): number {
	const code = ch.charCodeAt(0);
	// Hangul, CJK Ideographs, fullwidth forms occupy ~1em
	if (
		(code >= 0xac00 && code <= 0xd7a3) ||
		(code >= 0x4e00 && code <= 0x9fff) ||
		(code >= 0x3000 && code <= 0x30ff) ||
		(code >= 0xff00 && code <= 0xffef)
	) {
		return fontSize * 0.96;
	}
	return fontSize * 0.56;
}

function wrapTextLines(text: string, maxWidthPx: number, fontSize: number): string[] {
	const rawLines = text.split("\n");
	const wrapped: string[] = [];
	const usableWidth = Math.max(fontSize * 2, maxWidthPx);

	for (const rawLine of rawLines) {
		const trimmed = rawLine.trim();
		if (!trimmed) {
			continue;
		}
		const tokens = trimmed.split(/(\s+)/);
		let current = "";
		let currentWidth = 0;

		for (const token of tokens) {
			if (!token) {
				continue;
			}
			let tokenWidth = 0;
			for (let i = 0; i < token.length; i += 1) {
				tokenWidth += estimateCharWidth(token.charAt(i), fontSize);
			}

			if (current.length > 0 && currentWidth + tokenWidth > usableWidth) {
				wrapped.push(current.trim());
				current = token.trimStart();
				currentWidth = 0;
				for (let i = 0; i < current.length; i += 1) {
					currentWidth += estimateCharWidth(current.charAt(i), fontSize);
				}
			} else if (current.length === 0 && tokenWidth > usableWidth) {
				// Character-level wrap for long CJK/Korean strings without spaces
				let piece = "";
				let pieceW = 0;
				for (let i = 0; i < token.length; i += 1) {
					const c = token.charAt(i);
					const cw = estimateCharWidth(c, fontSize);
					if (piece.length > 0 && pieceW + cw > usableWidth) {
						wrapped.push(piece);
						piece = c;
						pieceW = cw;
					} else {
						piece += c;
						pieceW += cw;
					}
				}
				current = piece;
				currentWidth = pieceW;
			} else {
				current += token;
				currentWidth += tokenWidth;
			}
		}

		if (current.trim().length > 0) {
			wrapped.push(current.trim());
		}
	}

	return wrapped;
}

function resolveDefaultTextColor(fill: SmartArtFill): string {
	if (fill.kind === "solid" && fill.color) {
		return getContrastTextColor(fill.color);
	}
	if (fill.kind === "gradient" && fill.stops?.[0]) {
		return getContrastTextColor(fill.stops[0].color);
	}
	return "#1f2937";
}

function renderShapeText(
	doc: Document,
	parent: SVGElement,
	shape: SmartArtShape,
	x: number,
	y: number,
	w: number,
	h: number,
	scaleRatio: number
): void {
	if (shape.paragraphs.length === 0) {
		return;
	}

	const fallbackColor = resolveDefaultTextColor(shape.fill);
	const padX =
		shape.preset === "chevron" || shape.preset === "homePlate"
			? Math.min(w * 0.22, 22)
			: Math.min(w * 0.1, 10);
	const usableW = Math.max(24, w - padX * 2);

	interface RenderedLine {
		text: string;
		alignment: "left" | "center" | "right";
		fontSize: number;
		bold: boolean;
		italic: boolean;
		color: string;
	}

	const lines: RenderedLine[] = [];
	for (const para of shape.paragraphs) {
		const joined = para.runs.map((r) => r.text).join("").trim();
		if (!joined) {
			continue;
		}
		const firstRun = para.runs[0];
		const rawPt = firstRun?.fontSizePt ?? 12;
		const fontSize = Math.max(9, Math.min(18, rawPt * 1.15 * scaleRatio));
		const color = firstRun?.color ?? fallbackColor;
		const bold = Boolean(firstRun?.bold);
		const italic = Boolean(firstRun?.italic);

		const wrapped = wrapTextLines(joined, usableW, fontSize);
		for (const line of wrapped) {
			lines.push({
				text: line,
				alignment: para.alignment,
				fontSize,
				bold,
				italic,
				color,
			});
		}
	}

	if (lines.length === 0) {
		return;
	}

	const lineHeights = lines.map((l) => l.fontSize * 1.28);
	const totalH = lineHeights.reduce((a, b) => a + b, 0);
	let curY = y + (h - totalH) / 2;

	for (let i = 0; i < lines.length; i += 1) {
		const line = lines[i];
		const lh = lineHeights[i] ?? 14;
		if (!line) {
			continue;
		}
		const baselineY = curY + line.fontSize * 0.92;
		const anchor =
			line.alignment === "left"
				? "start"
				: line.alignment === "right"
					? "end"
					: "middle";
		const textX =
			line.alignment === "left"
				? x + padX
				: line.alignment === "right"
					? x + w - padX
					: x + w / 2;

		parent.appendChild(
			createSvg(
				doc,
				"text",
				{
					x: formatNumberFixed(textX),
					y: formatNumberFixed(baselineY),
					"text-anchor": anchor,
					fill: line.color,
					"font-size": formatNumberFixed(line.fontSize, 1),
					"font-weight": line.bold ? 700 : 500,
					"font-style": line.italic ? "italic" : undefined,
					"font-family": FONT_FAMILY,
				},
				line.text
			)
		);
		curY += lh;
	}
}

/**
 * Renders pre-computed Office SmartArt `diagrams/drawing*.xml` into a crisp proportional
 * vector `<svg class="ne-smartart ne-preserve-color">`.
 */
export function renderSmartArtDrawingToSvg(
	drawingXml: string,
	options?: SmartArtRenderOptions
): SVGSVGElement | null {
	const theme = options?.theme ?? DEFAULT_OFFICE_THEME_COLORS;
	const shapes = parseSmartArtDrawing(drawingXml, theme);
	if (shapes.length === 0) {
		return null;
	}

	const doc = resolveDocument(options?.doc);
	const maxWidth = options?.maxWidth ?? 640;
	const padding = options?.padding ?? 16;

	// Compute tight bounding box across all shapes in EMU
	let minX = Infinity;
	let minY = Infinity;
	let maxX = -Infinity;
	let maxY = -Infinity;

	for (const s of shapes) {
		minX = Math.min(minX, s.x);
		minY = Math.min(minY, s.y);
		maxX = Math.max(maxX, s.x + s.cx);
		maxY = Math.max(maxY, s.y + s.cy);
	}

	const rawWidthPx = Math.max(1, (maxX - minX) / EMU_PER_PX);
	const rawHeightPx = Math.max(1, (maxY - minY) / EMU_PER_PX);
	const scale = Math.min(1.5, (maxWidth - padding * 2) / rawWidthPx);

	const viewW = Math.round(rawWidthPx * scale + padding * 2);
	const viewH = Math.max(80, Math.round(rawHeightPx * scale + padding * 2));

	const svg = createSvg(doc, "svg", {
		viewBox: `0 0 ${viewW} ${viewH}`,
		class: "ne-smartart ne-preserve-color",
		role: "img",
		"aria-label": "SmartArt diagram",
	});

	const defs = createSvg(doc, "defs");
	let hasDefs = false;

	const contentGroup = createSvg(doc, "g", { class: "ne-smartart-shapes" });

	for (const shape of shapes) {
		const sx = padding + ((shape.x - minX) / EMU_PER_PX) * scale;
		const sy = padding + ((shape.y - minY) / EMU_PER_PX) * scale;
		const sw = Math.max(1, (shape.cx / EMU_PER_PX) * scale);
		const sh = Math.max(1, (shape.cy / EMU_PER_PX) * scale);

		let fillAttr = "none";
		let fillOpacity: number | undefined;
		if (shape.fill.kind === "solid" && shape.fill.color) {
			fillAttr = shape.fill.color;
			fillOpacity = shape.fill.alpha;
		} else if (shape.fill.kind === "gradient" && shape.fill.stops) {
			gradientCounter += 1;
			const gradId = `ne-sa-grad-${gradientCounter}`;
			const rad = ((shape.fill.angleDeg ?? 0) * Math.PI) / 180;
			const dx = Math.cos(rad) * 50;
			const dy = Math.sin(rad) * 50;
			const linGrad = createSvg(doc, "linearGradient", {
				id: gradId,
				x1: `${formatNumberFixed(50 - dx, 1)}%`,
				y1: `${formatNumberFixed(50 - dy, 1)}%`,
				x2: `${formatNumberFixed(50 + dx, 1)}%`,
				y2: `${formatNumberFixed(50 + dy, 1)}%`,
			});
			for (const stop of shape.fill.stops) {
				linGrad.appendChild(
					createSvg(doc, "stop", {
						offset: `${formatNumberFixed(stop.offsetPct, 1)}%`,
						"stop-color": stop.color,
						"stop-opacity": stop.alpha < 0.999 ? formatNumberFixed(stop.alpha, 3) : undefined,
					})
				);
			}
			defs.appendChild(linGrad);
			hasDefs = true;
			fillAttr = `url(#${gradId})`;
		}

		const shapeGroup = createSvg(doc, "g", {
			class: "ne-smartart-shape",
			"data-preset": shape.preset,
		});

		const geomEl = buildGeometryElement(
			doc,
			shape,
			sx,
			sy,
			sw,
			sh,
			fillAttr,
			fillOpacity,
			shape.stroke
		);

		const transforms: string[] = [];
		const cx = sx + sw / 2;
		const cy = sy + sh / 2;
		if (Math.abs(shape.rotationDeg) > 0.01) {
			transforms.push(
				`rotate(${formatNumberFixed(shape.rotationDeg, 1)} ${formatNumberFixed(cx)} ${formatNumberFixed(cy)})`
			);
		}
		if (shape.flipH || shape.flipV) {
			transforms.push(
				`translate(${formatNumberFixed(cx)} ${formatNumberFixed(cy)}) scale(${shape.flipH ? -1 : 1} ${shape.flipV ? -1 : 1}) translate(${formatNumberFixed(-cx)} ${formatNumberFixed(-cy)})`
			);
		}
		if (transforms.length > 0) {
			geomEl.setAttribute("transform", transforms.join(" "));
		}

		shapeGroup.appendChild(geomEl);
		renderShapeText(doc, shapeGroup, shape, sx, sy, sw, sh, Math.min(1.15, Math.max(0.75, scale)));
		contentGroup.appendChild(shapeGroup);
	}

	if (hasDefs) {
		svg.appendChild(defs);
	}
	svg.appendChild(contentGroup);
	return svg;
}

/**
 * Parses SmartArt `diagrams/data*.xml` (`<dgm:ptLst>` + `<dgm:cxnLst>`) into a clean text tree.
 */
export function parseSmartArtDataTree(dataXml: string): SmartArtDataNode[] {
	const xmlDoc = parseXml(dataXml);
	if (!xmlDoc?.documentElement) {
		return [];
	}

	const ptLst = findFirstDescendant(xmlDoc.documentElement, "ptLst");
	if (!ptLst) {
		return [];
	}

	const nodesById = new Map<string, SmartArtDataNode>();
	const orderedIds: string[] = [];
	const docNodeIds = new Set<string>();

	for (const pt of getDirectChildren(ptLst, "pt")) {
		const modelId = getAttr(pt, "modelId");
		if (!modelId) {
			continue;
		}
		const type = getAttr(pt, "type") ?? "node";
		if (type === "doc") {
			docNodeIds.add(modelId);
			continue;
		}
		if (type === "pres" || type === "parTrans" || type === "sibTrans") {
			continue;
		}
		const tBlock = getFirstChild(pt, "t");
		const text = tBlock
			? findAllDescendants(tBlock, "t")
					.map((el) => el.textContent ?? "")
					.join("")
					.trim()
			: "";
		if (!text) {
			continue;
		}
		nodesById.set(modelId, { id: modelId, text, children: [] });
		orderedIds.push(modelId);
	}

	if (nodesById.size === 0) {
		return [];
	}

	const childIds = new Set<string>();
	const cxnLst = findFirstDescendant(xmlDoc.documentElement, "cxnLst");
	if (cxnLst) {
		for (const cxn of getDirectChildren(cxnLst, "cxn")) {
			const type = getAttr(cxn, "type") ?? "parOf";
			if (type !== "parOf") {
				continue;
			}
			const srcId = getAttr(cxn, "srcId");
			const destId = getAttr(cxn, "destId");
			if (!srcId || !destId || docNodeIds.has(srcId)) {
				continue;
			}
			const parent = nodesById.get(srcId);
			const child = nodesById.get(destId);
			if (parent && child && parent !== child && !childIds.has(destId)) {
				parent.children.push(child);
				childIds.add(destId);
			}
		}
	}

	const roots: SmartArtDataNode[] = [];
	for (const id of orderedIds) {
		if (!childIds.has(id)) {
			const node = nodesById.get(id);
			if (node) {
				roots.push(node);
			}
		}
	}

	return roots;
}

/**
 * Fallback vector SVG diagram rendered from `diagrams/data*.xml` when pre-computed
 * `diagrams/drawing*.xml` is unavailable.
 */
export function renderSmartArtDataFallbackToSvg(
	dataXml: string,
	options?: SmartArtRenderOptions
): SVGSVGElement | null {
	const roots = parseSmartArtDataTree(dataXml);
	if (roots.length === 0) {
		return null;
	}

	const doc = resolveDocument(options?.doc);
	const theme = options?.theme ?? DEFAULT_OFFICE_THEME_COLORS;
	const palette = getChartColorPalette(theme);
	const width = options?.maxWidth ?? 640;
	const padding = options?.padding ?? 18;

	const colCount = roots.length;
	const maxChildren = Math.max(0, ...roots.map((r) => r.children.length));
	const gapX = 14;
	const boxW = Math.max(
		90,
		(width - padding * 2 - gapX * Math.max(0, colCount - 1)) / Math.max(1, colCount)
	);
	const rootH = 44;
	const childH = 34;
	const childGapY = 10;
	const totalH =
		padding * 2 +
		rootH +
		(maxChildren > 0 ? 18 + maxChildren * childH + (maxChildren - 1) * childGapY : 0);

	const svg = createSvg(doc, "svg", {
		viewBox: `0 0 ${Math.round(width)} ${Math.round(totalH)}`,
		class: "ne-smartart ne-smartart-fallback ne-preserve-color",
		role: "img",
		"aria-label": "SmartArt diagram",
	});

	for (let i = 0; i < roots.length; i += 1) {
		const root = roots[i];
		if (!root) {
			continue;
		}
		const color = palette[i % palette.length] ?? theme.accent1;
		const x = padding + i * (boxW + gapX);
		const y = padding;

		// Connector arrow between sibling top-level nodes
		if (i < roots.length - 1) {
			const arrowX1 = x + boxW + 2;
			const arrowX2 = x + boxW + gapX - 2;
			const arrowY = y + rootH / 2;
			svg.appendChild(
				createSvg(doc, "line", {
					x1: formatNumberFixed(arrowX1),
					y1: formatNumberFixed(arrowY),
					x2: formatNumberFixed(arrowX2),
					y2: formatNumberFixed(arrowY),
					stroke: "#9ca3af",
					"stroke-width": 1.6,
				})
			);
		}

		svg.appendChild(
			createSvg(doc, "rect", {
				x: formatNumberFixed(x),
				y: formatNumberFixed(y),
				width: formatNumberFixed(boxW),
				height: formatNumberFixed(rootH),
				rx: 6,
				fill: color,
			})
		);
		svg.appendChild(
			createSvg(
				doc,
				"text",
				{
					x: formatNumberFixed(x + boxW / 2),
					y: formatNumberFixed(y + rootH / 2 + 4),
					"text-anchor": "middle",
					fill: getContrastTextColor(color),
					"font-size": 12,
					"font-weight": 600,
					"font-family": FONT_FAMILY,
				},
				root.text
			)
		);

		for (let c = 0; c < root.children.length; c += 1) {
			const child = root.children[c];
			if (!child) {
				continue;
			}
			const cy = y + rootH + 18 + c * (childH + childGapY);
			svg.appendChild(
				createSvg(doc, "line", {
					x1: formatNumberFixed(x + boxW / 2),
					y1: formatNumberFixed(c === 0 ? y + rootH : cy - childGapY),
					x2: formatNumberFixed(x + boxW / 2),
					y2: formatNumberFixed(cy),
					stroke: color,
					"stroke-width": 1.4,
				})
			);
			svg.appendChild(
				createSvg(doc, "rect", {
					x: formatNumberFixed(x + 4),
					y: formatNumberFixed(cy),
					width: formatNumberFixed(boxW - 8),
					height: formatNumberFixed(childH),
					rx: 5,
					fill: "#f9fafb",
					stroke: color,
					"stroke-width": 1.4,
				})
			);
			svg.appendChild(
				createSvg(
					doc,
					"text",
					{
						x: formatNumberFixed(x + boxW / 2),
						y: formatNumberFixed(cy + childH / 2 + 4),
						"text-anchor": "middle",
						fill: "#1f2937",
						"font-size": 11,
						"font-family": FONT_FAMILY,
					},
					child.text
				)
			);
		}
	}

	return svg;
}

export interface SmartArtInput {
	drawingXml?: string | null;
	dataXml?: string | null;
	theme?: OfficeThemeColors;
	doc?: Document;
	maxWidth?: number;
	padding?: number;
}

/**
 * Renders an Office SmartArt diagram from `diagrams/drawing*.xml` (preferred) with
 * automatic fallback to `diagrams/data*.xml` when `drawing*.xml` is absent.
 */
export function renderSmartArtToSvg(input: SmartArtInput): SVGSVGElement | null {
	const opts: SmartArtRenderOptions = {
		theme: input.theme,
		doc: input.doc,
		maxWidth: input.maxWidth,
		padding: input.padding,
	};

	if (input.drawingXml) {
		const rendered = renderSmartArtDrawingToSvg(input.drawingXml, opts);
		if (rendered) {
			return rendered;
		}
	}

	if (input.dataXml) {
		return renderSmartArtDataFallbackToSvg(input.dataXml, opts);
	}

	return null;
}
