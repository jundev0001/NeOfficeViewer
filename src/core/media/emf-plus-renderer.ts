import {
	createEmfPlusObjectAssembler,
	emfPlusUnitToPx,
	extractEmfPlusStream,
} from "./emf-extended";
import {
	applyMat,
	escXml,
	fmtNum,
	formatMatAttr,
	ID_MAT,
	invertMat,
	isNonUniformOrSheared,
	mulMat,
	resolveEmfDeviceRect,
	stripCtrlChars,
	SVG_NS,
	syncSvgClipGroups,
	uint8ToBase64,
	type EmfAffine,
} from "./emf-gdi-state";
import {
	applyWorldTransformRecord,
	buildArcPathD,
	buildBezierPathD,
	buildCardinalSplineD,
	buildEllipsePathD,
	buildEmfPlusTextTransform,
	buildPathD,
	buildPolyPathD,
	buildRectOrQuadClipInner,
	buildRectOrQuadMarkup,
	cloneEmfPlusState,
	createInitialEmfPlusState,
	EMFPLUS_REC,
	fmtOpacity,
	formatEmfPlusTextStyleAttrs,
	MAX_CLIP_COMBINED_LEN,
	MAX_DRAWABLES,
	MAX_RECTS,
	MAX_STATE_DEPTH,
	parseArgb,
	parseDrawDriverStringRecord,
	parseDrawImagePointsRecord,
	parseDrawImageRecord,
	parseDrawStringRecord,
	parseEmfPlusObject,
	PEN_DASH_PATTERNS,
	readPoints,
	readRect,
	resolveEmfPlusBrush,
	wrapEmfPlusTextLines,
	type EmfPlusBrush,
	type EmfPlusFont,
	type EmfPlusImageObj,
	type EmfPlusObject,
	type EmfPlusPen,
	type EmfPlusState,
} from "./emf-plus-parsers";
import type { MetafileDimensions } from "./metafile-decoder";

/**
 * Pure TypeScript composite EMF+ -> SVG renderer supporting vector primitives, Bezier paths,
 * linear gradients, affine transform/state/clip stacks, multi/cropped/parallelogram images,
 * and cross-platform/legacy-symbol text runs.
 */
export function tryRenderCompositeEmfPlusSvg(bytes: Uint8Array, dims: MetafileDimensions): string | null {
	const stream = extractEmfPlusStream(bytes);
	if (!stream) return null;

	const svgW = Math.max(1, Math.round(dims.width));
	const svgH = Math.max(1, Math.round(dims.height));
	let dpiX = 96;
	let dpiY = 96;

	const buildDevToSvg = (overrideDpiX?: number, overrideDpiY?: number): EmfAffine => {
		const { devOx, devOy, devW, devH } = resolveEmfDeviceRect(bytes, svgW, svgH, overrideDpiX, overrideDpiY);
		return { m11: svgW / devW, m12: 0, m21: 0, m22: svgH / devH, dx: -devOx * (svgW / devW), dy: -devOy * (svgH / devH) };
	};
	let devToSvg = buildDevToSvg();

	let state: EmfPlusState = createInitialEmfPlusState();
	const stateStack: Array<{ stackIndex: number; state: EmfPlusState }> = [];
	const objects = new Map<number, EmfPlusObject>();
	const defs: string[] = [];
	const body: string[] = [];
	const clipInnerById = new Map<string, string>();
	let activeClips: string[] = [];
	let nextGrad = 1;
	let nextClip = 1;
	let drawables = 0;
	let clearedPrior = false;
	let cachedXf: EmfAffine | null = null;

	const getPageMat = (st: EmfPlusState): EmfAffine => {
		const sx = emfPlusUnitToPx(st.pageUnit, dpiX) * st.pageScale;
		const sy = emfPlusUnitToPx(st.pageUnit, dpiY) * st.pageScale;
		return { m11: sx, m12: 0, m21: 0, m22: sy, dx: 0, dy: 0 };
	};

	const getXf = (): EmfAffine => {
		if (cachedXf) return cachedXf;
		cachedXf = mulMat(mulMat(mulMat(state.world, getPageMat(state)), state.baseMat), devToSvg);
		return cachedXf;
	};

	const emit = (markup: string): void => {
		if (state.clipEmpty || drawables >= MAX_DRAWABLES) return;
		activeClips = syncSvgClipGroups(activeClips, state.clipIds, body);
		body.push(markup);
		drawables++;
	};

	const applyClip = (inner: string, combineMode: number): void => {
		if (combineMode === 1 && state.clipEmpty) return;
		if (combineMode === 2 && !state.clipEmpty && state.clipIds.length === 0) return;
		if (combineMode !== 0 && combineMode !== 1 && combineMode !== 2) return;
		if (combineMode === 2 && !state.clipEmpty) {
			// Distributive law: (A1 ∩ ... ∩ Ak) ∪ C === (A1 ∪ C) ∩ ... ∩ (Ak ∪ C)
			const nextIds: string[] = [];
			for (const prevId of state.clipIds) {
				const prevInner = clipInnerById.get(prevId);
				if (!prevInner || prevInner.length + inner.length > MAX_CLIP_COMBINED_LEN) continue;
				const cid = `ec${nextClip++}`;
				const combined = prevInner + inner;
				clipInnerById.set(cid, combined);
				defs.push(`<clipPath id="${cid}">${combined}</clipPath>`);
				nextIds.push(cid);
			}
			state.clipIds = nextIds;
			return;
		}
		const cid = `ec${nextClip++}`;
		clipInnerById.set(cid, inner);
		defs.push(`<clipPath id="${cid}">${inner}</clipPath>`);
		if (combineMode === 1) {
			state.clipIds = [...state.clipIds, cid];
		} else {
			state.clipEmpty = false;
			state.clipIds = [cid];
		}
	};

	const emitLinearGradDef = (brush: Extract<EmfPlusBrush, { brushType: "linearGradient" }>, t: EmfAffine): string | null => {
		const x1 = brush.rx;
		const y1 = brush.ry;
		const x2 = brush.rx + brush.rw;
		const y2 = brush.ry + brush.rh;
		const gMat = brush.transform ? mulMat(brush.transform, t) : t;
		const [gx1, gy1] = applyMat(gMat, x1, y1);
		const [gx2, gy2] = applyMat(gMat, x2, y2);
		if (Math.hypot(x2 - x1, y2 - y1) < 1e-4 || Math.hypot(gx2 - gx1, gy2 - gy1) < 1e-4) return null;
		const id = `eg${nextGrad++}`;
		const spread = brush.wrapMode === 0 ? ' spreadMethod="repeat"'
			: brush.wrapMode >= 1 && brush.wrapMode <= 3 ? ' spreadMethod="reflect"' : "";
		const gradXf = formatMatAttr("gradientTransform", gMat);
		const stopsMarkup = brush.stops.map((st) => {
			const pct = fmtNum(st.offset * 100);
			const op = st.color.alpha < 0.998 ? ` stop-opacity="${fmtOpacity(st.color.alpha)}"` : "";
			return `<stop offset="${pct}%" stop-color="${st.color.hex}"${op}/>`;
		}).join("");
		defs.push(`<linearGradient id="${id}" gradientUnits="userSpaceOnUse" x1="${fmtNum(x1)}" y1="${fmtNum(y1)}" x2="${fmtNum(x2)}" y2="${fmtNum(y2)}"${gradXf}${spread}>${stopsMarkup}</linearGradient>`);
		return id;
	};

	const brushFillAttrs = (brush: EmfPlusBrush | null, t: EmfAffine, fillRule?: "evenodd" | "nonzero"): string | null => {
		if (!brush) return null;
		const ruleAttr = fillRule ? ` fill-rule="${fillRule}"` : "";
		if (brush.brushType === "solid") {
			if (brush.color.alpha <= 0) return null;
			const op = brush.color.alpha < 0.998 ? ` fill-opacity="${fmtOpacity(brush.color.alpha)}"` : "";
			return ` fill="${brush.color.hex}"${op}${ruleAttr}`;
		}
		const gid = emitLinearGradDef(brush, t);
		if (gid) return ` fill="url(#${gid})"${ruleAttr}`;
		const fallback = brush.stops[0]?.color;
		if (!fallback || fallback.alpha <= 0) return null;
		const op = fallback.alpha < 0.998 ? ` fill-opacity="${fmtOpacity(fallback.alpha)}"` : "";
		return ` fill="${fallback.hex}"${op}${ruleAttr}`;
	};

	const resolvePenStroke = (pen: EmfPlusPen | null, t: EmfAffine): { geomMat: EmfAffine; attrs: string } | null => {
		if (!pen) return null;
		const useElementXf = pen.unit === 0 && pen.width > 0 && isNonUniformOrSheared(t)
			&& Math.abs(t.m11 * t.m22 - t.m12 * t.m21) > 1e-9;
		const paintMat = useElementXf ? ID_MAT : t;
		let strokePaint: string;
		let strokeOpacity = "";
		if (pen.brush.brushType === "solid") {
			if (pen.brush.color.alpha <= 0) return null;
			strokePaint = pen.brush.color.hex;
			if (pen.brush.color.alpha < 0.998) strokeOpacity = ` stroke-opacity="${fmtOpacity(pen.brush.color.alpha)}"`;
		} else {
			const gid = emitLinearGradDef(pen.brush, paintMat);
			if (gid) strokePaint = `url(#${gid})`;
			else {
				const fb = pen.brush.stops[0]?.color;
				if (!fb || fb.alpha <= 0) return null;
				strokePaint = fb.hex;
				if (fb.alpha < 0.998) strokeOpacity = ` stroke-opacity="${fmtOpacity(fb.alpha)}"`;
			}
		}

		const devSc = (Math.abs(devToSvg.m11) + Math.abs(devToSvg.m22)) / 2;
		const avgSc = (Math.hypot(t.m11, t.m12) + Math.hypot(t.m21, t.m22)) / 2;
		const sw = useElementXf
			? pen.width
			: pen.width <= 0
				? Math.max(0.5, devSc)
				: pen.unit === 0
					? Math.max(0.25, pen.width * avgSc)
					: Math.max(0.25, pen.width * emfPlusUnitToPx(pen.unit, (dpiX + dpiY) / 2) * devSc);

		let a = ` fill="none" stroke="${strokePaint}"${strokeOpacity} stroke-width="${fmtNum(sw)}"`;
		if (pen.lineCap !== "butt") a += ` stroke-linecap="${pen.lineCap}"`;
		if (pen.lineJoin !== "miter") a += ` stroke-linejoin="${pen.lineJoin}"`;
		if (pen.miterLimit !== undefined && pen.lineJoin === "miter") a += ` stroke-miterlimit="${fmtNum(pen.miterLimit)}"`;
		const pat = pen.lineStyle === 5 && pen.dashArray?.length ? pen.dashArray : PEN_DASH_PATTERNS[pen.lineStyle];
		if (pat) {
			const dashUnit = useElementXf ? sw : Math.max(1, sw);
			const dashMin = useElementXf ? 1e-4 : 0.5;
			a += ` stroke-dasharray="${pat.map((d) => fmtNum(Math.max(dashMin, d * dashUnit))).join(" ")}"`;
			if (pen.dashOffset !== 0) a += ` stroke-dashoffset="${fmtNum(pen.dashOffset * dashUnit)}"`;
		}
		if (useElementXf) a += formatMatAttr("transform", t);
		return { geomMat: useElementXf ? ID_MAT : t, attrs: a };
	};

	const emitImagePlacement = (
		img: EmfPlusImageObj,
		srcUnit: number,
		rawSx: number,
		rawSy: number,
		rawSw: number,
		rawSh: number,
		p0: [number, number],
		p1: [number, number],
		p2: [number, number]
	): void => {
		const imgW = img.raster.width;
		const imgH = img.raster.height;
		if (imgW <= 0 || imgH <= 0) return;

		let sx = rawSx, sy = rawSy, sw = rawSw, sh = rawSh;
		if (!Number.isFinite(sx) || !Number.isFinite(sy) || !Number.isFinite(sw) || !Number.isFinite(sh) || Math.abs(sw) < 1e-6 || Math.abs(sh) < 1e-6) {
			sx = 0; sy = 0; sw = imgW; sh = imgH;
		} else if (srcUnit >= 3 && srcUnit <= 6) {
			const ux = emfPlusUnitToPx(srcUnit, dpiX);
			const uy = emfPlusUnitToPx(srcUnit, dpiY);
			sx *= ux; sy *= uy; sw *= ux; sh *= uy;
		}

		const t = getXf();
		const [q0x, q0y] = applyMat(t, p0[0], p0[1]);
		const [q1x, q1y] = applyMat(t, p1[0], p1[1]);
		const [q2x, q2y] = applyMat(t, p2[0], p2[1]);
		const ux = q1x - q0x, uy = q1y - q0y;
		const vx = q2x - q0x, vy = q2y - q0y;
		if (Math.abs(ux * vy - uy * vx) < 1e-6) return;

		const href = (img.dataUri ??= `data:${img.raster.mimeType};base64,${uint8ToBase64(img.raster.bytes)}`);
		const tolX = Math.min(0.51, imgW * 0.05), tolY = Math.min(0.51, imgH * 0.05);
		const tolW = Math.min(1, imgW * 0.02), tolH = Math.min(1, imgH * 0.02);
		const isCropped = sx < -0.51 || sx > tolX || sy < -0.51 || sy > tolY || Math.abs(sw - imgW) > tolW || Math.abs(sh - imgH) > tolH || sw < 0 || sh < 0;
		const isAxisAligned = Math.abs(uy) < 1e-6 && Math.abs(vx) < 1e-6 && ux > 0 && vy > 0;

		if (!isCropped && isAxisAligned) {
			emit(`<image href="${href}" x="${fmtNum(q0x)}" y="${fmtNum(q0y)}" width="${fmtNum(ux)}" height="${fmtNum(vy)}" preserveAspectRatio="none"/>`);
			return;
		}

		const a = ux / sw;
		const b = uy / sw;
		const c = vx / sh;
		const d = vy / sh;
		const e = q0x - a * sx - c * sy;
		const f = q0y - b * sx - d * sy;
		const imgTag = `<image href="${href}" x="0" y="0" width="${imgW}" height="${imgH}" preserveAspectRatio="none" transform="matrix(${fmtNum(a)} ${fmtNum(b)} ${fmtNum(c)} ${fmtNum(d)} ${fmtNum(e)} ${fmtNum(f)})"/>`;

		if (isCropped) {
			const cid = `ec${nextClip++}`;
			const [q3x, q3y] = [q1x + vx, q1y + vy];
			const clipInner = isAxisAligned
				? `<rect x="${fmtNum(q0x)}" y="${fmtNum(q0y)}" width="${fmtNum(ux)}" height="${fmtNum(vy)}"/>`
				: `<path d="M${fmtNum(q0x)} ${fmtNum(q0y)}L${fmtNum(q1x)} ${fmtNum(q1y)}L${fmtNum(q3x)} ${fmtNum(q3y)}L${fmtNum(q2x)} ${fmtNum(q2y)}Z"/>`;
			defs.push(`<clipPath id="${cid}">${clipInner}</clipPath>`);
			emit(`<g clip-path="url(#${cid})">${imgTag}</g>`);
		} else {
			emit(imgTag);
		}
	};

	const computeFontPx = (font: EmfPlusFont, t: EmfAffine, extraScaleY = 1): number => {
		if (font.sizeUnit === 0 || font.sizeUnit === 2) return Math.max(1, font.emSize * Math.hypot(t.m21, t.m22));
		const worldBase = mulMat(state.world, state.baseMat);
		const worldScY = Math.hypot(worldBase.m21, worldBase.m22) || 1;
		return Math.max(1, font.emSize * emfPlusUnitToPx(font.sizeUnit, dpiY) * worldScY * extraScaleY * Math.abs(devToSvg.m22));
	};

	const registerObject = (id: number, type: number, data: Uint8Array): void => {
		const slot = id & 0xff;
		const parsed = parseEmfPlusObject(type, data);
		if (parsed) objects.set(slot, parsed);
		else objects.delete(slot);
	};

	const assembler = createEmfPlusObjectAssembler(registerObject);
	const sv = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);

	for (let pos = 0; pos + 12 <= stream.byteLength && drawables < MAX_DRAWABLES; ) {
		const recType = sv.getUint16(pos, true);
		const flags = sv.getUint16(pos + 2, true);
		const recSize = sv.getUint32(pos + 4, true);
		const recDataSize = sv.getUint32(pos + 8, true);
		if (recSize < 12 || pos + recSize > stream.byteLength) break;
		const dStart = pos + 12;
		const sliceLen = Math.min(recDataSize, recSize - 12);
		const slice = stream.subarray(dStart, dStart + sliceLen);
		const dv = new DataView(slice.buffer, slice.byteOffset, slice.byteLength);

		try {
			switch (recType) {
				case EMFPLUS_REC.HEADER: {
					if (slice.byteLength >= 16) {
						const dx = dv.getUint32(8, true);
						const dy = dv.getUint32(12, true);
						if (dx > 0 && dx < 10000 && dy > 0 && dy < 10000) {
							dpiX = dx;
							dpiY = dy;
							devToSvg = buildDevToSvg(dpiX, dpiY);
							cachedXf = null;
						}
					}
					break;
				}
				case EMFPLUS_REC.EOF:
					pos = stream.byteLength;
					continue;
				case EMFPLUS_REC.OBJECT:
					assembler.feed(flags, slice);
					break;
				case EMFPLUS_REC.CLEAR: {
					if (slice.byteLength >= 4 && !state.clipEmpty) {
						const c = parseArgb(dv.getUint32(0, true));
						if (state.clipIds.length === 0) {
							if (drawables > 0) clearedPrior = true;
							body.length = 0;
							activeClips = [];
							drawables = 0;
						}
						if (c.alpha > 0) {
							const op = c.alpha < 0.998 ? ` fill-opacity="${fmtOpacity(c.alpha)}"` : "";
							emit(`<rect x="0" y="0" width="${svgW}" height="${svgH}" fill="${c.hex}"${op}/>`);
						}
					}
					break;
				}
				case EMFPLUS_REC.FILL_RECTS: {
					if (slice.byteLength >= 8) {
						const t = getXf();
						const fill = brushFillAttrs(resolveEmfPlusBrush(flags, dv.getUint32(0, true), objects), t);
						const count = Math.min(dv.getUint32(4, true), MAX_RECTS);
						const comp = (flags & 0x4000) !== 0;
						const step = comp ? 8 : 16;
						if (fill && count > 0) {
							for (let i = 0; i < count && 8 + (i + 1) * step <= slice.byteLength && drawables < MAX_DRAWABLES; i++) {
								const rect = readRect(dv, 8 + i * step, comp);
								const markup = rect ? buildRectOrQuadMarkup(rect, t, fill) : null;
								if (markup) emit(markup);
							}
						}
					}
					break;
				}
				case EMFPLUS_REC.DRAW_RECTS: {
					if (slice.byteLength >= 4) {
						const penObj = objects.get(flags & 0xff);
						const t = getXf();
						const stroke = penObj?.kind === "pen" ? resolvePenStroke(penObj, t) : null;
						const count = Math.min(dv.getUint32(0, true), MAX_RECTS);
						const comp = (flags & 0x4000) !== 0;
						const step = comp ? 8 : 16;
						if (stroke && count > 0) {
							for (let i = 0; i < count && 4 + (i + 1) * step <= slice.byteLength && drawables < MAX_DRAWABLES; i++) {
								const rect = readRect(dv, 4 + i * step, comp);
								const markup = rect ? buildRectOrQuadMarkup(rect, stroke.geomMat, stroke.attrs) : null;
								if (markup) emit(markup);
							}
						}
					}
					break;
				}
				case EMFPLUS_REC.FILL_POLYGON: {
					if (slice.byteLength >= 8) {
						const t = getXf();
						const fillRule = (flags & 0x2000) !== 0 ? "nonzero" : "evenodd";
						const fill = brushFillAttrs(resolveEmfPlusBrush(flags, dv.getUint32(0, true), objects), t, fillRule);
						const count = dv.getUint32(4, true);
						const pts = fill ? readPoints(slice, dv, 8, count, flags)?.points : null;
						if (fill && pts && pts.length >= 2) {
							emit(`<path d="${buildPolyPathD(pts, t, true)}"${fill}/>`);
						}
					}
					break;
				}
				case EMFPLUS_REC.DRAW_LINES: {
					if (slice.byteLength >= 4) {
						const penObj = objects.get(flags & 0xff);
						const t = getXf();
						const stroke = penObj?.kind === "pen" ? resolvePenStroke(penObj, t) : null;
						const count = dv.getUint32(0, true);
						const pts = stroke ? readPoints(slice, dv, 4, count, flags)?.points : null;
						if (stroke && pts && pts.length >= 2) {
							emit(`<path d="${buildPolyPathD(pts, stroke.geomMat, (flags & 0x2000) !== 0)}"${stroke.attrs}/>`);
						}
					}
					break;
				}
				case EMFPLUS_REC.FILL_ELLIPSE:
				case EMFPLUS_REC.DRAW_ELLIPSE: {
					const isFill = recType === EMFPLUS_REC.FILL_ELLIPSE;
					const rect = readRect(dv, isFill ? 4 : 0, (flags & 0x4000) !== 0);
					if (rect) {
						const [x, y, w, h] = rect;
						const rxL = Math.abs(w) / 2, ryL = Math.abs(h) / 2;
						if (rxL > 0 && ryL > 0) {
							const t = getXf();
							let geomMat = t;
							let paint: string | null;
							if (isFill) {
								paint = slice.byteLength >= 4 ? brushFillAttrs(resolveEmfPlusBrush(flags, dv.getUint32(0, true), objects), t) : null;
							} else {
								const p = objects.get(flags & 0xff);
								const stroke = p?.kind === "pen" ? resolvePenStroke(p, t) : null;
								paint = stroke?.attrs ?? null;
								if (stroke) geomMat = stroke.geomMat;
							}
							if (paint) {
								const cxL = x + w / 2, cyL = y + h / 2;
								if (Math.abs(geomMat.m12) > 1e-6 || Math.abs(geomMat.m21) > 1e-6) {
									emit(`<path d="${buildEllipsePathD(geomMat, cxL, cyL, rxL, ryL)}"${paint}/>`);
								} else {
									const [cx, cy] = applyMat(geomMat, cxL, cyL);
									emit(`<ellipse cx="${fmtNum(cx)}" cy="${fmtNum(cy)}" rx="${fmtNum(rxL * Math.abs(geomMat.m11))}" ry="${fmtNum(ryL * Math.abs(geomMat.m22))}"${paint}/>`);
								}
							}
						}
					}
					break;
				}
				case EMFPLUS_REC.FILL_PIE:
				case EMFPLUS_REC.DRAW_PIE:
				case EMFPLUS_REC.DRAW_ARC: {
					const isFill = recType === EMFPLUS_REC.FILL_PIE;
					const isPie = recType !== EMFPLUS_REC.DRAW_ARC;
					const angOff = isFill ? 4 : 0;
					const rectOff = angOff + 8;
					if (slice.byteLength >= rectOff + ((flags & 0x4000) !== 0 ? 8 : 16)) {
						const startAngle = dv.getFloat32(angOff, true);
						const sweepAngle = dv.getFloat32(angOff + 4, true);
						const rect = readRect(dv, rectOff, (flags & 0x4000) !== 0);
						if (rect) {
							const [x, y, w, h] = rect;
							const rxL = Math.abs(w) / 2, ryL = Math.abs(h) / 2;
							if (rxL > 0 && ryL > 0) {
								const t = getXf();
								let geomMat = t;
								let paint: string | null;
								if (isFill) {
									paint = brushFillAttrs(resolveEmfPlusBrush(flags, dv.getUint32(0, true), objects), t);
								} else {
									const p = objects.get(flags & 0xff);
									const stroke = p?.kind === "pen" ? resolvePenStroke(p, t) : null;
									paint = stroke?.attrs ?? null;
									if (stroke) geomMat = stroke.geomMat;
								}
								const d = paint ? buildArcPathD(geomMat, x + w / 2, y + h / 2, rxL, ryL, startAngle, sweepAngle, isPie) : "";
								if (paint && d) emit(`<path d="${d}"${paint}/>`);
							}
						}
					}
					break;
				}
				case EMFPLUS_REC.FILL_PATH: {
					if (slice.byteLength >= 4) {
						const pathObj = objects.get(flags & 0xff);
						if (pathObj?.kind === "path") {
							const t = getXf();
							const fill = brushFillAttrs(resolveEmfPlusBrush(flags, dv.getUint32(0, true), objects), t, "evenodd");
							const d = fill ? buildPathD(pathObj, t) : "";
							if (fill && d) emit(`<path d="${d}"${fill}/>`);
						}
					}
					break;
				}
				case EMFPLUS_REC.DRAW_PATH: {
					if (slice.byteLength >= 4) {
						const pathObj = objects.get(flags & 0xff);
						const penObj = objects.get(dv.getUint32(0, true) & 0xff);
						if (pathObj?.kind === "path" && penObj?.kind === "pen") {
							const t = getXf();
							const stroke = resolvePenStroke(penObj, t);
							const d = stroke ? buildPathD(pathObj, stroke.geomMat) : "";
							if (stroke && d) emit(`<path d="${d}"${stroke.attrs}/>`);
						}
					}
					break;
				}
				case EMFPLUS_REC.FILL_CLOSED_CURVE: {
					if (slice.byteLength >= 12) {
						const t = getXf();
						const fillRule = (flags & 0x2000) !== 0 ? "nonzero" : "evenodd";
						const fill = brushFillAttrs(resolveEmfPlusBrush(flags, dv.getUint32(0, true), objects), t, fillRule);
						const tension = dv.getFloat32(4, true);
						const count = dv.getUint32(8, true);
						const pts = fill ? readPoints(slice, dv, 12, count, flags)?.points : null;
						if (fill && pts && pts.length >= 2) {
							const d = buildCardinalSplineD(t, pts, tension, true);
							if (d) emit(`<path d="${d}"${fill}/>`);
						}
					}
					break;
				}
				case EMFPLUS_REC.DRAW_CLOSED_CURVE: {
					if (slice.byteLength >= 8) {
						const penObj = objects.get(flags & 0xff);
						const t = getXf();
						const stroke = penObj?.kind === "pen" ? resolvePenStroke(penObj, t) : null;
						const tension = dv.getFloat32(0, true);
						const count = dv.getUint32(4, true);
						const pts = stroke ? readPoints(slice, dv, 8, count, flags)?.points : null;
						if (stroke && pts && pts.length >= 2) {
							const d = buildCardinalSplineD(stroke.geomMat, pts, tension, true);
							if (d) emit(`<path d="${d}"${stroke.attrs}/>`);
						}
					}
					break;
				}
				case EMFPLUS_REC.DRAW_CURVE: {
					if (slice.byteLength >= 16) {
						const penObj = objects.get(flags & 0xff);
						const t = getXf();
						const stroke = penObj?.kind === "pen" ? resolvePenStroke(penObj, t) : null;
						const tension = dv.getFloat32(0, true);
						const startIdx = dv.getUint32(4, true);
						const numSegs = dv.getUint32(8, true);
						const count = dv.getUint32(12, true);
						const pts = stroke ? readPoints(slice, dv, 16, count, flags)?.points : null;
						if (stroke && pts && pts.length >= 2) {
							const d = buildCardinalSplineD(stroke.geomMat, pts, tension, false, startIdx, numSegs);
							if (d) emit(`<path d="${d}"${stroke.attrs}/>`);
						}
					}
					break;
				}
				case EMFPLUS_REC.DRAW_BEZIERS: {
					if (slice.byteLength >= 4) {
						const penObj = objects.get(flags & 0xff);
						const t = getXf();
						const stroke = penObj?.kind === "pen" ? resolvePenStroke(penObj, t) : null;
						const count = dv.getUint32(0, true);
						const pts = stroke ? readPoints(slice, dv, 4, count, flags)?.points : null;
						const d = stroke && pts ? buildBezierPathD(pts, stroke.geomMat) : "";
						if (stroke && d) emit(`<path d="${d}"${stroke.attrs}/>`);
					}
					break;
				}
				case EMFPLUS_REC.DRAW_IMAGE:
				case EMFPLUS_REC.DRAW_IMAGE_POINTS: {
					const imgRec = recType === EMFPLUS_REC.DRAW_IMAGE
						? parseDrawImageRecord(slice, dv, flags, objects)
						: parseDrawImagePointsRecord(slice, dv, flags, objects);
					if (imgRec) {
						emitImagePlacement(imgRec.img, imgRec.srcUnit, imgRec.sx, imgRec.sy, imgRec.sw, imgRec.sh, imgRec.p0, imgRec.p1, imgRec.p2);
					}
					break;
				}
				case EMFPLUS_REC.DRAW_STRING: {
					const rec = parseDrawStringRecord(slice, dv, flags, objects);
					if (!rec) break;
					const { font, brush, sf, layout, clean } = rec;
					const t = getXf();
					const [lx, ly, lw, lh] = layout;
					const align = sf?.alignment ?? 0;
					const lineAlign = sf?.lineAlignment ?? 0;
					const anchorX = align === 1 && lw > 0 ? lx + lw / 2 : align === 2 && lw > 0 ? lx + lw : lx;
					const anchorY = lineAlign === 1 && lh > 0 ? ly + lh / 2 : lineAlign === 2 && lh > 0 ? ly + lh : ly;
					const [sx, sy] = applyMat(t, anchorX, anchorY);
					const fs = computeFontPx(font, t);
					const anchorAttr = align === 1 ? ' text-anchor="middle"' : align === 2 ? ' text-anchor="end"' : "";
					const baseAttr = lineAlign === 1 ? ' dominant-baseline="central"' : lineAlign === 2 ? ' dominant-baseline="text-after-edge"' : ' dominant-baseline="text-before-edge"';
					const textXf = buildEmfPlusTextTransform(t, sx, sy);
					const xfAttr = textXf.attr;
					const invTextMat = textXf.mat ? invertMat(textXf.mat) : null;
					const fill = brushFillAttrs(brush, invTextMat ? mulMat(t, invTextMat) : t);
					if (!fill) break;

					const sfFlags = sf?.flags ?? 0;
					const noWrap = (sfFlags & 0x00001000) !== 0;
					const lineLimit = (sfFlags & 0x00002000) !== 0;
					const noClip = (sfFlags & 0x00004000) !== 0;
					const scaleY = Math.hypot(t.m21, t.m22) || 1;
					const maxLineW = !noWrap && lw > 0 ? lw * scaleY : 0;
					const lines = wrapEmfPlusTextLines(clean, fs, maxLineW, lineLimit, lh, scaleY);
					if (!lines) break;

					const lineStep = fs * 1.2;
					let textMarkup: string;
					if (lines.length <= 1) {
						const styled = formatEmfPlusTextStyleAttrs(font, lines[0] ?? "");
						textMarkup = `<text x="${fmtNum(sx)}" y="${fmtNum(sy)}"${fill} font-family="${escXml(styled.fontFamily, true)}" font-size="${fmtNum(fs)}"${styled.extraAttrs}${anchorAttr}${baseAttr}${xfAttr}>${styled.innerMarkup}</text>`;
					} else {
						const startY = lineAlign === 1
							? sy - ((lines.length - 1) * lineStep) / 2
							: lineAlign === 2 ? sy - (lines.length - 1) * lineStep : sy;
						const firstStyled = formatEmfPlusTextStyleAttrs(font, lines[0] ?? "");
						const tspans = lines.map((ln, idx) => {
							const s = idx === 0 ? firstStyled : formatEmfPlusTextStyleAttrs(font, ln);
							return idx === 0
								? `<tspan x="${fmtNum(sx)}" dy="0">${s.innerMarkup}</tspan>`
								: `<tspan x="${fmtNum(sx)}" dy="${fmtNum(lineStep)}">${s.innerMarkup}</tspan>`;
						}).join("");
						textMarkup = `<text x="${fmtNum(sx)}" y="${fmtNum(startY)}"${fill} font-family="${escXml(firstStyled.fontFamily, true)}" font-size="${fmtNum(fs)}"${firstStyled.extraAttrs}${anchorAttr}${baseAttr}${xfAttr}>${tspans}</text>`;
					}
					if (!noClip && lw > 0 && lh > 0) {
						const cid = `ec${nextClip++}`;
						defs.push(`<clipPath id="${cid}">${buildRectOrQuadClipInner(layout, t)}</clipPath>`);
						emit(`<g clip-path="url(#${cid})">${textMarkup}</g>`);
					} else {
						emit(textMarkup);
					}
					break;
				}
				case EMFPLUS_REC.DRAW_DRIVER_STRING: {
					const rec = parseDrawDriverStringRecord(slice, dv, flags, objects);
					if (!rec) break;
					const { font, brush, driverMat, realizedAdvance, glyphCount, rawChars, clean, posOff, gx0, gy0 } = rec;
					const t = mulMat(driverMat, getXf());
					const fs = computeFontPx(font, t, Math.hypot(driverMat.m21, driverMat.m22) || 1);
					const [sx0, sy0] = applyMat(t, gx0, gy0);
					const textXf = buildEmfPlusTextTransform(t, sx0, sy0);
					const xfAttr = textXf.attr;

					if (realizedAdvance || glyphCount === 1) {
						const invTextMat = textXf.mat ? invertMat(textXf.mat) : null;
						const fill = brushFillAttrs(brush, invTextMat ? mulMat(t, invTextMat) : t);
						if (!fill) break;
						const styled = formatEmfPlusTextStyleAttrs(font, clean);
						emit(`<text x="${fmtNum(sx0)}" y="${fmtNum(sy0)}"${fill} font-family="${escXml(styled.fontFamily, true)}" font-size="${fmtNum(fs)}"${styled.extraAttrs} dominant-baseline="alphabetic"${xfAttr}>${styled.innerMarkup}</text>`);
					} else {
						const styledBase = formatEmfPlusTextStyleAttrs(font, clean);
						const scY = Math.hypot(t.m21, t.m22);
						const useMatrix = Boolean(xfAttr) && scY > 1e-6;
						const glyphMat: EmfAffine | null = useMatrix
							? { m11: t.m11 / scY, m12: t.m12 / scY, m21: t.m21 / scY, m22: t.m22 / scY, dx: t.dx, dy: t.dy }
							: null;
						const invGlyphMat = glyphMat ? invertMat(glyphMat) : null;
						const fill = brushFillAttrs(brush, invGlyphMat ? mulMat(t, invGlyphMat) : t);
						if (!fill) break;
						const tspans: string[] = [];
						for (let i = 0; i < glyphCount; i++) {
							const ch = stripCtrlChars(rawChars[i] ?? "");
							if (!ch) continue;
							const gx = dv.getFloat32(posOff + i * 8, true);
							const gy = dv.getFloat32(posOff + i * 8 + 4, true);
							if (!Number.isFinite(gx) || !Number.isFinite(gy)) continue;
							const [px, py] = useMatrix ? [gx * scY, gy * scY] : applyMat(t, gx, gy);
							const s = formatEmfPlusTextStyleAttrs(font, ch);
							tspans.push(`<tspan x="${fmtNum(px)}" y="${fmtNum(py)}">${s.innerMarkup}</tspan>`);
						}
						if (tspans.length > 0) {
							const matAttr = glyphMat
								? ` transform="matrix(${fmtNum(glyphMat.m11)} ${fmtNum(glyphMat.m12)} ${fmtNum(glyphMat.m21)} ${fmtNum(glyphMat.m22)} ${fmtNum(glyphMat.dx)} ${fmtNum(glyphMat.dy)})"`
								: "";
							emit(`<text${fill} font-family="${escXml(styledBase.fontFamily, true)}" font-size="${fmtNum(fs)}"${styledBase.extraAttrs} dominant-baseline="alphabetic"${matAttr}>${tspans.join("")}</text>`);
						}
					}
					break;
				}
				case EMFPLUS_REC.SAVE: {
					if (slice.byteLength >= 4 && stateStack.length < MAX_STATE_DEPTH) {
						stateStack.push({ stackIndex: dv.getUint32(0, true), state: cloneEmfPlusState(state) });
					}
					break;
				}
				case EMFPLUS_REC.RESTORE:
				case EMFPLUS_REC.END_CONTAINER: {
					if (slice.byteLength >= 4) {
						const targetIdx = dv.getUint32(0, true);
						for (let i = stateStack.length - 1; i >= 0; i--) {
							if (stateStack[i]?.stackIndex === targetIdx) {
								state = stateStack[i]!.state;
								stateStack.length = i;
								cachedXf = null;
								break;
							}
						}
					}
					break;
				}
				case EMFPLUS_REC.BEGIN_CONTAINER: {
					if (slice.byteLength >= 36 && stateStack.length < MAX_STATE_DEPTH) {
						const dest = readRect(dv, 0, false);
						const src = readRect(dv, 16, false);
						const stackIndex = dv.getUint32(32, true);
						stateStack.push({ stackIndex, state: cloneEmfPlusState(state) });
						if (dest && src && Math.abs(src[2]) > 1e-6 && Math.abs(src[3]) > 1e-6) {
							const sx = dest[2] / src[2];
							const sy = dest[3] / src[3];
							const localToParent: EmfAffine = {
								m11: sx, m12: 0, m21: 0, m22: sy,
								dx: dest[0] - src[0] * sx, dy: dest[1] - src[1] * sy,
							};
							const parentDevXf = mulMat(mulMat(state.world, getPageMat(state)), state.baseMat);
							state.baseMat = mulMat(localToParent, parentDevXf);
							state.world = { ...ID_MAT };
							state.pageUnit = 2;
							state.pageScale = 1;
							cachedXf = null;
						}
					}
					break;
				}
				case EMFPLUS_REC.BEGIN_CONTAINER_NO_PARAMS: {
					if (slice.byteLength >= 4 && stateStack.length < MAX_STATE_DEPTH) {
						stateStack.push({ stackIndex: dv.getUint32(0, true), state: cloneEmfPlusState(state) });
						state.baseMat = mulMat(mulMat(state.world, getPageMat(state)), state.baseMat);
						state.world = { ...ID_MAT };
						state.pageUnit = 2;
						state.pageScale = 1;
						cachedXf = null;
					}
					break;
				}
				case EMFPLUS_REC.SET_WORLD_TRANSFORM:
				case EMFPLUS_REC.RESET_WORLD_TRANSFORM:
				case EMFPLUS_REC.MULTIPLY_WORLD_TRANSFORM:
				case EMFPLUS_REC.TRANSLATE_WORLD_TRANSFORM:
				case EMFPLUS_REC.SCALE_WORLD_TRANSFORM:
				case EMFPLUS_REC.ROTATE_WORLD_TRANSFORM: {
					const nextWorld = applyWorldTransformRecord(recType, flags, slice, dv, state.world);
					if (nextWorld) { state.world = nextWorld; cachedXf = null; }
					break;
				}
				case EMFPLUS_REC.SET_PAGE_TRANSFORM: {
					if (slice.byteLength >= 4) {
						const sc = dv.getFloat32(0, true);
						state.pageUnit = flags & 0xff;
						state.pageScale = Number.isFinite(sc) && sc > 1e-6 && sc < 1e6 ? sc : 1;
						cachedXf = null;
					}
					break;
				}
				case EMFPLUS_REC.RESET_CLIP: {
					state.clipIds = [];
					state.clipEmpty = false;
					break;
				}
				case EMFPLUS_REC.SET_CLIP_RECT: {
					const rect = readRect(dv, 0, false);
					if (rect) {
						const [, , w, h] = rect;
						const mode = (flags >>> 8) & 0x0f;
						if (Math.abs(w) <= 1e-6 || Math.abs(h) <= 1e-6) {
							if (mode === 0) {
								state.clipIds = [];
								state.clipEmpty = true;
							} else if (mode === 1) {
								state.clipEmpty = true;
							}
						} else {
							applyClip(buildRectOrQuadClipInner(rect, getXf()), mode);
						}
					}
					break;
				}
				case EMFPLUS_REC.SET_CLIP_PATH: {
					const pathObj = objects.get(flags & 0xff);
					if (pathObj?.kind === "path") {
						const mode = (flags >>> 8) & 0x0f;
						const d = buildPathD(pathObj, getXf());
						if (d) {
							applyClip(`<path d="${d}" clip-rule="evenodd"/>`, mode);
						} else if (mode === 0) {
							state.clipIds = [];
							state.clipEmpty = true;
						} else if (mode === 1) {
							state.clipEmpty = true;
						}
					}
					break;
				}
				default:
					break;
			}
		} catch { /* skip malformed record */ }

		pos += recSize;
	}

	assembler.finalizeAll();
	if (drawables === 0 && !clearedPrior) return null;
	for (let i = activeClips.length - 1; i >= 0; i--) body.push("</g>");
	return `<svg xmlns="${SVG_NS}" viewBox="0 0 ${svgW} ${svgH}" width="${svgW}px" height="${svgH}px">${defs.length && body.length ? `<defs>${defs.join("")}</defs>` : ""}${body.join("")}</svg>`;
}
