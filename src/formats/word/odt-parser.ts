import { CorruptedDocumentError, type SanitizationReport } from "../../contracts/types";
import {
	assignHeadingIdsAndBuildOutline,
	renderLegacyDocToDom,
	renderLegacyDocToMarkdown,
	renderLegacyDocToPlainText,
	runsToPlainText,
	type LegacyDocAlignment,
	type LegacyDocBlock,
	type LegacyDocBookmark,
	type LegacyDocDocument,
	type LegacyDocFootnote,
	type LegacyDocImage,
	type LegacyDocListItem,
	type LegacyDocParagraphBlock,
	type LegacyDocRenderOptions,
	type LegacyDocRun,
	type LegacyDocRunStyle,
	type LegacyDocTableCell,
	type LegacyDocTableRow,
} from "../../core/legacy-doc";
import {
	extractOdfInlineText,
	normalizeOdfColor,
	openOdfPackage,
	parseOdfLengthToPt,
	sanitizeOdfImageAsset,
	type OpenedOdfPackage,
} from "../../utils/odf-helpers";
import {
	findDirectChild,
	findFirstDescendant,
	getAttrByLocalName,
	getDirectChildren,
	getLocalName,
} from "../../utils/ooxml-helpers";

export interface ParsedOdtResult {
	document: LegacyDocDocument;
	sanitizationReport: SanitizationReport;
}

const MAX_STYLE_INHERITANCE_DEPTH = 16;
const MAX_TABLE_COL_REPEAT = 64;
const MAX_TABLE_SPAN = 64;
const MAX_ODF_SPACES = 256;

interface OdtTextProps {
	bold?: boolean;
	italic?: boolean;
	underline?: boolean;
	strike?: boolean;
	script?: "sup" | "sub" | "none";
	fontSizePt?: number;
	color?: string;
	fontName?: string;
}

interface OdtParagraphProps {
	alignment?: LegacyDocAlignment;
	indentLeftPt?: number;
	spaceBeforePt?: number;
	spaceAfterPt?: number;
	pageBreakBefore?: boolean;
}

interface RawOdtStyle {
	name: string;
	family: string;
	parentStyleName?: string;
	defaultOutlineLevel?: number;
	textProps: OdtTextProps;
	paragraphProps: OdtParagraphProps;
}

interface ResolvedOdtStyle {
	defaultOutlineLevel?: number;
	textProps: OdtTextProps;
	paragraphProps: OdtParagraphProps;
}

interface OdtListLevelDef {
	ordered: boolean;
	bulletChar?: string;
}

interface OdtStyleRegistry {
	stylesByFamilyAndName: Map<string, RawOdtStyle>;
	stylesByName: Map<string, RawOdtStyle>;
	resolvedCache: Map<string, ResolvedOdtStyle>;
	listStyles: Map<string, Map<number, OdtListLevelDef>>;
	fontFaceMap: Map<string, string>;
	fonts: Set<string>;
}

interface InternalRun {
	run: LegacyDocRun;
	fromXmlText: boolean;
}

interface OdtParseContext {
	pkg: OpenedOdfPackage;
	styles: OdtStyleRegistry;
	images: LegacyDocImage[];
	imagesByPath: Map<string, LegacyDocImage>;
	imagesById: Map<string, LegacyDocImage>;
	altByImageId: Map<string, string>;
	footnotes: LegacyDocFootnote[];
	bookmarks: LegacyDocBookmark[];
	inNote: boolean;
}

function roundPt(value: number): number {
	return Math.round(value * 100) / 100;
}

function stripFontQuotes(raw: string): string {
	return raw.trim().replace(/^['"]+|['"]+$/g, "").trim();
}

function parseOdfTextAlign(raw: string | null): LegacyDocAlignment | undefined {
	if (!raw) return undefined;
	switch (raw.trim().toLowerCase()) {
		case "left":
		case "start":
			return "left";
		case "center":
			return "center";
		case "right":
		case "end":
			return "right";
		case "justify":
			return "justify";
		default:
			return undefined;
	}
}

function parseOdfTextPosition(raw: string | null): "sup" | "sub" | "none" | undefined {
	if (!raw) return undefined;
	const lower = raw.trim().toLowerCase();
	if (!lower) return undefined;
	if (lower.startsWith("super")) return "sup";
	if (lower.startsWith("sub")) return "sub";
	const pctMatch = /^([+-]?\d+(?:\.\d+)?)%/.exec(lower);
	if (pctMatch) {
		const pct = Number.parseFloat(pctMatch[1] ?? "0");
		if (Number.isFinite(pct)) {
			if (pct > 0) return "sup";
			if (pct < 0) return "sub";
			return "none";
		}
	}
	return undefined;
}

function parseOdfTextProperties(
	tpEl: Element | null,
	fontFaceMap: ReadonlyMap<string, string>,
	fonts: Set<string>
): OdtTextProps {
	const props: OdtTextProps = {};
	if (!tpEl) return props;

	const weightRaw = getAttrByLocalName(tpEl, "font-weight")?.trim().toLowerCase();
	if (weightRaw) {
		if (weightRaw === "bold") {
			props.bold = true;
		} else if (weightRaw === "normal") {
			props.bold = false;
		} else {
			const weightNum = Number.parseInt(weightRaw, 10);
			if (Number.isFinite(weightNum)) {
				props.bold = weightNum >= 600;
			}
		}
	}

	const fontStyleRaw = getAttrByLocalName(tpEl, "font-style")?.trim().toLowerCase();
	if (fontStyleRaw) {
		if (fontStyleRaw === "italic" || fontStyleRaw === "oblique") {
			props.italic = true;
		} else if (fontStyleRaw === "normal") {
			props.italic = false;
		}
	}

	const underlineRaw = getAttrByLocalName(tpEl, "text-underline-style")?.trim().toLowerCase();
	if (underlineRaw) {
		props.underline = underlineRaw !== "none";
	}

	const strikeRaw = getAttrByLocalName(tpEl, "text-line-through-style")?.trim().toLowerCase();
	if (strikeRaw) {
		props.strike = strikeRaw !== "none";
	}

	const script = parseOdfTextPosition(getAttrByLocalName(tpEl, "text-position"));
	if (script !== undefined) {
		props.script = script;
	}

	const fontSizePt = parseOdfLengthToPt(getAttrByLocalName(tpEl, "font-size"));
	if (fontSizePt !== undefined && fontSizePt > 0) {
		props.fontSizePt = roundPt(fontSizePt);
	}

	const color = normalizeOdfColor(getAttrByLocalName(tpEl, "color"));
	if (color) {
		props.color = color;
	}

	const rawFont = getAttrByLocalName(tpEl, "font-name") ?? getAttrByLocalName(tpEl, "font-family");
	if (rawFont) {
		const cleaned = stripFontQuotes(fontFaceMap.get(rawFont.trim()) ?? rawFont);
		if (cleaned) {
			props.fontName = cleaned;
			fonts.add(cleaned);
		}
	}

	return props;
}

function parseOdfParagraphProperties(ppEl: Element | null): OdtParagraphProps {
	const props: OdtParagraphProps = {};
	if (!ppEl) return props;

	const alignment = parseOdfTextAlign(getAttrByLocalName(ppEl, "text-align"));
	if (alignment) {
		props.alignment = alignment;
	}

	const marginLeft = parseOdfLengthToPt(getAttrByLocalName(ppEl, "margin-left"));
	if (marginLeft !== undefined) {
		props.indentLeftPt = Math.max(0, roundPt(marginLeft));
	}

	const marginTop = parseOdfLengthToPt(getAttrByLocalName(ppEl, "margin-top"));
	if (marginTop !== undefined) {
		props.spaceBeforePt = Math.max(0, roundPt(marginTop));
	}

	const marginBottom = parseOdfLengthToPt(getAttrByLocalName(ppEl, "margin-bottom"));
	if (marginBottom !== undefined) {
		props.spaceAfterPt = Math.max(0, roundPt(marginBottom));
	}

	const breakBefore = getAttrByLocalName(ppEl, "break-before")?.trim().toLowerCase();
	if (breakBefore === "page") {
		props.pageBreakBefore = true;
	} else if (breakBefore === "auto") {
		props.pageBreakBefore = false;
	}

	return props;
}

function collectFontFaceDecls(doc: Document | null, registry: OdtStyleRegistry): void {
	if (!doc?.documentElement) return;
	const decls = findDirectChild(doc.documentElement, "font-face-decls");
	if (!decls) return;
	for (const child of getDirectChildren(decls)) {
		if (getLocalName(child) !== "font-face") continue;
		const name = getAttrByLocalName(child, "name")?.trim();
		const familyRaw = getAttrByLocalName(child, "font-family");
		const family = familyRaw ? stripFontQuotes(familyRaw) : "";
		if (name && family) {
			registry.fontFaceMap.set(name, family);
			registry.fonts.add(family);
		} else if (name) {
			registry.fonts.add(stripFontQuotes(name));
		}
	}
}

function collectStylesFromContainer(container: Element | null, registry: OdtStyleRegistry): void {
	if (!container) return;
	for (const child of getDirectChildren(container)) {
		const local = getLocalName(child);
		if (local === "style") {
			const name = getAttrByLocalName(child, "name")?.trim();
			if (!name) continue;
			const family = (getAttrByLocalName(child, "family") ?? "").trim().toLowerCase();
			const parentStyleName = getAttrByLocalName(child, "parent-style-name")?.trim() || undefined;
			const outlineRaw = getAttrByLocalName(child, "default-outline-level");
			const parsedOutline = outlineRaw ? Number.parseInt(outlineRaw, 10) : Number.NaN;
			const defaultOutlineLevel =
				Number.isFinite(parsedOutline) && parsedOutline >= 1 && parsedOutline <= 6
					? parsedOutline
					: undefined;
			const textProps = parseOdfTextProperties(
				findDirectChild(child, "text-properties"),
				registry.fontFaceMap,
				registry.fonts
			);
			const paragraphProps = parseOdfParagraphProperties(findDirectChild(child, "paragraph-properties"));
			const entry: RawOdtStyle = {
				name,
				family,
				parentStyleName,
				defaultOutlineLevel,
				textProps,
				paragraphProps,
			};
			if (family) {
				registry.stylesByFamilyAndName.set(`${family}:${name}`, entry);
			}
			registry.stylesByName.set(name, entry);
		} else if (local === "list-style") {
			const name = getAttrByLocalName(child, "name")?.trim();
			if (!name) continue;
			const levels = new Map<number, OdtListLevelDef>();
			for (const levelEl of getDirectChildren(child)) {
				const levelLocal = getLocalName(levelEl);
				const levelRaw = getAttrByLocalName(levelEl, "level");
				const levelNum = Math.max(1, Number.parseInt(levelRaw ?? "1", 10) || 1);
				if (levelLocal === "list-level-style-number") {
					levels.set(levelNum, { ordered: true });
				} else if (levelLocal === "list-level-style-bullet") {
					const bulletChar = getAttrByLocalName(levelEl, "bullet-char")?.trim() || undefined;
					levels.set(levelNum, { ordered: false, bulletChar });
				} else if (levelLocal === "list-level-style-image") {
					levels.set(levelNum, { ordered: false });
				}
			}
			registry.listStyles.set(name, levels);
		}
	}
}

function buildOdtStyleRegistry(stylesDoc: Document | null, contentDoc: Document): OdtStyleRegistry {
	const registry: OdtStyleRegistry = {
		stylesByFamilyAndName: new Map(),
		stylesByName: new Map(),
		resolvedCache: new Map(),
		listStyles: new Map(),
		fontFaceMap: new Map(),
		fonts: new Set(),
	};

	collectFontFaceDecls(stylesDoc, registry);
	collectFontFaceDecls(contentDoc, registry);

	for (const doc of [stylesDoc, contentDoc]) {
		if (!doc?.documentElement) continue;
		collectStylesFromContainer(findDirectChild(doc.documentElement, "styles"), registry);
		collectStylesFromContainer(findDirectChild(doc.documentElement, "automatic-styles"), registry);
	}

	return registry;
}

function mergeTextProps(base: OdtTextProps, overlay: OdtTextProps): OdtTextProps {
	const out: OdtTextProps = { ...base };
	if (overlay.bold !== undefined) out.bold = overlay.bold;
	if (overlay.italic !== undefined) out.italic = overlay.italic;
	if (overlay.underline !== undefined) out.underline = overlay.underline;
	if (overlay.strike !== undefined) out.strike = overlay.strike;
	if (overlay.script !== undefined) out.script = overlay.script;
	if (overlay.fontSizePt !== undefined) out.fontSizePt = overlay.fontSizePt;
	if (overlay.color !== undefined) out.color = overlay.color;
	if (overlay.fontName !== undefined) out.fontName = overlay.fontName;
	return out;
}

function mergeParagraphProps(base: OdtParagraphProps, overlay: OdtParagraphProps): OdtParagraphProps {
	const out: OdtParagraphProps = { ...base };
	if (overlay.alignment !== undefined) out.alignment = overlay.alignment;
	if (overlay.indentLeftPt !== undefined) out.indentLeftPt = overlay.indentLeftPt;
	if (overlay.spaceBeforePt !== undefined) out.spaceBeforePt = overlay.spaceBeforePt;
	if (overlay.spaceAfterPt !== undefined) out.spaceAfterPt = overlay.spaceAfterPt;
	if (overlay.pageBreakBefore !== undefined) out.pageBreakBefore = overlay.pageBreakBefore;
	return out;
}

function resolveStyle(
	registry: OdtStyleRegistry,
	name: string | null | undefined,
	family: string,
	depth = 0,
	visited?: Set<string>
): ResolvedOdtStyle {
	if (!name || depth >= MAX_STYLE_INHERITANCE_DEPTH) {
		return { textProps: {}, paragraphProps: {} };
	}
	const trimmed = name.trim();
	if (!trimmed) {
		return { textProps: {}, paragraphProps: {} };
	}
	const cacheKey = `${family}:${trimmed}`;
	const cached = registry.resolvedCache.get(cacheKey);
	if (cached) return cached;

	const raw =
		(family ? registry.stylesByFamilyAndName.get(cacheKey) : undefined) ??
		registry.stylesByName.get(trimmed);
	if (!raw) {
		return { textProps: {}, paragraphProps: {} };
	}

	const seen = visited ?? new Set<string>();
	const visitKey = `${raw.family}:${raw.name}`;
	if (seen.has(visitKey)) {
		return { textProps: {}, paragraphProps: {} };
	}
	seen.add(visitKey);

	let parentResolved: ResolvedOdtStyle = { textProps: {}, paragraphProps: {} };
	if (raw.parentStyleName && raw.parentStyleName !== raw.name) {
		parentResolved = resolveStyle(registry, raw.parentStyleName, raw.family || family, depth + 1, seen);
	}

	const resolved: ResolvedOdtStyle = {
		defaultOutlineLevel: raw.defaultOutlineLevel ?? parentResolved.defaultOutlineLevel,
		textProps: mergeTextProps(parentResolved.textProps, raw.textProps),
		paragraphProps: mergeParagraphProps(parentResolved.paragraphProps, raw.paragraphProps),
	};
	if (depth === 0) {
		registry.resolvedCache.set(cacheKey, resolved);
	}
	return resolved;
}

function toLegacyRunStyle(props: OdtTextProps): LegacyDocRunStyle {
	const style: LegacyDocRunStyle = {};
	if (props.bold === true) style.bold = true;
	if (props.italic === true) style.italic = true;
	if (props.underline === true) style.underline = true;
	if (props.strike === true) style.strike = true;
	if (props.script === "sup" || props.script === "sub") style.script = props.script;
	if (props.fontSizePt !== undefined && props.fontSizePt > 0) style.fontSizePt = props.fontSizePt;
	if (props.color) style.color = props.color;
	if (props.fontName) style.fontName = props.fontName;
	return style;
}

function sameRunStyle(a: LegacyDocRunStyle, b: LegacyDocRunStyle): boolean {
	return (
		Boolean(a.bold) === Boolean(b.bold) &&
		Boolean(a.italic) === Boolean(b.italic) &&
		Boolean(a.underline) === Boolean(b.underline) &&
		Boolean(a.strike) === Boolean(b.strike) &&
		a.script === b.script &&
		a.fontSizePt === b.fontSizePt &&
		a.color === b.color &&
		a.fontName === b.fontName
	);
}

function finalizeRuns(rawRuns: InternalRun[]): LegacyDocRun[] {
	let start = 0;
	let end = rawRuns.length;

	while (start < end) {
		const item = rawRuns[start];
		if (!item || !item.fromXmlText || item.run.imageId) break;
		const trimmed = item.run.text.replace(/^ +/, "");
		if (trimmed.length === 0) {
			start += 1;
		} else {
			item.run.text = trimmed;
			break;
		}
	}

	while (end > start) {
		const item = rawRuns[end - 1];
		if (!item || !item.fromXmlText || item.run.imageId) break;
		const trimmed = item.run.text.replace(/ +$/, "");
		if (trimmed.length === 0) {
			end -= 1;
		} else {
			item.run.text = trimmed;
			break;
		}
	}

	const merged: LegacyDocRun[] = [];
	for (let i = start; i < end; i += 1) {
		const entry = rawRuns[i];
		if (!entry) continue;
		const run = entry.run;
		if (!run.imageId && !run.text) continue;
		const last = merged[merged.length - 1];
		if (last && !last.imageId && !run.imageId && sameRunStyle(last.style, run.style)) {
			last.text += run.text;
		} else {
			merged.push({ ...run, style: { ...run.style } });
		}
	}
	return merged;
}

function extractFrameAltText(frameEl: Element): string | undefined {
	const titleEl = findDirectChild(frameEl, "title");
	if (titleEl) {
		const title = extractOdfInlineText(titleEl).trim();
		if (title) return title;
	}
	const descEl = findDirectChild(frameEl, "desc");
	if (descEl) {
		const desc = extractOdfInlineText(descEl).trim();
		if (desc) return desc;
	}
	const name = getAttrByLocalName(frameEl, "name")?.trim();
	return name || undefined;
}

function extractImageFromFrame(frameEl: Element, ctx: OdtParseContext): LegacyDocImage | null {
	const alt = extractFrameAltText(frameEl);
	const widthPt = parseOdfLengthToPt(getAttrByLocalName(frameEl, "width"));
	const heightPt = parseOdfLengthToPt(getAttrByLocalName(frameEl, "height"));
	const widthTwips = widthPt !== undefined && widthPt > 0 ? Math.round(widthPt * 20) : undefined;
	const heightTwips = heightPt !== undefined && heightPt > 0 ? Math.round(heightPt * 20) : undefined;

	let extracted: LegacyDocImage | null = null;
	for (const child of getDirectChildren(frameEl)) {
		if (getLocalName(child) !== "image") continue;
		const href = getAttrByLocalName(child, "href");
		const resolved = ctx.pkg.resolveInternalHref(href);
		if (!resolved) continue;
		if (extracted) continue;

		const existing = ctx.imagesByPath.get(resolved);
		if (existing) {
			if (alt && !ctx.altByImageId.has(existing.id)) {
				ctx.altByImageId.set(existing.id, alt);
			}
			extracted = existing;
			continue;
		}

		const rawBytes = ctx.pkg.getBytes(resolved);
		if (!rawBytes || rawBytes.byteLength === 0) continue;

		const sanitized = sanitizeOdfImageAsset(resolved, rawBytes, ctx.pkg.sanitizationReport);
		const image: LegacyDocImage = {
			id: `odt-img-${ctx.images.length + 1}`,
			picLocation: ctx.images.length,
			data: sanitized.bytes,
			mimeType: sanitized.mimeType,
			ext: sanitized.ext,
			...(widthTwips !== undefined ? { widthTwips } : {}),
			...(heightTwips !== undefined ? { heightTwips } : {}),
		};
		ctx.images.push(image);
		ctx.imagesByPath.set(resolved, image);
		ctx.imagesById.set(image.id, image);
		if (alt) {
			ctx.altByImageId.set(image.id, alt);
		}
		extracted = image;
	}
	return extracted;
}

function collectFootnoteFromNote(noteEl: Element, ctx: OdtParseContext): void {
	if (ctx.inNote) return;
	const noteBody = findDirectChild(noteEl, "note-body");
	if (!noteBody) return;

	ctx.inNote = true;
	try {
		const noteRuns: LegacyDocRun[] = [];
		for (const child of getDirectChildren(noteBody)) {
			const local = getLocalName(child);
			if (local !== "p" && local !== "h") continue;
			const style = resolveStyle(ctx.styles, getAttrByLocalName(child, "style-name"), "paragraph");
			const paraRuns = collectInlineRuns(child, style.textProps, ctx);
			if (paraRuns.length === 0) continue;
			if (noteRuns.length > 0) {
				noteRuns.push({ text: " ", style: {} });
			}
			noteRuns.push(...paraRuns);
		}
		const text = runsToPlainText(noteRuns).replace(/\s+/g, " ").trim();
		if (text) {
			ctx.footnotes.push({
				index: ctx.footnotes.length + 1,
				text,
				runs: noteRuns,
			});
		}
	} finally {
		ctx.inNote = false;
	}
}

const SKIPPED_INLINE_ELEMENTS = new Set([
	"annotation",
	"note-body",
	"note-citation",
	"tracked-changes",
	"deletion",
	"ruby-text",
	"title",
	"desc",
]);

function walkInlineNodes(
	parent: Element,
	inheritedTextProps: OdtTextProps,
	ctx: OdtParseContext,
	out: InternalRun[]
): void {
	for (let i = 0; i < parent.childNodes.length; i += 1) {
		const node = parent.childNodes[i];
		if (!node) continue;

		if (node.nodeType === 3) {
			const raw = node.nodeValue ?? "";
			if (!raw) continue;
			const collapsed = raw.replace(/[\r\n\t]+/g, " ").replace(/ {2,}/g, " ");
			if (collapsed) {
				out.push({
					run: { text: collapsed, style: toLegacyRunStyle(inheritedTextProps) },
					fromXmlText: true,
				});
			}
			continue;
		}

		if (node.nodeType !== 1) continue;
		const el = node as Element;
		const local = getLocalName(el);

		if (SKIPPED_INLINE_ELEMENTS.has(local)) continue;

		if (local === "note") {
			collectFootnoteFromNote(el, ctx);
			continue;
		}

		if (local === "s") {
			const countRaw = getAttrByLocalName(el, "c");
			const count = Math.min(Math.max(Number.parseInt(countRaw ?? "1", 10) || 1, 1), MAX_ODF_SPACES);
			out.push({
				run: { text: " ".repeat(count), style: toLegacyRunStyle(inheritedTextProps) },
				fromXmlText: false,
			});
			continue;
		}

		if (local === "tab") {
			out.push({
				run: { text: "\t", style: toLegacyRunStyle(inheritedTextProps) },
				fromXmlText: false,
			});
			continue;
		}

		if (local === "line-break") {
			out.push({
				run: { text: "\n", style: toLegacyRunStyle(inheritedTextProps) },
				fromXmlText: false,
			});
			continue;
		}

		if (local === "soft-page-break") {
			continue;
		}

		if (local === "bookmark" || local === "bookmark-start") {
			const bmName = getAttrByLocalName(el, "name")?.trim();
			if (bmName) {
				ctx.bookmarks.push({ name: bmName, cpStart: ctx.bookmarks.length });
			}
			continue;
		}

		if (local === "span" || local === "a") {
			const styleName = getAttrByLocalName(el, "style-name");
			const resolved = styleName ? resolveStyle(ctx.styles, styleName, "text") : null;
			const merged = resolved ? mergeTextProps(inheritedTextProps, resolved.textProps) : inheritedTextProps;
			walkInlineNodes(el, merged, ctx, out);
			continue;
		}

		if (local === "frame") {
			const image = extractImageFromFrame(el, ctx);
			if (image) {
				out.push({
					run: { text: "", style: {}, imageId: image.id },
					fromXmlText: false,
				});
			} else {
				const textBox = findDirectChild(el, "text-box");
				if (textBox) {
					walkInlineNodes(textBox, inheritedTextProps, ctx, out);
				}
			}
			continue;
		}

		walkInlineNodes(el, inheritedTextProps, ctx, out);
	}
}

function collectInlineRuns(
	element: Element,
	baseTextProps: OdtTextProps,
	ctx: OdtParseContext
): LegacyDocRun[] {
	const rawRuns: InternalRun[] = [];
	walkInlineNodes(element, baseTextProps, ctx, rawRuns);
	return finalizeRuns(rawRuns);
}

function resolveListLevelDef(
	registry: OdtStyleRegistry,
	listStyleName: string | undefined,
	levelZeroBased: number
): OdtListLevelDef {
	if (!listStyleName) return { ordered: false };
	const levels = registry.listStyles.get(listStyleName);
	if (!levels) return { ordered: false };
	return levels.get(levelZeroBased + 1) ?? levels.get(1) ?? { ordered: false };
}

function collectListItems(
	listEl: Element,
	level: number,
	inheritedListStyleName: string | undefined,
	ctx: OdtParseContext,
	items: LegacyDocListItem[]
): void {
	const ownStyleName = getAttrByLocalName(listEl, "style-name")?.trim() || undefined;
	const activeStyleName = ownStyleName ?? inheritedListStyleName;
	const levelDef = resolveListLevelDef(ctx.styles, activeStyleName, level);

	for (const child of getDirectChildren(listEl)) {
		const childLocal = getLocalName(child);
		if (childLocal !== "list-item" && childLocal !== "list-header") continue;

		let pendingRuns: LegacyDocRun[] = [];
		const flushPending = (): void => {
			const hasContent = pendingRuns.some((r) => Boolean(r.imageId) || r.text.trim().length > 0);
			if (hasContent) {
				items.push({
					level,
					ordered: levelDef.ordered,
					...(levelDef.bulletChar ? { marker: levelDef.bulletChar } : {}),
					runs: pendingRuns,
				});
			}
			pendingRuns = [];
		};

		for (const itemChild of getDirectChildren(child)) {
			const itemLocal = getLocalName(itemChild);
			if (itemLocal === "p" || itemLocal === "h") {
				const style = resolveStyle(ctx.styles, getAttrByLocalName(itemChild, "style-name"), "paragraph");
				const runs = collectInlineRuns(itemChild, style.textProps, ctx);
				if (runs.some((r) => Boolean(r.imageId) || r.text.trim().length > 0)) {
					if (pendingRuns.length > 0) {
						pendingRuns.push({ text: "\n", style: {} });
					}
					pendingRuns.push(...runs);
				}
			} else if (itemLocal === "list") {
				flushPending();
				collectListItems(itemChild, level + 1, activeStyleName, ctx, items);
			}
		}
		flushPending();
	}
}

function collectCellParagraphs(container: Element, ctx: OdtParseContext, out: LegacyDocParagraphBlock[]): void {
	for (const child of getDirectChildren(container)) {
		const local = getLocalName(child);
		if (local === "p" || local === "h") {
			const style = resolveStyle(ctx.styles, getAttrByLocalName(child, "style-name"), "paragraph");
			const runs = collectInlineRuns(child, style.textProps, ctx);
			if (runs.some((r) => Boolean(r.imageId) || r.text.trim().length > 0)) {
				out.push({
					kind: "paragraph",
					...(style.paragraphProps.alignment ? { alignment: style.paragraphProps.alignment } : {}),
					runs,
				});
			}
		} else if (local === "list") {
			const listItems: LegacyDocListItem[] = [];
			collectListItems(child, 0, undefined, ctx, listItems);
			for (const item of listItems) {
				out.push({ kind: "paragraph", runs: item.runs });
			}
		} else if (local === "section") {
			collectCellParagraphs(child, ctx, out);
		} else if (local === "frame") {
			const image = extractImageFromFrame(child, ctx);
			if (image) {
				out.push({
					kind: "paragraph",
					runs: [{ text: "", style: {}, imageId: image.id }],
				});
			} else {
				const textBox = findDirectChild(child, "text-box");
				if (textBox) collectCellParagraphs(textBox, ctx, out);
			}
		}
	}
}

function parseTableRow(
	rowEl: Element,
	isHeader: boolean,
	ctx: OdtParseContext,
	remainingRowSpans: number[]
): LegacyDocTableRow | null {
	interface RawCellSpec {
		cell: LegacyDocTableCell;
		repeat: number;
		hasContent: boolean;
		hasSpan: boolean;
		colStart: number;
	}

	const rawSpecs: RawCellSpec[] = [];
	let col = 0;
	let pendingColCover = 0;
	let hasValidCoveredCell = false;

	for (const child of getDirectChildren(rowEl)) {
		const local = getLocalName(child);
		if (local === "covered-table-cell") {
			const repeatRaw = getAttrByLocalName(child, "number-columns-repeated");
			const repeatParsed = repeatRaw ? Number.parseInt(repeatRaw, 10) : 1;
			let rem = Number.isFinite(repeatParsed) && repeatParsed > 0 ? repeatParsed : 1;

			while (rem > 0) {
				if (pendingColCover > 0) {
					const take = Math.min(rem, pendingColCover);
					pendingColCover -= take;
					col += take;
					rem -= take;
					hasValidCoveredCell = true;
				} else if (col < remainingRowSpans.length) {
					if ((remainingRowSpans[col] ?? 0) > 0) {
						col += 1;
						rem -= 1;
						hasValidCoveredCell = true;
					} else {
						let orphanRun = 0;
						while (
							orphanRun < rem &&
							col + orphanRun < remainingRowSpans.length &&
							(remainingRowSpans[col + orphanRun] ?? 0) === 0
						) {
							orphanRun += 1;
						}
						const reachedEnd = col + orphanRun >= remainingRowSpans.length;
						if (reachedEnd) {
							orphanRun = rem;
						}
						rawSpecs.push({
							cell: {
								paragraphs: [{ kind: "paragraph", runs: [{ text: "", style: {} }] }],
								...(isHeader ? { isHeader: true } : {}),
							},
							repeat: orphanRun,
							hasContent: false,
							hasSpan: false,
							colStart: col,
						});
						col += reachedEnd ? Math.min(orphanRun, MAX_TABLE_COL_REPEAT) : orphanRun;
						rem -= orphanRun;
					}
				} else {
					rawSpecs.push({
						cell: {
							paragraphs: [{ kind: "paragraph", runs: [{ text: "", style: {} }] }],
							...(isHeader ? { isHeader: true } : {}),
						},
						repeat: rem,
						hasContent: false,
						hasSpan: false,
						colStart: col,
					});
					col += Math.min(rem, MAX_TABLE_COL_REPEAT);
					rem = 0;
				}
			}
			continue;
		}

		if (local !== "table-cell") continue;

		if (pendingColCover > 0) {
			col += pendingColCover;
			pendingColCover = 0;
		}
		while ((remainingRowSpans[col] ?? 0) > 0) {
			col += 1;
		}

		const paragraphs: LegacyDocParagraphBlock[] = [];
		collectCellParagraphs(child, ctx, paragraphs);
		const hasContent = paragraphs.length > 0;
		const normalizedParas: LegacyDocParagraphBlock[] = hasContent
			? paragraphs
			: [{ kind: "paragraph", runs: [{ text: "", style: {} }] }];
		const repeatRaw = getAttrByLocalName(child, "number-columns-repeated");
		const repeatParsed = repeatRaw ? Number.parseInt(repeatRaw, 10) : 1;
		const repeat = Number.isFinite(repeatParsed) && repeatParsed > 0 ? repeatParsed : 1;

		const colSpanRaw = getAttrByLocalName(child, "number-columns-spanned");
		const colSpanParsed = colSpanRaw ? Number.parseInt(colSpanRaw, 10) : 1;
		const colSpan =
			Number.isFinite(colSpanParsed) && colSpanParsed > 1
				? Math.min(colSpanParsed, MAX_TABLE_SPAN)
				: 1;

		const rowSpanRaw = getAttrByLocalName(child, "number-rows-spanned");
		const rowSpanParsed = rowSpanRaw ? Number.parseInt(rowSpanRaw, 10) : 1;
		const rowSpan =
			Number.isFinite(rowSpanParsed) && rowSpanParsed > 1
				? Math.min(rowSpanParsed, MAX_TABLE_SPAN)
				: 1;

		const hasSpan = colSpan > 1 || rowSpan > 1;
		const colStart = col;
		const effectiveRepeat = Math.min(repeat, MAX_TABLE_COL_REPEAT);
		col += (effectiveRepeat - 1) * colSpan + 1;
		pendingColCover = colSpan - 1;

		rawSpecs.push({
			cell: {
				paragraphs: normalizedParas,
				...(isHeader ? { isHeader: true } : {}),
				...(colSpan > 1 ? { colSpan } : {}),
				...(rowSpan > 1 ? { rowSpan } : {}),
			},
			repeat,
			hasContent,
			hasSpan,
			colStart,
		});
	}

	if (rawSpecs.length === 0 && !hasValidCoveredCell) return null;

	let lastSignificantIdx = -1;
	for (let i = rawSpecs.length - 1; i >= 0; i -= 1) {
		if (rawSpecs[i]?.hasContent || rawSpecs[i]?.hasSpan) {
			lastSignificantIdx = i;
			break;
		}
	}

	const cells: LegacyDocTableCell[] = [];
	const rowSpanUpdates: Array<{ colStart: number; colSpan: number; rowSpan: number }> = [];

	for (let i = 0; i < rawSpecs.length; i += 1) {
		const spec = rawSpecs[i];
		if (!spec) continue;
		let count: number;
		if (spec.hasContent || spec.hasSpan || i < lastSignificantIdx) {
			count = Math.min(spec.repeat, MAX_TABLE_COL_REPEAT);
		} else if (spec.repeat === 1) {
			count = 1;
		} else {
			count = 0;
		}
		const cellColSpan = spec.cell.colSpan ?? 1;
		const cellRowSpan = spec.cell.rowSpan ?? 1;
		for (let r = 0; r < count; r += 1) {
			cells.push({
				paragraphs: spec.cell.paragraphs.map((p) => ({
					...p,
					runs: p.runs.map((run) => ({ ...run, style: { ...run.style } })),
				})),
				...(spec.cell.isHeader ? { isHeader: true } : {}),
				...(cellColSpan > 1 ? { colSpan: cellColSpan } : {}),
				...(cellRowSpan > 1 ? { rowSpan: cellRowSpan } : {}),
			});
			if (cellRowSpan > 1) {
				rowSpanUpdates.push({
					colStart: spec.colStart + r * cellColSpan,
					colSpan: cellColSpan,
					rowSpan: cellRowSpan,
				});
			}
		}
	}

	if (cells.length === 0 && !hasValidCoveredCell) return null;

	for (let c = 0; c < remainingRowSpans.length; c += 1) {
		const prev = remainingRowSpans[c] ?? 0;
		remainingRowSpans[c] = prev > 0 ? prev - 1 : 0;
	}
	for (const upd of rowSpanUpdates) {
		for (let dc = 0; dc < upd.colSpan; dc += 1) {
			const targetCol = upd.colStart + dc;
			remainingRowSpans[targetCol] = Math.max(remainingRowSpans[targetCol] ?? 0, upd.rowSpan - 1);
		}
	}

	return { cells, ...(isHeader ? { isHeader: true } : {}) };
}

function collectTableRows(
	container: Element,
	isHeader: boolean,
	ctx: OdtParseContext,
	rows: LegacyDocTableRow[],
	remainingRowSpans: number[] = []
): void {
	for (const child of getDirectChildren(container)) {
		const local = getLocalName(child);
		if (local === "table-header-rows") {
			collectTableRows(child, true, ctx, rows, remainingRowSpans);
		} else if (local === "table-rows" || local === "table-row-group") {
			collectTableRows(child, isHeader, ctx, rows, remainingRowSpans);
		} else if (local === "table-row") {
			const row = parseTableRow(child, isHeader, ctx, remainingRowSpans);
			if (row) rows.push(row);
		}
	}
}

const SKIPPED_BLOCK_ELEMENTS = new Set([
	"sequence-decls",
	"user-field-decls",
	"variable-decls",
	"tracked-changes",
	"forms",
	"table-of-content-source",
]);

function walkBlockContainer(container: Element, ctx: OdtParseContext, blocks: LegacyDocBlock[]): void {
	for (const child of getDirectChildren(container)) {
		const local = getLocalName(child);
		if (SKIPPED_BLOCK_ELEMENTS.has(local)) continue;

		if (local === "soft-page-break") {
			blocks.push({ kind: "page-break" });
			continue;
		}

		if (local === "section" || local === "index-body" || local === "g") {
			walkBlockContainer(child, ctx, blocks);
			continue;
		}

		if (local === "table-of-content" || local === "alphabetical-index" || local === "illustration-index") {
			const indexBody = findDirectChild(child, "index-body");
			if (indexBody) walkBlockContainer(indexBody, ctx, blocks);
			continue;
		}

		if (local === "h") {
			const style = resolveStyle(ctx.styles, getAttrByLocalName(child, "style-name"), "paragraph");
			if (style.paragraphProps.pageBreakBefore) {
				blocks.push({ kind: "page-break" });
			}
			const levelRaw = getAttrByLocalName(child, "outline-level");
			const parsedLevel = levelRaw ? Number.parseInt(levelRaw, 10) : Number.NaN;
			const rawLevel = Number.isFinite(parsedLevel)
				? parsedLevel
				: (style.defaultOutlineLevel ?? 1);
			const level = Math.min(6, Math.max(1, rawLevel)) as 1 | 2 | 3 | 4 | 5 | 6;
			const runs = collectInlineRuns(child, style.textProps, ctx);
			if (runs.some((r) => Boolean(r.imageId) || r.text.trim().length > 0)) {
				blocks.push({
					kind: "heading",
					id: "",
					level,
					...(style.paragraphProps.alignment ? { alignment: style.paragraphProps.alignment } : {}),
					runs,
				});
			}
			continue;
		}

		if (local === "p") {
			const style = resolveStyle(ctx.styles, getAttrByLocalName(child, "style-name"), "paragraph");
			if (style.paragraphProps.pageBreakBefore) {
				blocks.push({ kind: "page-break" });
			}
			const runs = collectInlineRuns(child, style.textProps, ctx);
			const imageRuns = runs.filter((r) => Boolean(r.imageId));
			const hasText = runs.some((r) => !r.imageId && r.text.trim().length > 0);
			if (!hasText && imageRuns.length === 0) continue;

			if (!hasText && imageRuns.length > 0) {
				for (const imgRun of imageRuns) {
					const image = imgRun.imageId ? ctx.imagesById.get(imgRun.imageId) : undefined;
					if (image) {
						blocks.push({
							kind: "image",
							image,
							alt: ctx.altByImageId.get(image.id) ?? image.id,
						});
					}
				}
				continue;
			}

			const pp = style.paragraphProps;
			blocks.push({
				kind: "paragraph",
				...(pp.alignment ? { alignment: pp.alignment } : {}),
				...(pp.indentLeftPt && pp.indentLeftPt > 0 ? { indentLeftPt: pp.indentLeftPt } : {}),
				...(pp.spaceBeforePt && pp.spaceBeforePt > 0 ? { spaceBeforePt: pp.spaceBeforePt } : {}),
				...(pp.spaceAfterPt && pp.spaceAfterPt > 0 ? { spaceAfterPt: pp.spaceAfterPt } : {}),
				runs,
			});
			continue;
		}

		if (local === "list") {
			const listStyleName = getAttrByLocalName(child, "style-name")?.trim() || undefined;
			const items: LegacyDocListItem[] = [];
			collectListItems(child, 0, listStyleName, ctx, items);
			if (items.length > 0) {
				const topDef = resolveListLevelDef(ctx.styles, listStyleName, 0);
				blocks.push({
					kind: "list",
					ordered: topDef.ordered,
					items,
				});
			}
			continue;
		}

		if (local === "table") {
			const rows: LegacyDocTableRow[] = [];
			collectTableRows(child, false, ctx, rows);
			if (rows.length > 0) {
				blocks.push({ kind: "table", rows });
			}
			continue;
		}

		if (local === "frame") {
			const image = extractImageFromFrame(child, ctx);
			if (image) {
				blocks.push({
					kind: "image",
					image,
					alt: ctx.altByImageId.get(image.id) ?? image.id,
				});
			} else {
				const textBox = findDirectChild(child, "text-box");
				if (textBox) {
					walkBlockContainer(textBox, ctx, blocks);
				}
			}
		}
	}
}

export function parseOdtDocument(input: ArrayBuffer | Uint8Array): ParsedOdtResult {
	const pkg = openOdfPackage(input, "odt");
	const root = pkg.contentDoc.documentElement;
	const bodyEl = findDirectChild(root, "body") ?? findFirstDescendant(root, "body");
	const officeTextEl = bodyEl ? findDirectChild(bodyEl, "text") : null;
	if (!officeTextEl) {
		throw new CorruptedDocumentError("Missing office:text body in .odt OpenDocument package.", "odt");
	}

	const styles = buildOdtStyleRegistry(pkg.stylesDoc, pkg.contentDoc);
	const ctx: OdtParseContext = {
		pkg,
		styles,
		images: [],
		imagesByPath: new Map(),
		imagesById: new Map(),
		altByImageId: new Map(),
		footnotes: [],
		bookmarks: [],
		inNote: false,
	};

	const blocks: LegacyDocBlock[] = [];
	walkBlockContainer(officeTextEl, ctx, blocks);

	const outline = assignHeadingIdsAndBuildOutline(blocks);
	const fonts = Array.from(styles.fonts);
	const docObj: LegacyDocDocument = {
		sourceKind: "odt",
		blocks,
		footnotes: ctx.footnotes,
		headers: [],
		bookmarks: ctx.bookmarks,
		images: ctx.images,
		fonts,
		outline,
		toMarkdown: () => renderLegacyDocToMarkdown(blocks, ctx.footnotes, ctx.images),
		toPlainText: () => renderLegacyDocToPlainText(blocks, ctx.footnotes, []),
		renderToDom: (container: HTMLElement, options?: LegacyDocRenderOptions) =>
			renderLegacyDocToDom(docObj, container, options),
	};

	return {
		document: docObj,
		sanitizationReport: pkg.sanitizationReport,
	};
}
