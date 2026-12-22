import { createMathWidget } from "../../core/math";
import { renderOoxmlChartToSvg, renderSmartArtToSvg } from "../../core/ooxml-charts";
import { makeEl } from "../../utils/dom";
import { sanitizeDomSvgsAndImages } from "../../utils/ooxml-helpers";
import type {
	WordChartPlaceholder,
	WordMathPlaceholder,
	WordSmartArtPlaceholder,
} from "./docx-preprocessor";

const MARKER_TOKEN_RE = /\u27E6NEOFFICE_(MATH|CHART|SMARTART)_(\d+)\u27E7/g;

export interface WordHydrationOptions {
	mathPlaceholders: ReadonlyMap<number, WordMathPlaceholder>;
	chartPlaceholders: ReadonlyMap<number, WordChartPlaceholder>;
	smartArtPlaceholders: ReadonlyMap<number, WordSmartArtPlaceholder>;
	enableMathClickCopy: boolean;
	onLatexCopied?: (formatted: string) => void;
}

export interface WordHydrationStats {
	mathHydrated: number;
	chartsHydrated: number;
	smartArtHydrated: number;
}

function buildReplacementNode(
	kind: string,
	id: number,
	doc: Document,
	options: WordHydrationOptions,
	stats: WordHydrationStats
): Node | null {
	if (kind === "MATH") {
		const meta = options.mathPlaceholders.get(id);
		if (!meta) return null;
		stats.mathHydrated += 1;
		return createMathWidget({
			latex: meta.latex,
			display: meta.display,
			enableClickCopy: options.enableMathClickCopy,
			onCopied: options.onLatexCopied,
		});
	}
	if (kind === "CHART") {
		const meta = options.chartPlaceholders.get(id);
		const svg = meta ? renderOoxmlChartToSvg(meta.chartXml, { theme: meta.theme, doc }) : null;
		if (!svg) return null;
		svg.classList.add("ne-chart", "ne-preserve-color");
		const figure = makeEl(doc, "figure", "ne-word-chart-figure ne-preserve-color", undefined, { "data-ne-chart-id": String(id) });
		figure.appendChild(svg);
		stats.chartsHydrated += 1;
		return figure;
	}
	if (kind === "SMARTART") {
		const meta = options.smartArtPlaceholders.get(id);
		const svg = meta ? renderSmartArtToSvg({ drawingXml: meta.drawingXml, dataXml: meta.dataXml, theme: meta.theme, doc }) : null;
		if (!svg) return null;
		svg.classList.add("ne-smartart", "ne-preserve-color");
		const figure = makeEl(doc, "figure", "ne-word-smartart-figure ne-preserve-color", undefined, { "data-ne-smartart-id": String(id) });
		figure.appendChild(svg);
		stats.smartArtHydrated += 1;
		return figure;
	}
	return null;
}

export function hydrateWordMarkers(root: HTMLElement, options: WordHydrationOptions): WordHydrationStats {
	const doc = root.ownerDocument;
	const stats: WordHydrationStats = { mathHydrated: 0, chartsHydrated: 0, smartArtHydrated: 0 };

	const walker = doc.createTreeWalker(root, NodeFilter.SHOW_TEXT);
	const candidates: Text[] = [];
	for (let n = walker.nextNode(); n; n = walker.nextNode()) {
		if (n.nodeValue?.includes("\u27E6NEOFFICE_")) candidates.push(n as Text);
	}

	for (const textNode of candidates) {
		const raw = textNode.nodeValue ?? "";
		MARKER_TOKEN_RE.lastIndex = 0;
		let match = MARKER_TOKEN_RE.exec(raw);
		if (!match) continue;
		const frag = doc.createDocumentFragment();
		let lastIndex = 0;
		while (match) {
			if (match.index > lastIndex) frag.appendChild(doc.createTextNode(raw.slice(lastIndex, match.index)));
			const replacement = buildReplacementNode(match[1] ?? "", Number.parseInt(match[2] ?? "-1", 10), doc, options, stats);
			frag.appendChild(replacement ?? doc.createTextNode(match[0]));
			lastIndex = match.index + match[0].length;
			match = MARKER_TOKEN_RE.exec(raw);
		}
		if (lastIndex < raw.length) frag.appendChild(doc.createTextNode(raw.slice(lastIndex)));
		textNode.parentNode?.replaceChild(frag, textNode);
	}

	sanitizeDomSvgsAndImages(root, doc, { skipSvgClasses: ["ne-chart", "ne-smartart"], markBlockedRemote: true });
	return stats;
}
