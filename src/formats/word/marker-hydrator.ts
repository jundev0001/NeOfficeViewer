import { createMathWidget } from "../../core/math";
import { sanitizeSvg } from "../../core/ooxml";
import { renderOoxmlChartToSvg, renderSmartArtToSvg } from "../../core/ooxml-charts";
import type {
	WordChartPlaceholder,
	WordMathPlaceholder,
	WordSmartArtPlaceholder,
} from "./docx-preprocessor";

const MARKER_TOKEN_PATTERN = /\u27E6NEOFFICE_(MATH|CHART|SMARTART)_(\d+)\u27E7/g;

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
		if (!meta) {
			return null;
		}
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
		if (!meta) {
			return null;
		}
		const svg = renderOoxmlChartToSvg(meta.chartXml, {
			theme: meta.theme,
			doc,
		});
		if (!svg) {
			return null;
		}
		svg.classList.add("ne-chart", "ne-preserve-color");
		const figure = doc.createElement("figure");
		figure.classList.add("ne-word-chart-figure", "ne-preserve-color");
		figure.setAttribute("data-ne-chart-id", String(id));
		figure.appendChild(svg);
		stats.chartsHydrated += 1;
		return figure;
	}

	if (kind === "SMARTART") {
		const meta = options.smartArtPlaceholders.get(id);
		if (!meta) {
			return null;
		}
		const svg = renderSmartArtToSvg({
			drawingXml: meta.drawingXml,
			dataXml: meta.dataXml,
			theme: meta.theme,
			doc,
		});
		if (!svg) {
			return null;
		}
		svg.classList.add("ne-smartart", "ne-preserve-color");
		const figure = doc.createElement("figure");
		figure.classList.add("ne-word-smartart-figure", "ne-preserve-color");
		figure.setAttribute("data-ne-smartart-id", String(id));
		figure.appendChild(svg);
		stats.smartArtHydrated += 1;
		return figure;
	}

	return null;
}

function sanitizeInlineSvgs(root: HTMLElement, doc: Document): void {
	const svgs = Array.from(root.querySelectorAll("svg"));
	const serializer = new XMLSerializer();
	const parser = new DOMParser();

	for (const svg of svgs) {
		if (
			svg.classList.contains("ne-chart") ||
			svg.classList.contains("ne-smartart")
		) {
			continue;
		}
		const raw = serializer.serializeToString(svg);
		const cleaned = sanitizeSvg(raw);
		const parsed = parser.parseFromString(cleaned, "image/svg+xml");
		const nextSvg = parsed.documentElement;
		if (nextSvg && nextSvg.localName.toLowerCase() === "svg") {
			const imported = doc.importNode(nextSvg, true);
			imported.classList.add("ne-preserve-color");
			svg.parentNode?.replaceChild(imported, svg);
		}
	}
}

function markImagesPreserveColor(root: HTMLElement): void {
	const images = root.querySelectorAll("img");
	for (let i = 0; i < images.length; i += 1) {
		const img = images[i];
		if (!img) {
			continue;
		}
		img.classList.add("ne-preserve-color");
		// Strip any unexpected remote http/https image links as defense-in-depth.
		const src = img.getAttribute("src") ?? "";
		if (/^https?:\/\//i.test(src.trim())) {
			img.removeAttribute("src");
			img.setAttribute("data-ne-blocked-remote", "true");
		}
	}
}

/**
 * Replaces deterministic `⟦NEOFFICE_MATH_*⟧`, `⟦NEOFFICE_CHART_*⟧`, and `⟦NEOFFICE_SMARTART_*⟧`
 * markers inside the rendered `docx-preview` DOM with interactive math widgets and vector SVGs,
 * and ensures images/SVGs are sanitized and marked `.ne-preserve-color`.
 */
export function hydrateWordMarkers(
	root: HTMLElement,
	options: WordHydrationOptions
): WordHydrationStats {
	const doc = root.ownerDocument;
	const stats: WordHydrationStats = {
		mathHydrated: 0,
		chartsHydrated: 0,
		smartArtHydrated: 0,
	};

	const walker = doc.createTreeWalker(root, NodeFilter.SHOW_TEXT);
	const candidateNodes: Text[] = [];
	let current = walker.nextNode();
	while (current) {
		const val = current.nodeValue;
		if (val && val.includes("\u27E6NEOFFICE_")) {
			candidateNodes.push(current as Text);
		}
		current = walker.nextNode();
	}

	for (const textNode of candidateNodes) {
		const raw = textNode.nodeValue ?? "";
		MARKER_TOKEN_PATTERN.lastIndex = 0;
		let match = MARKER_TOKEN_PATTERN.exec(raw);
		if (!match) {
			continue;
		}

		const fragment = doc.createDocumentFragment();
		let lastIndex = 0;

		while (match) {
			const matchStart = match.index;
			if (matchStart > lastIndex) {
				fragment.appendChild(doc.createTextNode(raw.slice(lastIndex, matchStart)));
			}

			const kind = match[1] ?? "";
			const id = Number.parseInt(match[2] ?? "-1", 10);
			const replacement = buildReplacementNode(kind, id, doc, options, stats);
			if (replacement) {
				fragment.appendChild(replacement);
			} else {
				fragment.appendChild(doc.createTextNode(match[0]));
			}

			lastIndex = matchStart + match[0].length;
			match = MARKER_TOKEN_PATTERN.exec(raw);
		}

		if (lastIndex < raw.length) {
			fragment.appendChild(doc.createTextNode(raw.slice(lastIndex)));
		}

		textNode.parentNode?.replaceChild(fragment, textNode);
	}

	sanitizeInlineSvgs(root, doc);
	markImagesPreserveColor(root);

	return stats;
}
