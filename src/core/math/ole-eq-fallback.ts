import { createMathWidget, type MathRendererAdapter } from "./math-widget";

export interface OleEquationFallbackOptions {
	latex?: string | null;
	previewImageUrl?: string | null;
	altText?: string;
	progId?: string;
	display?: boolean;
	enableClickCopy?: boolean;
	tooltipText?: string;
	onCopied?: (formatted: string) => void;
	mathRenderer?: MathRendererAdapter;
}

const SAFE_DATA_IMAGE_PATTERN = /^data:image\/(?:png|jpeg|jpg|gif|webp|bmp);base64,[A-Za-z0-9+/=\s]+$/i;
const SAFE_BLOB_URL_PATTERN = /^blob:/i;

/**
 * Verifies that a preview image URL for a legacy OLE equation is local and script-free
 * (raster data URL or local blob URL; never remote HTTP(S) or inline SVG).
 */
export function isSafePreviewImageUrl(url: string | null | undefined): boolean {
	if (!url) {
		return false;
	}
	const trimmed = url.trim();
	return SAFE_DATA_IMAGE_PATTERN.test(trimmed) || SAFE_BLOB_URL_PATTERN.test(trimmed);
}

/**
 * Attempts to recover embedded TeX/LaTeX translator text from a legacy OLE
 * `Equation Native` / MathType binary stream when present.
 * Returns `null` when only opaque binary MTEF records are found.
 */
export function extractOleEquationLatex(bytes: Uint8Array): string | null {
	if (bytes.byteLength === 0) {
		return null;
	}

	let decoded: string;
	try {
		decoded = new TextDecoder("latin1").decode(bytes);
	} catch {
		return null;
	}

	// MathType TeX translator blocks often embed `\[ ... \]` or `$ ... $` after a MathType header.
	const displayTexMatch = /\\\[([\s\S]{1,4000}?)\\\]/.exec(decoded);
	if (displayTexMatch) {
		const candidate = sanitizeExtractedTex(displayTexMatch[1] ?? "");
		if (candidate) {
			return candidate;
		}
	}

	const dollarDisplayMatch = /\$\$([\s\S]{1,4000}?)\$\$/.exec(decoded);
	if (dollarDisplayMatch) {
		const candidate = sanitizeExtractedTex(dollarDisplayMatch[1] ?? "");
		if (candidate) {
			return candidate;
		}
	}

	const mathTypeMarkerIdx = decoded.indexOf("MathType!Translator");
	if (mathTypeMarkerIdx >= 0) {
		const slice = decoded.slice(mathTypeMarkerIdx, mathTypeMarkerIdx + 4096);
		const inlineDollarMatch = /\$([^$\r\n]{1,1000})\$/.exec(slice);
		if (inlineDollarMatch) {
			const candidate = sanitizeExtractedTex(inlineDollarMatch[1] ?? "");
			if (candidate) {
				return candidate;
			}
		}
	}

	return null;
}

function sanitizeExtractedTex(raw: string): string | null {
	let cleaned = "";
	for (let i = 0; i < raw.length; i += 1) {
		const code = raw.charCodeAt(i);
		if (code === 0) {
			break;
		}
		if (code >= 32 && code <= 126) {
			cleaned += raw[i] ?? "";
		} else if (code === 9 || code === 10 || code === 13) {
			cleaned += " ";
		} else {
			// Reject binary garbage masquerading as TeX delimiters.
			return null;
		}
	}
	const trimmed = cleaned.replace(/\s+/g, " ").trim();
	return trimmed.length > 0 ? trimmed : null;
}

/**
 * Renders a legacy OLE Equation (Equation Editor 3.0 / MathType) with graceful degradation:
 * 1. Interactive LaTeX widget when LaTeX was recovered
 * 2. Safe local preview image (`data:image/*` or `blob:`) when embedded preview exists
 * 3. Accessible semantic placeholder badge when neither is available
 */
export function createOleEquationFallbackWidget(
	options: OleEquationFallbackOptions
): HTMLElement {
	const latex = options.latex?.trim() ?? "";
	const display = options.display ?? false;

	if (latex.length > 0) {
		return createMathWidget({
			latex,
			display,
			enableClickCopy: options.enableClickCopy,
			tooltipText: options.tooltipText,
			onCopied: options.onCopied,
			mathRenderer: options.mathRenderer,
		});
	}

	const doc = typeof activeDocument !== "undefined" ? activeDocument : window.document;
	const containerEl = doc.createElement(display ? "div" : "span");
	containerEl.classList.add(
		"ne-math-widget",
		"ne-math-ole-fallback",
		display ? "ne-math-block" : "ne-math-inline"
	);
	containerEl.setAttribute("data-display", display ? "true" : "false");

	if (options.progId) {
		containerEl.setAttribute("data-ole-progid", options.progId);
	}

	const label = options.altText?.trim() || "Legacy equation";
	containerEl.setAttribute("role", "img");
	containerEl.setAttribute("aria-label", label);

	if (isSafePreviewImageUrl(options.previewImageUrl)) {
		const imgEl = doc.createElement("img");
		imgEl.classList.add("ne-math-ole-preview");
		imgEl.setAttribute("src", options.previewImageUrl?.trim() ?? "");
		imgEl.setAttribute("alt", label);
		containerEl.appendChild(imgEl);
		return containerEl;
	}

	const placeholderEl = doc.createElement("span");
	placeholderEl.classList.add("ne-math-ole-placeholder");
	placeholderEl.textContent = label;
	containerEl.appendChild(placeholderEl);
	return containerEl;
}
