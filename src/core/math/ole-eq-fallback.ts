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

const SAFE_IMAGE_RE = /^(?:data:image\/(?:png|jpeg|jpg|gif|webp|bmp);base64,[A-Za-z0-9+/=\s]+|blob:.*)$/i;

export function isSafePreviewImageUrl(url: string | null | undefined): boolean {
	return Boolean(url && SAFE_IMAGE_RE.test(url.trim()));
}

function sanitizeTex(raw: string): string | null {
	let out = "";
	for (let i = 0; i < raw.length; i += 1) {
		const c = raw.charCodeAt(i);
		if (c === 0) break;
		if (c >= 32 && c <= 126) out += raw[i] ?? "";
		else if (c === 9 || c === 10 || c === 13) out += " ";
		else return null;
	}
	const trimmed = out.replace(/\s+/g, " ").trim();
	return trimmed.length > 0 ? trimmed : null;
}

export function extractOleEquationLatex(bytes: Uint8Array): string | null {
	if (bytes.byteLength === 0) return null;
	let decoded: string;
	try {
		decoded = new TextDecoder("latin1").decode(bytes);
	} catch { return null; }

	for (const re of [/\\\[([\s\S]{1,4000}?)\\\]/, /\$\$([\s\S]{1,4000}?)\$\$/]) {
		const m = re.exec(decoded);
		if (m) {
			const clean = sanitizeTex(m[1] ?? "");
			if (clean) return clean;
		}
	}
	const idx = decoded.indexOf("MathType!Translator");
	if (idx >= 0) {
		const m = /\$([^$\r\n]{1,1000})\$/.exec(decoded.slice(idx, idx + 4096));
		if (m) return sanitizeTex(m[1] ?? "");
	}
	return null;
}

export function createOleEquationFallbackWidget(options: OleEquationFallbackOptions): HTMLElement {
	const latex = options.latex?.trim() ?? "";
	const display = options.display ?? false;
	if (latex) {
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
	const el = doc.createElement(display ? "div" : "span");
	el.classList.add("ne-math-widget", "ne-math-ole-fallback", display ? "ne-math-block" : "ne-math-inline");
	el.setAttribute("data-display", display ? "true" : "false");
	if (options.progId) el.setAttribute("data-ole-progid", options.progId);

	const label = options.altText?.trim() || "Legacy equation";
	el.setAttribute("role", "img");
	el.setAttribute("aria-label", label);

	if (isSafePreviewImageUrl(options.previewImageUrl)) {
		const img = doc.createElement("img");
		img.classList.add("ne-math-ole-preview");
		img.setAttribute("src", options.previewImageUrl?.trim() ?? "");
		img.setAttribute("alt", label);
		el.appendChild(img);
		return el;
	}

	const ph = doc.createElement("span");
	ph.classList.add("ne-math-ole-placeholder");
	ph.textContent = label;
	el.appendChild(ph);
	return el;
}
