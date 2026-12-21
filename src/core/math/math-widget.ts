import * as obsidian from "obsidian";
import { t } from "../../i18n";

export interface MathRendererAdapter {
	renderMath: (latex: string, display: boolean) => HTMLElement;
	finishRenderMath?: () => Promise<void> | void;
}

export interface MathWidgetOptions {
	latex: string;
	display: boolean;
	enableClickCopy?: boolean;
	tooltipText?: string;
	onCopied?: (formatted: string) => void;
	mathRenderer?: MathRendererAdapter;
}

interface ObsidianRuntimeMathApi {
	loadMathJax?: () => Promise<void>;
	renderMath?: (source: string, display: boolean) => HTMLElement;
	finishRenderMath?: () => Promise<void>;
	Notice?: new (message: string) => unknown;
	setTooltip?: (el: HTMLElement, tooltip: string) => void;
}

const COPIED_FEEDBACK_DURATION_MS = 1500;

const pendingFinishCallbacks = new Set<() => Promise<void> | void>();
let finishFlushScheduled = false;
let mathJaxLoadPromise: Promise<boolean> | null = null;
let mathJaxReady = false;

function getObsidianRuntime(): ObsidianRuntimeMathApi {
	return obsidian;
}

/**
 * Ensures Obsidian's lazy MathJax runtime is loaded before calling `renderMath()`.
 * Safe no-op in non-Obsidian / headless test environments.
 */
export function preloadMathJax(): Promise<boolean> {
	if (mathJaxReady) {
		return Promise.resolve(true);
	}
	const runtime = getObsidianRuntime();
	if (typeof runtime.loadMathJax !== "function") {
		return Promise.resolve(false);
	}
	if (!mathJaxLoadPromise) {
		mathJaxLoadPromise = Promise.resolve()
			.then(() => runtime.loadMathJax?.())
			.then(() => {
				mathJaxReady = true;
				return true;
			})
			.catch(() => {
				mathJaxLoadPromise = null;
				return false;
			});
	}
	return mathJaxLoadPromise;
}

function resolveHostDocument(): Document {
	if (typeof activeDocument !== "undefined") {
		return activeDocument;
	}
	return window.document;
}

function resolveHostWindow(): Window {
	if (typeof activeWindow !== "undefined") {
		return activeWindow;
	}
	return window;
}

function scheduleFinishRenderMath(finishFn: () => Promise<void> | void): void {
	pendingFinishCallbacks.add(finishFn);
	if (finishFlushScheduled) {
		return;
	}
	finishFlushScheduled = true;
	void Promise.resolve().then(() => {
		finishFlushScheduled = false;
		const callbacks = Array.from(pendingFinishCallbacks);
		pendingFinishCallbacks.clear();
		for (const fn of callbacks) {
			try {
				const maybePromise = fn();
				if (maybePromise && typeof maybePromise.catch === "function") {
					maybePromise.catch(() => {
						// Ignore MathJax flush failures in detached or mocked hosts.
					});
				}
			} catch {
				// Ignore synchronous errors from unavailable MathJax engines.
			}
		}
	});
}

/**
 * Formats a LaTeX equation string for Obsidian Markdown clipboard paste:
 * `$latex$` for inline equations and `$$\nlatex\n$$` for display/block equations.
 */
export function formatLatexForClipboard(latex: string, display: boolean): string {
	const trimmed = latex.trim();
	if (display) {
		return `$$\n${trimmed}\n$$`;
	}
	return `$${trimmed}$`;
}

function createSemanticFallbackElement(latex: string, doc: Document): HTMLElement {
	const fallbackEl = doc.createElement("span");
	fallbackEl.classList.add("ne-math-fallback");
	fallbackEl.setAttribute("data-latex", latex);

	const codeEl = doc.createElement("code");
	codeEl.classList.add("ne-math-fallback-code");
	codeEl.textContent = latex;
	fallbackEl.appendChild(codeEl);

	return fallbackEl;
}

function renderMathContent(
	latex: string,
	display: boolean,
	doc: Document,
	widgetEl: HTMLElement,
	customRenderer?: MathRendererAdapter
): HTMLElement {
	const runtime = getObsidianRuntime();
	const renderFn = customRenderer?.renderMath ?? runtime.renderMath;
	const finishFn = customRenderer?.finishRenderMath ?? runtime.finishRenderMath;
	const canLazyLoadObsidianMathJax =
		!customRenderer && typeof runtime.loadMathJax === "function";

	if (typeof renderFn === "function") {
		try {
			const rendered = renderFn(latex, display);
			if (rendered && typeof rendered.nodeType === "number") {
				if (typeof finishFn === "function") {
					scheduleFinishRenderMath(finishFn);
				}
				if (canLazyLoadObsidianMathJax && !mathJaxReady) {
					void preloadMathJax().then((loaded) => {
						if (!loaded || typeof runtime.renderMath !== "function") {
							return;
						}
						// If initial render produced empty/untypeset output before MathJax loaded, upgrade it.
						const hasMathOutput =
							rendered.querySelector("mjx-container, svg, math") !== null;
						if (!hasMathOutput && rendered.parentNode === widgetEl) {
							try {
								const upgraded = runtime.renderMath(latex, display);
								if (upgraded && typeof upgraded.nodeType === "number") {
									widgetEl.replaceChild(upgraded, rendered);
								}
							} catch {
								// Keep existing rendered node on retry failure.
							}
						}
						if (typeof finishFn === "function") {
							scheduleFinishRenderMath(finishFn);
						}
					});
				}
				return rendered;
			}
		} catch {
			// Fall back cleanly; if Obsidian's MathJax has not loaded yet, load and upgrade in place.
		}
	}

	const fallbackEl = createSemanticFallbackElement(latex, doc);
	if (canLazyLoadObsidianMathJax && typeof runtime.renderMath === "function") {
		void preloadMathJax().then((loaded) => {
			if (!loaded || fallbackEl.parentNode !== widgetEl || typeof runtime.renderMath !== "function") {
				return;
			}
			try {
				const upgraded = runtime.renderMath(latex, display);
				if (upgraded && typeof upgraded.nodeType === "number") {
					widgetEl.replaceChild(upgraded, fallbackEl);
					if (typeof finishFn === "function") {
						scheduleFinishRenderMath(finishFn);
					}
				}
			} catch {
				// Keep semantic fallback if MathJax still cannot parse this expression.
			}
		});
	}
	return fallbackEl;
}

async function writeTextToClipboard(text: string): Promise<boolean> {
	if (
		typeof navigator === "undefined" ||
		!navigator.clipboard ||
		typeof navigator.clipboard.writeText !== "function"
	) {
		return false;
	}
	try {
		await navigator.clipboard.writeText(text);
		return true;
	} catch {
		return false;
	}
}

/**
 * Builds an interactive Obsidian math widget that renders LaTeX via Obsidian's
 * MathJax API (with batched `finishRenderMath()` and semantic fallback for headless/JSDOM),
 * and supports click + Enter/Space keyboard copy-to-clipboard.
 */
export function createMathWidget(options: MathWidgetOptions): HTMLElement {
	const doc = resolveHostDocument();
	const hostWin = resolveHostWindow();
	const latex = options.latex.trim();
	const display = options.display;
	const enableClickCopy = options.enableClickCopy ?? true;

	const widgetEl: HTMLElement = doc.createElement(display ? "div" : "span");
	widgetEl.classList.add("ne-math-widget", display ? "ne-math-block" : "ne-math-inline");
	widgetEl.setAttribute("data-latex", latex);
	widgetEl.setAttribute("data-display", display ? "true" : "false");

	const contentEl = renderMathContent(latex, display, doc, widgetEl, options.mathRenderer);
	widgetEl.appendChild(contentEl);

	if (!enableClickCopy) {
		widgetEl.setAttribute("role", "math");
		widgetEl.setAttribute("aria-label", latex);
		return widgetEl;
	}

	const runtime = getObsidianRuntime();
	const tooltip = options.tooltipText ?? t("settings.enableMathClickCopy.name");

	widgetEl.classList.add("ne-math-interactive");
	widgetEl.tabIndex = 0;
	widgetEl.setAttribute("role", "button");
	widgetEl.setAttribute("aria-label", `${tooltip}: ${latex}`);
	widgetEl.setAttribute("title", tooltip);

	if (typeof runtime.setTooltip === "function") {
		try {
			runtime.setTooltip(widgetEl, tooltip);
		} catch {
			// Ignore tooltip helper errors outside Obsidian.
		}
	}

	const badgeEl = doc.createElement("span");
	badgeEl.classList.add("ne-math-copy-badge");
	badgeEl.setAttribute("aria-hidden", "true");
	badgeEl.textContent = "LaTeX";
	widgetEl.appendChild(badgeEl);

	let copiedTimerId: number | null = null;

	const triggerCopy = async (): Promise<void> => {
		const formatted = formatLatexForClipboard(latex, display);
		const copied = await writeTextToClipboard(formatted);
		if (!copied) {
			return;
		}

		widgetEl.classList.add("ne-math-copied");
		if (copiedTimerId !== null) {
			hostWin.clearTimeout(copiedTimerId);
		}
		copiedTimerId = hostWin.setTimeout(() => {
			widgetEl.classList.remove("ne-math-copied");
			copiedTimerId = null;
		}, COPIED_FEEDBACK_DURATION_MS);

		if (typeof runtime.Notice === "function") {
			try {
				new runtime.Notice(t("toast.latexCopied"));
			} catch {
				// Ignore Notice failures outside Obsidian.
			}
		}

		options.onCopied?.(formatted);
	};

	widgetEl.addEventListener("click", (evt: Event) => {
		evt.stopPropagation();
		void triggerCopy();
	});

	widgetEl.addEventListener("keydown", (evt: KeyboardEvent) => {
		if (evt.key === "Enter" || evt.key === " " || evt.key === "Spacebar") {
			evt.preventDefault();
			evt.stopPropagation();
			void triggerCopy();
		}
	});

	return widgetEl;
}
