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

const pendingFinish = new Set<() => Promise<void> | void>();
let flushScheduled = false;
let mathJaxLoadPromise: Promise<boolean> | null = null;
let mathJaxReady = false;

export function preloadMathJax(): Promise<boolean> {
	if (mathJaxReady) return Promise.resolve(true);
	const runtime: ObsidianRuntimeMathApi = obsidian;
	if (typeof runtime.loadMathJax !== "function") return Promise.resolve(false);
	if (!mathJaxLoadPromise) {
		mathJaxLoadPromise = Promise.resolve()
			.then(() => runtime.loadMathJax?.())
			.then(() => { mathJaxReady = true; return true; })
			.catch(() => { mathJaxLoadPromise = null; return false; });
	}
	return mathJaxLoadPromise;
}

function scheduleFinish(fn: () => Promise<void> | void): void {
	pendingFinish.add(fn);
	if (flushScheduled) return;
	flushScheduled = true;
	void Promise.resolve().then(() => {
		flushScheduled = false;
		const callbacks = Array.from(pendingFinish);
		pendingFinish.clear();
		for (const cb of callbacks) {
			try {
				const res = cb();
				if (res && typeof res.catch === "function") res.catch(() => undefined);
			} catch { /* ignore */ }
		}
	});
}

export function formatLatexForClipboard(latex: string, display: boolean): string {
	const trimmed = latex.trim();
	return display ? `$$\n${trimmed}\n$$` : `$${trimmed}$`;
}

function scheduleMathJaxUpgrade(
	runtime: ObsidianRuntimeMathApi,
	target: HTMLElement,
	widgetEl: HTMLElement,
	latex: string,
	display: boolean,
	finishFn: (() => Promise<void> | void) | undefined,
	checkRendered: boolean
): void {
	void preloadMathJax().then((loaded) => {
		if (!loaded || typeof runtime.renderMath !== "function") return;
		const needsUpgrade = !checkRendered || target.querySelector("mjx-container, svg, math") === null;
		if (needsUpgrade && target.parentNode === widgetEl) {
			try {
				const upgraded = runtime.renderMath(latex, display);
				if (upgraded && typeof upgraded.nodeType === "number") {
					widgetEl.replaceChild(upgraded, target);
					if (typeof finishFn === "function") scheduleFinish(finishFn);
					return;
				}
			} catch { /* keep current node */ }
		}
		if (checkRendered && typeof finishFn === "function") scheduleFinish(finishFn);
	});
}

function renderMathContent(
	latex: string,
	display: boolean,
	doc: Document,
	widgetEl: HTMLElement,
	custom?: MathRendererAdapter
): HTMLElement {
	const runtime: ObsidianRuntimeMathApi = obsidian;
	const renderFn = custom?.renderMath ?? runtime.renderMath;
	const finishFn = custom?.finishRenderMath ?? runtime.finishRenderMath;
	const canLazyLoad = !custom && typeof runtime.loadMathJax === "function";

	if (typeof renderFn === "function") {
		try {
			const rendered = renderFn(latex, display);
			if (rendered && typeof rendered.nodeType === "number") {
				if (typeof finishFn === "function") scheduleFinish(finishFn);
				if (canLazyLoad && !mathJaxReady) {
					scheduleMathJaxUpgrade(runtime, rendered, widgetEl, latex, display, finishFn, true);
				}
				return rendered;
			}
		} catch { /* fall back to semantic element */ }
	}

	const fallback = doc.createElement("span");
	fallback.classList.add("ne-math-fallback");
	fallback.setAttribute("data-latex", latex);
	const code = doc.createElement("code");
	code.classList.add("ne-math-fallback-code");
	code.textContent = latex;
	fallback.appendChild(code);

	if (canLazyLoad && typeof runtime.renderMath === "function") {
		scheduleMathJaxUpgrade(runtime, fallback, widgetEl, latex, display, finishFn, false);
	}
	return fallback;
}

export function createMathWidget(options: MathWidgetOptions): HTMLElement {
	const doc = typeof activeDocument !== "undefined" ? activeDocument : window.document;
	const hostWin = typeof activeWindow !== "undefined" ? activeWindow : window;
	const latex = options.latex.trim();
	const display = options.display;

	const widgetEl: HTMLElement = doc.createElement(display ? "div" : "span");
	widgetEl.classList.add("ne-math-widget", display ? "ne-math-block" : "ne-math-inline");
	widgetEl.setAttribute("data-latex", latex);
	widgetEl.setAttribute("data-display", display ? "true" : "false");
	widgetEl.appendChild(renderMathContent(latex, display, doc, widgetEl, options.mathRenderer));

	if (options.enableClickCopy === false) {
		widgetEl.setAttribute("role", "math");
		widgetEl.setAttribute("aria-label", latex);
		return widgetEl;
	}

	const runtime: ObsidianRuntimeMathApi = obsidian;
	const tooltip = options.tooltipText ?? t("settings.enableMathClickCopy.name");
	widgetEl.classList.add("ne-math-interactive");
	widgetEl.tabIndex = 0;
	widgetEl.setAttribute("role", "button");
	widgetEl.setAttribute("aria-label", `${tooltip}: ${latex}`);
	widgetEl.setAttribute("title", tooltip);
	if (typeof runtime.setTooltip === "function") {
		try { runtime.setTooltip(widgetEl, tooltip); } catch { /* ignore */ }
	}

	const badge = doc.createElement("span");
	badge.classList.add("ne-math-copy-badge");
	badge.setAttribute("aria-hidden", "true");
	badge.textContent = "LaTeX";
	widgetEl.appendChild(badge);

	let timerId: number | null = null;
	const triggerCopy = async (): Promise<void> => {
		if (typeof navigator === "undefined" || typeof navigator.clipboard?.writeText !== "function") return;
		const formatted = formatLatexForClipboard(latex, display);
		try {
			await navigator.clipboard.writeText(formatted);
		} catch { return; }

		widgetEl.classList.add("ne-math-copied");
		if (timerId !== null) hostWin.clearTimeout(timerId);
		timerId = hostWin.setTimeout(() => {
			widgetEl.classList.remove("ne-math-copied");
			timerId = null;
		}, 1500);
		if (typeof runtime.Notice === "function") {
			try { new runtime.Notice(t("toast.latexCopied")); } catch { /* ignore */ }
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
