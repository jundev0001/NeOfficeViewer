import * as obsidian from "obsidian";
import type { EmbedSubpathTarget } from "../contracts/types";

export const utf8Decoder = new TextDecoder("utf-8");
export const utf8Encoder = new TextEncoder();

export const clamp = (v: number, min: number, max: number): number => Math.min(max, Math.max(min, v));
export const toUint8Array = (input: ArrayBuffer | Uint8Array): Uint8Array =>
	input instanceof Uint8Array ? input : new Uint8Array(input);

export function toExactArrayBuffer(bytes: Uint8Array): ArrayBuffer {
	const copy = new ArrayBuffer(bytes.byteLength);
	new Uint8Array(copy).set(bytes);
	return copy;
}

export function bytesToBase64(bytes: Uint8Array): string {
	const parts: string[] = [];
	for (let i = 0; i < bytes.byteLength; i += 0x8000) {
		const slice = bytes.subarray(i, Math.min(i + 0x8000, bytes.byteLength));
		let chunk = "";
		for (let j = 0; j < slice.byteLength; j += 1) chunk += String.fromCharCode(slice[j] ?? 0);
		parts.push(chunk);
	}
	return btoa(parts.join(""));
}

const MAX_TRACKED_MEDIA_BLOB_BYTES = 16 * 1024 * 1024;
const MAX_TRACKED_MEDIA_BLOBS = 256;
const MEDIA_BLOB_REGISTRY = new Map<string, { bytes: Uint8Array; mimeType: string }>();

export function resolveSafeMediaBlobDataUrl(url: string): string | null {
	const entry = MEDIA_BLOB_REGISTRY.get(url);
	if (!entry) return null;
	return `data:${entry.mimeType};base64,${bytesToBase64(entry.bytes)}`;
}

export function createSafeMediaUrl(bytes: Uint8Array, mimeType: string, tracker?: string[] | Set<string>): string {
	if (typeof Blob !== "undefined" && typeof URL !== "undefined" && typeof URL.createObjectURL === "function") {
		try {
			const url = URL.createObjectURL(new Blob([toExactArrayBuffer(bytes)], { type: mimeType }));
			if (Array.isArray(tracker)) tracker.push(url);
			else tracker?.add(url);
			if (url.startsWith("blob:") && bytes.byteLength <= MAX_TRACKED_MEDIA_BLOB_BYTES) {
				if (MEDIA_BLOB_REGISTRY.size >= MAX_TRACKED_MEDIA_BLOBS) {
					const oldestKey = MEDIA_BLOB_REGISTRY.keys().next().value;
					if (oldestKey !== undefined) MEDIA_BLOB_REGISTRY.delete(oldestKey);
				}
				MEDIA_BLOB_REGISTRY.set(url, { bytes, mimeType });
			}
			return url;
		} catch {
			// Fall back to data URL in restricted hosts.
		}
	}
	return `data:${mimeType};base64,${bytesToBase64(bytes)}`;
}

export function revokeBlobUrls(urls: Iterable<string>): void {
	const canRevoke = typeof URL !== "undefined" && typeof URL.revokeObjectURL === "function";
	for (const url of urls) {
		if (!url.startsWith("blob:")) continue;
		MEDIA_BLOB_REGISTRY.delete(url);
		if (!canRevoke) continue;
		try {
			URL.revokeObjectURL(url);
		} catch {
			// Ignore revoke failures.
		}
	}
}

export const clearElement = (el: HTMLElement): void => {
	el.replaceChildren();
};

export function setCssVars(el: HTMLElement, vars: Record<string, string>): void {
	for (const [k, v] of Object.entries(vars)) el.style.setProperty(k, v);
}

export function setAttrs(el: Element, attrs: Record<string, string | null | undefined>): void {
	for (const [k, v] of Object.entries(attrs)) {
		if (v === null || v === undefined) el.removeAttribute(k);
		else el.setAttribute(k, v);
	}
}

export function tryParseJson<T>(raw: string | null | undefined): T | null {
	if (!raw) return null;
	try {
		return JSON.parse(raw) as T;
	} catch {
		return null;
	}
}

export function makeEl<K extends keyof HTMLElementTagNameMap>(
	_doc: Document,
	tag: K,
	cls?: string,
	text?: string,
	attrs?: Record<string, string>
): HTMLElementTagNameMap[K] {
	const el = createEl(tag);
	if (cls) el.className = cls;
	if (text !== undefined) el.textContent = text;
	if (attrs) setAttrs(el, attrs);
	return el;
}

export function makeBtn(
	doc: Document,
	cls: string,
	text: string,
	onClick: (evt: MouseEvent) => void,
	attrs?: Record<string, string>
): HTMLButtonElement {
	const btn = makeEl(doc, "button", cls, text, attrs);
	btn.type = "button";
	btn.addEventListener("click", onClick);
	return btn;
}

export function scrollIntoViewSafe(el: HTMLElement, options?: ScrollIntoViewOptions): void {
	if (typeof el.scrollIntoView !== "function") return;
	try {
		el.scrollIntoView(options ?? { behavior: "auto", block: "start" });
	} catch {
		try {
			el.scrollIntoView();
		} catch {
			// Ignore detached/JSDOM failures.
		}
	}
}

export function showNotice(message: string): void {
	const runtime = obsidian as unknown as { Notice?: new (msg: string) => unknown };
	if (typeof runtime.Notice !== "function") return;
	try {
		new runtime.Notice(message);
	} catch {
		// Ignore Notice failures outside Obsidian.
	}
}

export async function copyTextToClipboard(text: string, noticeMessage?: string): Promise<boolean> {
	if (typeof navigator === "undefined" || !navigator.clipboard || typeof navigator.clipboard.writeText !== "function") {
		return false;
	}
	try {
		await navigator.clipboard.writeText(text);
		if (noticeMessage) showNotice(noticeMessage);
		return true;
	} catch {
		return false;
	}
}

export const escapeMarkdownTableCell = (text: string, newline = "<br>"): string =>
	text.replace(/\|/g, "\\|").replace(/\r?\n/g, newline).trim();

export function getFileTitle(filePath: string): string {
	const norm = filePath.replace(/\\/g, "/");
	const base = norm.slice(norm.lastIndexOf("/") + 1);
	const dot = base.lastIndexOf(".");
	return dot > 0 ? base.slice(0, dot) : base;
}

export function buildSnippet(text: string, start: number, len: number, radius = 32, ellipsis = false): string {
	const from = Math.max(0, start - radius);
	const to = Math.min(text.length, start + len + radius);
	const body = text.slice(from, to).replace(/\s+/g, " ").trim();
	return ellipsis ? `${from > 0 ? "…" : ""}${body}${to < text.length ? "…" : ""}` : body;
}

export function unwrapMarks(marks: Iterable<HTMLElement>): void {
	const parents = new Set<Node>();
	for (const mark of marks) {
		const parent = mark.parentNode;
		if (!parent) continue;
		parent.replaceChild(mark.ownerDocument.createTextNode(mark.textContent ?? ""), mark);
		parents.add(parent);
	}
	for (const p of parents) p.normalize();
}

export function highlightContainerMatches(
	container: HTMLElement,
	query: string,
	markClass: string,
	skipSelector: string,
	onMatch?: (mark: HTMLElement, raw: string, hitIndex: number, occurrence: number) => void
): HTMLElement[] {
	const needle = query.toLowerCase();
	if (!needle) return [];
	const doc = container.ownerDocument;
	const walker = doc.createTreeWalker(container, NodeFilter.SHOW_TEXT);
	const nodes: Text[] = [];
	for (let n = walker.nextNode(); n; n = walker.nextNode()) {
		const parent = n.parentElement;
		if (parent && !parent.closest(skipSelector) && (n.nodeValue ?? "").toLowerCase().includes(needle)) {
			nodes.push(n as Text);
		}
	}
	const marks: HTMLElement[] = [];
	let occ = 0;
	for (const textNode of nodes) {
		const raw = textNode.nodeValue ?? "";
		const lower = raw.toLowerCase();
		let from = 0;
		let pos = lower.indexOf(needle, from);
		if (pos < 0) continue;
		const frag = createFragment();
		while (pos >= 0) {
			if (pos > from) frag.appendChild(doc.createTextNode(raw.slice(from, pos)));
			const mark = makeEl(doc, "mark", markClass, raw.slice(pos, pos + query.length));
			frag.appendChild(mark);
			marks.push(mark);
			onMatch?.(mark, raw, pos, occ++);
			from = pos + query.length;
			pos = lower.indexOf(needle, from);
		}
		if (from < raw.length) frag.appendChild(doc.createTextNode(raw.slice(from)));
		textNode.parentNode?.replaceChild(frag, textNode);
	}
	return marks;
}

const PAGE_RANGE_RE = /^#?page\s*=\s*(\d+)\s*-\s*(\d+)$/i;
const PAGE_SINGLE_RE = /^#?page\s*=\s*(\d+)$/i;
const PAGE_SLUG_RE = /^page-(\d+)$/i;

export function resolvePageSubpathIndices(
	target: EmbedSubpathTarget | undefined,
	totalPages: number,
	allowSlug = false
): number[] {
	if (totalPages <= 0 || !target || target.kind === "none") return [];
	const toIdx = (p: number): number => clamp(p - 1, 0, totalPages - 1);
	if (target.kind === "page") return [toIdx(target.page)];
	for (const candidate of [target.kind === "heading" ? target.heading : "", target.raw ?? ""]) {
		const trimmed = candidate.trim();
		if (!trimmed) continue;
		const rm = PAGE_RANGE_RE.exec(trimmed);
		if (rm) {
			const a = Number.parseInt(rm[1] ?? "0", 10);
			const b = Number.parseInt(rm[2] ?? "0", 10);
			if (Number.isSafeInteger(a) && Number.isSafeInteger(b) && a >= 1 && b >= 1) {
				const s = toIdx(Math.min(a, b));
				const e = toIdx(Math.max(a, b));
				return Array.from({ length: e - s + 1 }, (_, i) => s + i);
			}
		}
		const sm = PAGE_SINGLE_RE.exec(trimmed) ?? (allowSlug ? PAGE_SLUG_RE.exec(trimmed) : null);
		if (sm) {
			const n = Number.parseInt(sm[1] ?? "0", 10);
			if (Number.isSafeInteger(n) && n >= 1) return [toIdx(n)];
		}
	}
	return [];
}
