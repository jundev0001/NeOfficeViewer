import { normalizePath, Notice, TFile, type App } from "obsidian";
import {
	formatLocationLink,
	getFormatFamily,
	isOfficeExtension,
	parseEmbedSubpath,
	PasswordRequiredError,
	type DocumentOutlineItem,
	type EmbedSubpathTarget,
	type FormatRenderSession,
} from "../contracts/types";
import { t } from "../i18n";
import type { AdapterRegistry } from "../registry/adapter-registry";
import { sanitizeCompanionNoteFolder, type NeOfficeViewerSettings } from "../settings";
import { promptForDocumentPassword } from "../ui/password-modal";
import { clamp } from "../utils/dom";

export interface CompanionHostContext { readonly app: App; readonly registry: AdapterRegistry; readonly settings: NeOfficeViewerSettings }
export interface CompanionExtractionData { outline: DocumentOutlineItem[]; markdown: string }
export interface CompanionNoteResult { status: "created" | "opened"; file: TFile; path: string }
export interface FormatCompanionNoteOptions {
	filePath: string;
	basename: string;
	extension: string;
	extractedAtIso?: string;
	outline?: readonly DocumentOutlineItem[];
	extractedMarkdown?: string;
}

const MAX_COLLISION_ATTEMPTS = 1000;

function unquoteYamlScalar(rawValue: string): string {
	const trimmed = rawValue.trim();
	if (!trimmed) return "";
	if (trimmed.startsWith('"')) {
		let out = "";
		for (let i = 1; i < trimmed.length; i += 1) {
			const ch = trimmed[i] ?? "";
			if (ch === "\\" && i + 1 < trimmed.length) {
				const next = trimmed[++i] ?? "";
				out += next === "n" ? "\n" : next === "t" ? "\t" : next;
			} else if (ch === '"') return out.trim();
			else out += ch;
		}
		return out.trim();
	}
	if (trimmed.startsWith("'")) {
		let out = "";
		for (let i = 1; i < trimmed.length; i += 1) {
			if (trimmed[i] === "'") {
				if (trimmed[i + 1] === "'") { out += "'"; i += 1; } else return out.trim();
			} else out += trimmed[i] ?? "";
		}
		return out.trim();
	}
	const commentIdx = trimmed.indexOf(" #");
	return (commentIdx >= 0 ? trimmed.slice(0, commentIdx) : trimmed).trim();
}

export function extractCompanionSourceFromMarkdown(markdown: string): string | null {
	const lines = (markdown.startsWith("\uFEFF") ? markdown.slice(1) : markdown).split(/\r?\n/);
	if (lines[0]?.trim() !== "---") return null;
	for (let i = 1; i < lines.length; i += 1) {
		const line = lines[i] ?? "";
		const trimmed = line.trim();
		if (trimmed === "---" || trimmed === "...") return null;
		const match = /^source[ \t]*:(.*)$/.exec(line);
		if (match) return unquoteYamlScalar(match[1] ?? "") || null;
	}
	return null;
}

function isVaultFile(candidate: unknown): candidate is TFile {
	if (!candidate || typeof candidate !== "object") return false;
	if (typeof TFile === "function" && candidate instanceof TFile) return true;
	const m = candidate as { path?: unknown; extension?: unknown; basename?: unknown };
	return typeof m.path === "string" && typeof m.extension === "string" && typeof m.basename === "string";
}

export function resolveCompanionNotePath(file: Pick<TFile, "basename" | "parent">, companionNoteFolder: string): { folder: string; path: string } {
	const folder = sanitizeCompanionNoteFolder(companionNoteFolder) || (file.parent?.path === "/" ? "" : file.parent?.path ?? "");
	return { folder, path: normalizePath(folder ? `${folder}/${file.basename}.md` : `${file.basename}.md`) };
}

export interface CitedQuoteOptions {
	filePath: string;
	fileName: string;
	target: EmbedSubpathTarget;
	label?: string;
	text: string;
}

/** Counts display (`$$...$$`) and inline (`$...$`) LaTeX equations in extracted Markdown. */
export function countLatexEquations(markdown: string): number {
	if (!markdown) return 0;
	let count = 0;
	const stripped = markdown.replace(/\$\$[\s\S]+?\$\$/g, () => {
		count += 1;
		return " ";
	});
	for (let i = 0; i < stripped.length; i += 1) {
		if (stripped[i] !== "$" || (i > 0 && stripped[i - 1] === "\\")) continue;
		const next = stripped[i + 1];
		if (!next || next === " " || next === "\t" || next === "\n" || next === "\r" || next === "$") continue;
		let close = -1;
		for (let j = i + 1; j < stripped.length; j += 1) {
			const ch = stripped[j];
			if (ch === "\n" || ch === "\r") break;
			if (ch === "$" && stripped[j - 1] !== "\\") {
				const prev = stripped[j - 1];
				if (prev && prev !== " " && prev !== "\t") close = j;
				break;
			}
		}
		if (close > i + 1) {
			count += 1;
			i = close;
		}
	}
	return count;
}

/** Formats an excerpt with a navigable source wikilink as an Obsidian quote callout. */
export function formatCitedQuoteCallout(options: CitedQuoteOptions): string {
	const cleaned = options.text.replace(/\r\n?/g, "\n").trim();
	if (!cleaned) return "";
	const safeLabel = (options.label ?? "").replace(/\|/g, "\\|").replace(/\]\]/g, "\\]\\]").trim();
	const alias = safeLabel ? `${options.fileName} · ${safeLabel}` : options.fileName;
	const link = formatLocationLink(options.filePath, options.target, alias);
	const bodyLines = cleaned.split("\n").map((line) => (line.length > 0 ? `> ${line}` : ">"));
	return [`> [!quote] ${link}`, ...bodyLines].join("\n");
}

export function formatCompanionNoteMarkdown(options: FormatCompanionNoteOptions): string {
	const ext = options.extension.trim().toLowerCase();
	const family = getFormatFamily(ext) ?? undefined;
	const sourceLink = formatLocationLink(options.filePath, { kind: "none" }).replace(/\\/g, "\\\\").replace(/"/g, '\\"');
	const outline = options.outline ?? [];
	const body = (options.extractedMarkdown ?? "").trim();
	const equationCount = countLatexEquations(body);
	const lines = [
		"---",
		`source: "${sourceLink}"`,
		`format: ${ext}`,
		...(family ? [`family: ${family}`] : []),
		`sections: ${outline.length}`,
		`equations: ${equationCount}`,
		`extracted: ${options.extractedAtIso ?? new Date().toISOString()}`,
		"---",
		"",
		`# ${options.basename}`,
		"",
	];
	if (outline.length > 0) {
		lines.push("## Outline", "");
		for (const item of outline) {
			const alias = (item.title || item.subpath || "Section").replace(/\|/g, "\\|").replace(/\]\]/g, "\\]\\]").replace(/\s+/g, " ").trim();
			const target = item.target ?? parseEmbedSubpath(item.subpath, family);
			const link = target.kind !== "none"
				? formatLocationLink(options.filePath, target, alias)
				: item.subpath.trim()
					? `[[${options.filePath}${item.subpath.startsWith("#") ? item.subpath : `#${item.subpath}`}|${alias}]]`
					: formatLocationLink(options.filePath, { kind: "none" }, alias);
			lines.push(`${"  ".repeat(clamp(item.level - 1, 0, 5))}- ${link}`);
		}
		lines.push("");
	}
	if (body) lines.push(body, "");
	return lines.join("\n");
}

async function ensureFolderHierarchy(app: App, folderPath: string): Promise<void> {
	const normalized = normalizePath(folderPath);
	if (!normalized || normalized === ".") return;
	let current = "";
	for (const part of normalized.split("/").filter(Boolean)) {
		current = current ? `${current}/${part}` : part;
		if (!app.vault.getAbstractFileByPath(current)) await app.vault.createFolder(current);
	}
}

export async function extractDocumentForCompanion(
	host: CompanionHostContext,
	file: TFile,
	activeSession?: FormatRenderSession | null
): Promise<CompanionExtractionData | null> {
	if (activeSession) return { outline: activeSession.getOutline(), markdown: await activeSession.toMarkdown() };
	const ext = file.extension.toLowerCase();
	const adapter = isOfficeExtension(ext) ? host.registry.getAdapterForExtension(ext) : null;
	if (!adapter || !isOfficeExtension(ext)) return null;

	const data = await host.app.vault.readBinary(file);
	const offscreen = createDiv();
	let password: string | undefined;
	let isRetry = false;
	while (true) {
		let cancelled = false;
		let session: FormatRenderSession | null = null;
		try {
			session = await adapter.render({
				containerEl: offscreen, filePath: file.path, fileName: file.name, extension: ext, data, password,
				themeMode: host.settings.defaultThemeMode, wordLayout: host.settings.defaultWordLayout, enableMathClickCopy: host.settings.enableMathClickCopy,
				requestPassword: async (reason) => {
					const entered = await promptForDocumentPassword(host.app, { fileName: file.name, isRetry: isRetry || reason === "incorrect" });
					if (entered === null) cancelled = true;
					return entered;
				},
			});
			return { outline: session.getOutline(), markdown: await session.toMarkdown() };
		} catch (error) {
			if (error instanceof PasswordRequiredError) {
				if (error.reason === "unsupported-encryption" || cancelled) return null;
				const entered = await promptForDocumentPassword(host.app, { fileName: file.name, isRetry: isRetry || error.reason === "incorrect" });
				if (entered === null) return null;
				password = entered;
				isRetry = true;
				continue;
			}
			throw error;
		} finally {
			session?.destroy();
		}
	}
}

export async function createOrOpenCompanionNote(
	host: CompanionHostContext,
	file: TFile,
	options?: { activeSession?: FormatRenderSession | null; openInNewLeaf?: boolean; extractedAtIso?: string }
): Promise<CompanionNoteResult | null> {
	try {
		const { folder } = resolveCompanionNotePath(file, host.settings.companionNoteFolder);
		const expectedRaw = formatLocationLink(file.path, { kind: "none" });
		const expectedNorm = formatLocationLink(normalizePath(file.path), { kind: "none" });
		const vault = host.app.vault as { cachedRead?: (f: TFile) => Promise<string>; read?: (f: TFile) => Promise<string> };
		let targetPath: string | null = null;

		for (let suffix = 0; suffix < MAX_COLLISION_ATTEMPTS; suffix += 1) {
			const name = suffix === 0 ? `${file.basename}.md` : `${file.basename} (${suffix}).md`;
			const candidate = normalizePath(folder ? `${folder}/${name}` : name);
			const existing = host.app.vault.getAbstractFileByPath(candidate);
			if (!existing) { targetPath = candidate; break; }
			if (isVaultFile(existing)) {
				let content: string | null = null;
				try { content = typeof vault.cachedRead === "function" ? await vault.cachedRead(existing) : typeof vault.read === "function" ? await vault.read(existing) : null; }
				catch { content = null; }
				const src = content !== null ? extractCompanionSourceFromMarkdown(content) : null;
				if (src && (src === expectedRaw || src === expectedNorm)) {
					new Notice(t("toast.companionNoteOpened", { path: existing.path }));
					await host.app.workspace.getLeaf(options?.openInNewLeaf ?? true).openFile(existing);
					return { status: "opened", file: existing, path: existing.path };
				}
			}
		}

		if (!targetPath) throw new Error("Unable to allocate unique companion note path.");
		const extracted = await extractDocumentForCompanion(host, file, options?.activeSession);
		if (!extracted) return null;
		if (folder) await ensureFolderHierarchy(host.app, folder);

		const created = await host.app.vault.create(
			targetPath,
			formatCompanionNoteMarkdown({
				filePath: file.path, basename: file.basename, extension: file.extension,
				extractedAtIso: options?.extractedAtIso, outline: extracted.outline, extractedMarkdown: extracted.markdown,
			})
		);
		new Notice(t("toast.companionNoteCreated", { path: created.path }));
		await host.app.workspace.getLeaf(options?.openInNewLeaf ?? true).openFile(created);
		return { status: "created", file: created, path: created.path };
	} catch {
		new Notice(t("toast.companionNoteFailed"));
		return null;
	}
}

export async function exportDocumentToMarkdownClipboard(
	host: CompanionHostContext,
	file: TFile,
	activeSession?: FormatRenderSession | null
): Promise<string | null> {
	try {
		const markdown = (await extractDocumentForCompanion(host, file, activeSession))?.markdown.trim() ?? "";
		if (!markdown) { new Notice(t("toast.markdownUnavailable")); return null; }
		await window.navigator.clipboard.writeText(markdown);
		new Notice(t("toast.markdownCopied"));
		return markdown;
	} catch {
		new Notice(t("toast.markdownUnavailable"));
		return null;
	}
}
