import { normalizePath, Notice, TFile, type App } from "obsidian";
import {
	formatLocationLink,
	getFormatFamily,
	isOfficeExtension,
	parseEmbedSubpath,
	PasswordRequiredError,
	type DocumentOutlineItem,
	type FormatRenderSession,
} from "../contracts/types";
import { t } from "../i18n";
import type { AdapterRegistry } from "../registry/adapter-registry";
import { sanitizeCompanionNoteFolder, type NeOfficeViewerSettings } from "../settings";
import { promptForDocumentPassword } from "../ui/password-modal";

export interface CompanionHostContext {
	readonly app: App;
	readonly registry: AdapterRegistry;
	readonly settings: NeOfficeViewerSettings;
}

export interface CompanionExtractionData {
	outline: DocumentOutlineItem[];
	markdown: string;
}

export interface CompanionNoteResult {
	status: "created" | "opened";
	file: TFile;
	path: string;
}

export interface FormatCompanionNoteOptions {
	filePath: string;
	basename: string;
	extension: string;
	extractedAtIso?: string;
	outline?: readonly DocumentOutlineItem[];
	extractedMarkdown?: string;
}

const MAX_COMPANION_COLLISION_ATTEMPTS = 1000;

function escapeYamlDoubleQuoted(value: string): string {
	return value.replace(/\\/g, "\\\\").replace(/"/g, '\\"');
}

function unquoteYamlScalar(rawValue: string): string {
	const trimmed = rawValue.trim();
	if (!trimmed) {
		return "";
	}
	if (trimmed.startsWith('"')) {
		let out = "";
		let escaped = false;
		for (let i = 1; i < trimmed.length; i += 1) {
			const ch = trimmed[i] ?? "";
			if (escaped) {
				if (ch === "n") {
					out += "\n";
				} else if (ch === "t") {
					out += "\t";
				} else {
					out += ch;
				}
				escaped = false;
				continue;
			}
			if (ch === "\\") {
				escaped = true;
				continue;
			}
			if (ch === '"') {
				return out.trim();
			}
			out += ch;
		}
		return out.trim();
	}
	if (trimmed.startsWith("'")) {
		let out = "";
		for (let i = 1; i < trimmed.length; i += 1) {
			const ch = trimmed[i] ?? "";
			if (ch === "'") {
				if (trimmed[i + 1] === "'") {
					out += "'";
					i += 1;
					continue;
				}
				return out.trim();
			}
			out += ch;
		}
		return out.trim();
	}
	const commentIdx = trimmed.indexOf(" #");
	return (commentIdx >= 0 ? trimmed.slice(0, commentIdx) : trimmed).trim();
}

/**
 * Extracts the YAML frontmatter `source:` value from a companion Markdown note, if present.
 */
export function extractCompanionSourceFromMarkdown(markdown: string): string | null {
	const normalized = markdown.startsWith("\uFEFF") ? markdown.slice(1) : markdown;
	const lines = normalized.split(/\r?\n/);
	if (lines[0]?.trim() !== "---") {
		return null;
	}
	for (let i = 1; i < lines.length; i += 1) {
		const line = lines[i] ?? "";
		const trimmed = line.trim();
		if (trimmed === "---" || trimmed === "...") {
			return null;
		}
		const match = /^source[ \t]*:(.*)$/.exec(line);
		if (match) {
			const value = unquoteYamlScalar(match[1] ?? "");
			return value.length > 0 ? value : null;
		}
	}
	return null;
}

function companionNoteMatchesSource(markdown: string, filePath: string): boolean {
	const source = extractCompanionSourceFromMarkdown(markdown);
	if (!source) {
		return false;
	}
	const expectedRaw = formatLocationLink(filePath, { kind: "none" });
	const expectedNormalized = formatLocationLink(normalizePath(filePath), { kind: "none" });
	return source === expectedRaw || source === expectedNormalized;
}

function buildCompanionCandidatePath(
	folder: string,
	basename: string,
	suffixIndex: number
): string {
	const fileName = suffixIndex === 0 ? `${basename}.md` : `${basename} (${suffixIndex}).md`;
	return folder ? normalizePath(`${folder}/${fileName}`) : normalizePath(fileName);
}

async function readExistingMarkdown(app: App, file: TFile): Promise<string | null> {
	const vault = app.vault as {
		cachedRead?: (target: TFile) => Promise<string>;
		read?: (target: TFile) => Promise<string>;
	};
	try {
		if (typeof vault.cachedRead === "function") {
			return await vault.cachedRead(file);
		}
		if (typeof vault.read === "function") {
			return await vault.read(file);
		}
	} catch {
		return null;
	}
	return null;
}

function escapeLinkAlias(alias: string): string {
	return alias.replace(/\|/g, "\\|").replace(/\]\]/g, "\\]\\]").replace(/\s+/g, " ").trim();
}

function isVaultFile(candidate: unknown): candidate is TFile {
	if (!candidate || typeof candidate !== "object") {
		return false;
	}
	if (typeof TFile === "function" && candidate instanceof TFile) {
		return true;
	}
	const maybe = candidate as { path?: unknown; extension?: unknown; basename?: unknown };
	return (
		typeof maybe.path === "string" &&
		typeof maybe.extension === "string" &&
		typeof maybe.basename === "string"
	);
}

/**
 * Resolves the deterministic vault path for a companion Markdown note based on user settings.
 */
export function resolveCompanionNotePath(
	file: Pick<TFile, "basename" | "parent">,
	companionNoteFolder: string
): { folder: string; path: string } {
	const folderPref = sanitizeCompanionNoteFolder(companionNoteFolder);
	const parentPath = file.parent?.path ?? "";
	const folder = folderPref || (parentPath === "/" ? "" : parentPath);
	const path = folder
		? normalizePath(`${folder}/${file.basename}.md`)
		: normalizePath(`${file.basename}.md`);
	return { folder, path };
}

/**
 * Builds clean YAML frontmatter, navigable outline links, and extracted Markdown/LaTeX content.
 */
export function formatCompanionNoteMarkdown(options: FormatCompanionNoteOptions): string {
	const ext = options.extension.trim().toLowerCase();
	const family = getFormatFamily(ext) ?? undefined;
	const extractedAt = options.extractedAtIso ?? new Date().toISOString();
	const sourceLink = formatLocationLink(options.filePath, { kind: "none" });

	const lines: string[] = [
		"---",
		`source: "${escapeYamlDoubleQuoted(sourceLink)}"`,
		`format: ${ext}`,
		`extracted: ${extractedAt}`,
		"---",
		"",
		`# ${options.basename}`,
		"",
	];

	const outline = options.outline ?? [];
	if (outline.length > 0) {
		lines.push("## Outline", "");
		for (const item of outline) {
			const cleanTitle = escapeLinkAlias(item.title || item.subpath || "Section");
			const target = item.target ?? parseEmbedSubpath(item.subpath, family);
			const indent = "  ".repeat(Math.max(0, Math.min(5, item.level - 1)));
			let link: string;
			if (target.kind !== "none") {
				link = formatLocationLink(options.filePath, target, cleanTitle);
			} else if (item.subpath.trim().length > 0) {
				const sub = item.subpath.startsWith("#") ? item.subpath : `#${item.subpath}`;
				link = `[[${options.filePath}${sub}|${cleanTitle}]]`;
			} else {
				link = formatLocationLink(options.filePath, { kind: "none" }, cleanTitle);
			}
			lines.push(`${indent}- ${link}`);
		}
		lines.push("");
	}

	const extractedBody = (options.extractedMarkdown ?? "").trim();
	if (extractedBody.length > 0) {
		lines.push(extractedBody, "");
	}

	return lines.join("\n");
}

async function ensureFolderHierarchy(app: App, folderPath: string): Promise<void> {
	const normalized = normalizePath(folderPath);
	if (!normalized || normalized === ".") {
		return;
	}
	const parts = normalized.split("/").filter((part) => part.length > 0);
	let current = "";
	for (const part of parts) {
		current = current ? `${current}/${part}` : part;
		if (!app.vault.getAbstractFileByPath(current)) {
			await app.vault.createFolder(current);
		}
	}
}

/**
 * Extracts outline items and Markdown (including tables & LaTeX equations) for a supported file.
 * Reuses an already-open session when available, or performs a clean disposable offscreen extraction.
 */
export async function extractDocumentForCompanion(
	host: CompanionHostContext,
	file: TFile,
	activeSession?: FormatRenderSession | null
): Promise<CompanionExtractionData | null> {
	if (activeSession) {
		const outline = activeSession.getOutline();
		const markdown = await activeSession.toMarkdown();
		return { outline, markdown };
	}

	const ext = file.extension.toLowerCase();
	if (!isOfficeExtension(ext)) {
		return null;
	}
	const adapter = host.registry.getAdapterForExtension(ext);
	if (!adapter) {
		return null;
	}

	const data = await host.app.vault.readBinary(file);
	const offscreenContainer = window.document.createElement("div");

	let password: string | undefined;
	let isRetry = false;

	while (true) {
		let cancelledInAdapter = false;
		let session: FormatRenderSession | null = null;
		try {
			session = await adapter.render({
				containerEl: offscreenContainer,
				filePath: file.path,
				fileName: file.name,
				extension: ext,
				data,
				password,
				themeMode: host.settings.defaultThemeMode,
				wordLayout: host.settings.defaultWordLayout,
				enableMathClickCopy: host.settings.enableMathClickCopy,
				requestPassword: async (reason) => {
					const entered = await promptForDocumentPassword(host.app, {
						fileName: file.name,
						isRetry: isRetry || reason === "incorrect",
					});
					if (entered === null) {
						cancelledInAdapter = true;
					}
					return entered;
				},
			});

			const outline = session.getOutline();
			const markdown = await session.toMarkdown();
			return { outline, markdown };
		} catch (error) {
			if (error instanceof PasswordRequiredError) {
				if (error.reason === "unsupported-encryption" || cancelledInAdapter) {
					return null;
				}
				const entered = await promptForDocumentPassword(host.app, {
					fileName: file.name,
					isRetry: isRetry || error.reason === "incorrect",
				});
				if (entered === null) {
					return null;
				}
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

/**
 * Strictly opt-in companion note creator.
 * Never overwrites an existing companion note — opens the existing file to preserve user edits.
 */
export async function createOrOpenCompanionNote(
	host: CompanionHostContext,
	file: TFile,
	options?: {
		activeSession?: FormatRenderSession | null;
		openInNewLeaf?: boolean;
		extractedAtIso?: string;
	}
): Promise<CompanionNoteResult | null> {
	try {
		const { folder } = resolveCompanionNotePath(
			file,
			host.settings.companionNoteFolder
		);
		let targetPath: string | null = null;

		for (let suffix = 0; suffix < MAX_COMPANION_COLLISION_ATTEMPTS; suffix += 1) {
			const candidatePath = buildCompanionCandidatePath(folder, file.basename, suffix);
			const existing = host.app.vault.getAbstractFileByPath(candidatePath);
			if (!existing) {
				targetPath = candidatePath;
				break;
			}
			if (isVaultFile(existing)) {
				const existingContent = await readExistingMarkdown(host.app, existing);
				if (
					existingContent !== null &&
					companionNoteMatchesSource(existingContent, file.path)
				) {
					new Notice(t("toast.companionNoteOpened", { path: existing.path }));
					await host.app.workspace
						.getLeaf(options?.openInNewLeaf ?? true)
						.openFile(existing);
					return { status: "opened", file: existing, path: existing.path };
				}
			}
		}

		if (!targetPath) {
			throw new Error("Unable to allocate unique companion note path.");
		}

		const extracted = await extractDocumentForCompanion(host, file, options?.activeSession);
		if (!extracted) {
			return null;
		}

		if (folder) {
			await ensureFolderHierarchy(host.app, folder);
		}

		const content = formatCompanionNoteMarkdown({
			filePath: file.path,
			basename: file.basename,
			extension: file.extension,
			extractedAtIso: options?.extractedAtIso,
			outline: extracted.outline,
			extractedMarkdown: extracted.markdown,
		});

		const createdFile = await host.app.vault.create(targetPath, content);
		new Notice(t("toast.companionNoteCreated", { path: createdFile.path }));
		await host.app.workspace.getLeaf(options?.openInNewLeaf ?? true).openFile(createdFile);
		return { status: "created", file: createdFile, path: createdFile.path };
	} catch {
		new Notice(t("toast.companionNoteFailed"));
		return null;
	}
}

/**
 * Strictly opt-in Markdown export copying extracted Markdown (tables & LaTeX) to clipboard.
 */
export async function exportDocumentToMarkdownClipboard(
	host: CompanionHostContext,
	file: TFile,
	activeSession?: FormatRenderSession | null
): Promise<string | null> {
	try {
		const extracted = await extractDocumentForCompanion(host, file, activeSession);
		const markdown = extracted?.markdown.trim() ?? "";
		if (!markdown) {
			new Notice(t("toast.markdownUnavailable"));
			return null;
		}
		await window.navigator.clipboard.writeText(markdown);
		new Notice(t("toast.markdownCopied"));
		return markdown;
	} catch {
		new Notice(t("toast.markdownUnavailable"));
		return null;
	}
}
