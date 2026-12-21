import {
	formatEmbedSubpath,
	parseEmbedSubpath,
	type EmbedSubpathTarget,
	type OfficeFormatFamily,
} from "../contracts/types";
import { t } from "../i18n";

export interface ParsedOfficeEmbedLink {
	raw: string;
	linkpath: string;
	subpath: string;
	alias: string;
}

export interface OfficeEmbedSpan {
	from: number;
	to: number;
	lineFrom: number;
	lineTo: number;
	isStandaloneLine: boolean;
	parsed: ParsedOfficeEmbedLink;
}

const FENCE_OPEN_PATTERN = /^[ ]{0,3}(`{3,}|~{3,})/;

/**
 * Splits an Obsidian wikilink/embed target (`path#subpath|alias`) into its normalized components.
 */
export function parseOfficeEmbedLink(rawText: string): ParsedOfficeEmbedLink {
	const raw = rawText.trim();
	if (!raw) {
		return { raw: "", linkpath: "", subpath: "", alias: "" };
	}

	const pipeIndex = raw.indexOf("|");
	const targetPart = (pipeIndex >= 0 ? raw.slice(0, pipeIndex) : raw).trim();
	const alias = pipeIndex >= 0 ? raw.slice(pipeIndex + 1).trim() : "";

	const hashIndex = targetPart.indexOf("#");
	if (hashIndex < 0) {
		return {
			raw,
			linkpath: targetPart,
			subpath: "",
			alias,
		};
	}

	const linkpath = targetPart.slice(0, hashIndex).trim();
	const rawSubpath = targetPart.slice(hashIndex).trim();
	const subpath = rawSubpath === "#" ? "" : rawSubpath;

	return {
		raw,
		linkpath,
		subpath,
		alias,
	};
}

/**
 * Resolves an embed subpath into an `EmbedSubpathTarget`, applying sensible per-family defaults
 * when no `#subpath` is provided (`#slide=1` for PPT, `#page=1` for Word/HWP/TIFF, first sheet for Excel).
 */
export function resolveDefaultEmbedTarget(
	subpath: string,
	family: OfficeFormatFamily
): EmbedSubpathTarget {
	const parsed = parseEmbedSubpath(subpath, family);
	if (parsed.kind !== "none") {
		return parsed;
	}

	switch (family) {
		case "ppt":
			return { kind: "slide", slide: 1 };
		case "hwp":
		case "tiff":
		case "word":
			return { kind: "page", page: 1 };
		case "excel":
			return { kind: "none" };
	}
}

/**
 * Formats a compact badge label shown in an embed card header.
 */
export function formatEmbedBadgeLabel(
	target: EmbedSubpathTarget,
	family: OfficeFormatFamily
): string {
	const formatted = formatEmbedSubpath(target);
	if (formatted) {
		return formatted;
	}
	if (family === "excel") {
		return t("embed.firstSheet");
	}
	if (family === "ppt") {
		return "#slide=1";
	}
	return "#page=1";
}

/**
 * Builds the `workspace.openLinkText(...)` target string for opening a file directly at the embed location.
 */
export function buildOpenLinkTarget(
	filePath: string,
	target: EmbedSubpathTarget,
	rawSubpath: string
): string {
	const trimmedRaw = rawSubpath.trim();
	if (trimmedRaw.length > 0 && trimmedRaw !== "#") {
		const normalizedSubpath = trimmedRaw.startsWith("#") ? trimmedRaw : `#${trimmedRaw}`;
		return `${filePath}${normalizedSubpath}`;
	}
	const formatted = formatEmbedSubpath(target);
	if (formatted) {
		return `${filePath}${formatted}`;
	}
	return filePath;
}

/**
 * Scans a Markdown document for `![[...]]` embed spans while skipping fenced code blocks
 * and inline backtick code spans.
 */
export function findOfficeEmbedSpansInMarkdown(docText: string): OfficeEmbedSpan[] {
	const spans: OfficeEmbedSpan[] = [];
	const lines = docText.split("\n");

	let offset = 0;
	let activeFenceChar: "`" | "~" | null = null;
	let activeFenceLen = 0;
	let codeSpanEnd = 0;

	for (let lineIdx = 0; lineIdx < lines.length; lineIdx += 1) {
		const rawLine = lines[lineIdx] ?? "";
		const line = rawLine.endsWith("\r") ? rawLine.slice(0, -1) : rawLine;
		const lineFrom = offset;
		const lineTo = offset + line.length;
		offset += rawLine.length + 1;

		const fenceMatch = lineFrom >= codeSpanEnd ? FENCE_OPEN_PATTERN.exec(line) : null;
		if (activeFenceChar !== null) {
			if (fenceMatch) {
				const token = fenceMatch[1] ?? "";
				if (
					token.startsWith(activeFenceChar) &&
					token.length >= activeFenceLen &&
					line.slice(fenceMatch[0].length).trim().length === 0
				) {
					activeFenceChar = null;
					activeFenceLen = 0;
				}
			}
			continue;
		}

		if (fenceMatch) {
			const token = fenceMatch[1] ?? "";
			const ch = token[0];
			if (ch === "`" || ch === "~") {
				// Backtick info strings cannot contain backticks per CommonMark.
				const rest = line.slice(fenceMatch[0].length);
				if (ch === "~" || !rest.includes("`")) {
					activeFenceChar = ch;
					activeFenceLen = token.length;
					continue;
				}
			}
		}

		let pos = 0;
		while (pos < line.length) {
			if (lineFrom + pos < codeSpanEnd) {
				pos = Math.min(line.length, codeSpanEnd - lineFrom);
				continue;
			}
			// Code spans may cross lines; only an equal-length backtick run closes them.
			if (line[pos] === "`") {
				let tickCount = 0;
				while (pos + tickCount < line.length && line[pos + tickCount] === "`") {
					tickCount += 1;
				}
				const runs = /`+/g;
				runs.lastIndex = lineFrom + pos + tickCount;
				let closing: RegExpExecArray | null;
				while ((closing = runs.exec(docText)) !== null) {
					if (closing[0].length === tickCount) {
						codeSpanEnd = closing.index + tickCount;
						break;
					}
				}
				pos += tickCount;
				continue;
			}

			if (line[pos] === "!" && line[pos + 1] === "[" && line[pos + 2] === "[") {
				const closeBracket = line.indexOf("]]", pos + 3);
				if (closeBracket > pos + 3) {
					const inner = line.slice(pos + 3, closeBracket);
					if (!inner.includes("[") && !inner.includes("]")) {
						const parsed = parseOfficeEmbedLink(inner);
						if (parsed.linkpath.length > 0) {
							const spanFrom = lineFrom + pos;
							const spanTo = lineFrom + closeBracket + 2;
							const before = line.slice(0, pos).trim();
							const after = line.slice(closeBracket + 2).trim();
							spans.push({
								from: spanFrom,
								to: spanTo,
								lineFrom,
								lineTo,
								isStandaloneLine: before.length === 0 && after.length === 0,
								parsed,
							});
						}
					}
					pos = closeBracket + 2;
					continue;
				}
			}

			pos += 1;
		}
	}

	return spans;
}
