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
const PARAGRAPH_BREAK_LINE_PATTERN = /^[ ]{0,3}(?:>[ ]*)*$/;
const ATX_HEADING_LINE_PATTERN = /^[ ]{0,3}#{1,6}(?:[ \t]|$)/;

interface ScannedLineInfo {
	line: string;
	lineFrom: number;
	lineTo: number;
	kind: "text" | "single" | "break" | "fence";
}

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
 * and CommonMark inline backtick code spans (including spans crossing lines within a paragraph).
 */
export function findOfficeEmbedSpansInMarkdown(docText: string): OfficeEmbedSpan[] {
	const spans: OfficeEmbedSpan[] = [];
	const rawLines = docText.split("\n");
	const lineInfos: ScannedLineInfo[] = [];

	let offset = 0;
	let activeFenceChar: "`" | "~" | null = null;
	let activeFenceLen = 0;

	for (let lineIdx = 0; lineIdx < rawLines.length; lineIdx += 1) {
		const rawLine = rawLines[lineIdx] ?? "";
		const line = rawLine.endsWith("\r") ? rawLine.slice(0, -1) : rawLine;
		const lineFrom = offset;
		const lineTo = offset + line.length;
		offset += rawLine.length + 1;

		const fenceMatch = FENCE_OPEN_PATTERN.exec(line);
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
			lineInfos.push({ line, lineFrom, lineTo, kind: "fence" });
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
					lineInfos.push({ line, lineFrom, lineTo, kind: "fence" });
					continue;
				}
			}
		}

		if (PARAGRAPH_BREAK_LINE_PATTERN.test(line)) {
			lineInfos.push({ line, lineFrom, lineTo, kind: "break" });
		} else if (ATX_HEADING_LINE_PATTERN.test(line)) {
			lineInfos.push({ line, lineFrom, lineTo, kind: "single" });
		} else {
			lineInfos.push({ line, lineFrom, lineTo, kind: "text" });
		}
	}

	const scanParagraphRange = (startLineIdx: number, endLineIdx: number): void => {
		let hasEmbedCandidate = false;
		for (let i = startLineIdx; i <= endLineIdx; i += 1) {
			if (lineInfos[i]?.line.includes("![[")) {
				hasEmbedCandidate = true;
				break;
			}
		}
		if (!hasEmbedCandidate) {
			return;
		}

		const firstLine = lineInfos[startLineIdx];
		const lastLine = lineInfos[endLineIdx];
		if (!firstLine || !lastLine) {
			return;
		}

		const paraEnd = lastLine.lineTo;
		const failedTickCounts = new Set<number>();
		let curLineIdx = startLineIdx;
		let pos = firstLine.lineFrom;

		while (pos < paraEnd && curLineIdx <= endLineIdx) {
			const curLine = lineInfos[curLineIdx];
			if (!curLine) {
				break;
			}
			if (pos >= curLine.lineTo) {
				curLineIdx += 1;
				const nextLine = lineInfos[curLineIdx];
				if (!nextLine || curLineIdx > endLineIdx) {
					break;
				}
				pos = nextLine.lineFrom;
				continue;
			}
			if (pos < curLine.lineFrom) {
				pos = curLine.lineFrom;
			}

			// Outside code spans, a backslash escapes an immediately following backtick.
			if (
				docText[pos] === "\\" &&
				pos + 1 < curLine.lineTo &&
				docText[pos + 1] === "`"
			) {
				pos += 2;
				continue;
			}

			// Skip CommonMark inline code spans (`...`, ``...``, etc.) across lines within the paragraph.
			if (docText[pos] === "`") {
				let tickCount = 0;
				while (pos + tickCount < curLine.lineTo && docText[pos + tickCount] === "`") {
					tickCount += 1;
				}
				if (!failedTickCounts.has(tickCount)) {
					let scanLineIdx = curLineIdx;
					let scanPos = pos + tickCount;
					let closingEnd = -1;
					let closingLineIdx = curLineIdx;

					while (scanPos < paraEnd && scanLineIdx <= endLineIdx) {
						const scanLine = lineInfos[scanLineIdx];
						if (!scanLine) {
							break;
						}
						if (scanPos >= scanLine.lineTo) {
							scanLineIdx += 1;
							const nextScanLine = lineInfos[scanLineIdx];
							if (!nextScanLine || scanLineIdx > endLineIdx) {
								break;
							}
							scanPos = nextScanLine.lineFrom;
							continue;
						}
						if (docText[scanPos] === "`") {
							let runLen = 0;
							while (
								scanPos + runLen < scanLine.lineTo &&
								docText[scanPos + runLen] === "`"
							) {
								runLen += 1;
							}
							if (runLen === tickCount) {
								closingEnd = scanPos + runLen;
								closingLineIdx = scanLineIdx;
								break;
							}
							scanPos += runLen;
							continue;
						}
						scanPos += 1;
					}

					if (closingEnd >= 0) {
						pos = closingEnd;
						curLineIdx = closingLineIdx;
						continue;
					}
					failedTickCounts.add(tickCount);
				}

				pos += tickCount;
				continue;
			}

			if (
				docText[pos] === "!" &&
				pos + 2 < curLine.lineTo &&
				docText[pos + 1] === "[" &&
				docText[pos + 2] === "["
			) {
				const closeBracket = docText.indexOf("]]", pos + 3);
				if (closeBracket > pos + 3 && closeBracket + 2 <= curLine.lineTo) {
					const inner = docText.slice(pos + 3, closeBracket);
					if (!inner.includes("[") && !inner.includes("]")) {
						const parsed = parseOfficeEmbedLink(inner);
						if (parsed.linkpath.length > 0) {
							const localStart = pos - curLine.lineFrom;
							const localEnd = closeBracket + 2 - curLine.lineFrom;
							const before = curLine.line.slice(0, localStart).trim();
							const after = curLine.line.slice(localEnd).trim();
							spans.push({
								from: pos,
								to: closeBracket + 2,
								lineFrom: curLine.lineFrom,
								lineTo: curLine.lineTo,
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
	};

	let idx = 0;
	while (idx < lineInfos.length) {
		const info = lineInfos[idx];
		if (!info || info.kind === "fence" || info.kind === "break") {
			idx += 1;
			continue;
		}
		if (info.kind === "single") {
			scanParagraphRange(idx, idx);
			idx += 1;
			continue;
		}
		const startIdx = idx;
		while (idx + 1 < lineInfos.length && lineInfos[idx + 1]?.kind === "text") {
			idx += 1;
		}
		scanParagraphRange(startIdx, idx);
		idx += 1;
	}

	return spans;
}
