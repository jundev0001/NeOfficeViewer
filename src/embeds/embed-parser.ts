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

const FENCE_OPEN_RE = /^[ ]{0,3}(`{3,}|~{3,})/;
const PARA_BREAK_RE = /^[ ]{0,3}(?:>[ ]*)*$/;
const ATX_HEADING_RE = /^[ ]{0,3}#{1,6}(?:[ \t]|$)/;

interface ScannedLine {
	line: string;
	lineFrom: number;
	lineTo: number;
	kind: "text" | "single" | "break" | "fence";
}

export function parseOfficeEmbedLink(rawText: string): ParsedOfficeEmbedLink {
	const raw = rawText.trim();
	if (!raw) return { raw: "", linkpath: "", subpath: "", alias: "" };
	const pipeIdx = raw.indexOf("|");
	const targetPart = (pipeIdx >= 0 ? raw.slice(0, pipeIdx) : raw).trim();
	const alias = pipeIdx >= 0 ? raw.slice(pipeIdx + 1).trim() : "";
	const hashIdx = targetPart.indexOf("#");
	if (hashIdx < 0) return { raw, linkpath: targetPart, subpath: "", alias };
	const rawSubpath = targetPart.slice(hashIdx).trim();
	return {
		raw,
		linkpath: targetPart.slice(0, hashIdx).trim(),
		subpath: rawSubpath === "#" ? "" : rawSubpath,
		alias,
	};
}

export function resolveDefaultEmbedTarget(subpath: string, family: OfficeFormatFamily): EmbedSubpathTarget {
	const parsed = parseEmbedSubpath(subpath, family);
	if (parsed.kind !== "none") return parsed;
	if (family === "ppt") return { kind: "slide", slide: 1 };
	if (family === "excel") return { kind: "none" };
	return { kind: "page", page: 1 };
}

export function formatEmbedBadgeLabel(target: EmbedSubpathTarget, family: OfficeFormatFamily): string {
	return formatEmbedSubpath(target) || (family === "excel" ? t("embed.firstSheet") : family === "ppt" ? "#slide=1" : "#page=1");
}

export function buildOpenLinkTarget(filePath: string, target: EmbedSubpathTarget, rawSubpath: string): string {
	const trimmed = rawSubpath.trim();
	if (trimmed.length > 0 && trimmed !== "#") return `${filePath}${trimmed.startsWith("#") ? trimmed : `#${trimmed}`}`;
	const formatted = formatEmbedSubpath(target);
	return formatted ? `${filePath}${formatted}` : filePath;
}

export function findOfficeEmbedSpansInMarkdown(docText: string): OfficeEmbedSpan[] {
	const spans: OfficeEmbedSpan[] = [];
	const lines: ScannedLine[] = [];
	let offset = 0;
	let fenceChar: "`" | "~" | null = null;
	let fenceLen = 0;

	for (const rawLine of docText.split("\n")) {
		const line = rawLine.endsWith("\r") ? rawLine.slice(0, -1) : rawLine;
		const lineFrom = offset;
		const lineTo = offset + line.length;
		offset += rawLine.length + 1;
		const fm = FENCE_OPEN_RE.exec(line);

		if (fenceChar !== null) {
			const tok = fm?.[1] ?? "";
			if (fm && tok.startsWith(fenceChar) && tok.length >= fenceLen && !line.slice(fm[0].length).trim()) {
				fenceChar = null;
				fenceLen = 0;
			}
			lines.push({ line, lineFrom, lineTo, kind: "fence" });
			continue;
		}
		if (fm) {
			const tok = fm[1] ?? "";
			const ch = tok[0];
			if ((ch === "`" && !line.slice(fm[0].length).includes("`")) || ch === "~") {
				fenceChar = ch;
				fenceLen = tok.length;
				lines.push({ line, lineFrom, lineTo, kind: "fence" });
				continue;
			}
		}
		const kind = PARA_BREAK_RE.test(line) ? "break" : ATX_HEADING_RE.test(line) ? "single" : "text";
		lines.push({ line, lineFrom, lineTo, kind });
	}

	const scanParagraph = (startIdx: number, endIdx: number): void => {
		let hasCandidate = false;
		for (let i = startIdx; i <= endIdx; i += 1) {
			if (lines[i]?.line.includes("![[")) {
				hasCandidate = true;
				break;
			}
		}
		if (!hasCandidate) return;

		const paraEnd = lines[endIdx]?.lineTo ?? 0;
		const failedTicks = new Set<number>();
		let curIdx = startIdx;
		let pos = lines[startIdx]?.lineFrom ?? 0;

		const countTicks = (at: number, limit: number): number => {
			let n = 0;
			while (at + n < limit && docText[at + n] === "`") n += 1;
			return n;
		};

		while (pos < paraEnd && curIdx <= endIdx) {
			const cur = lines[curIdx];
			if (!cur) break;
			if (pos >= cur.lineTo) {
				if (++curIdx > endIdx || !lines[curIdx]) break;
				pos = lines[curIdx]!.lineFrom;
				continue;
			}
			if (pos < cur.lineFrom) pos = cur.lineFrom;

			if (docText[pos] === "\\" && pos + 1 < cur.lineTo && docText[pos + 1] === "`") {
				pos += 2;
				continue;
			}

			if (docText[pos] === "`") {
				const ticks = countTicks(pos, cur.lineTo);
				if (!failedTicks.has(ticks)) {
					let sIdx = curIdx;
					let sPos = pos + ticks;
					let closeEnd = -1;
					let closeIdx = curIdx;
					while (sPos < paraEnd && sIdx <= endIdx) {
						const sl = lines[sIdx];
						if (!sl) break;
						if (sPos >= sl.lineTo) {
							if (++sIdx > endIdx || !lines[sIdx]) break;
							sPos = lines[sIdx]!.lineFrom;
							continue;
						}
						if (docText[sPos] === "`") {
							const run = countTicks(sPos, sl.lineTo);
							if (run === ticks) {
								closeEnd = sPos + run;
								closeIdx = sIdx;
								break;
							}
							sPos += run;
							continue;
						}
						sPos += 1;
					}
					if (closeEnd >= 0) {
						pos = closeEnd;
						curIdx = closeIdx;
						continue;
					}
					failedTicks.add(ticks);
				}
				pos += ticks;
				continue;
			}

			if (docText[pos] === "!" && pos + 2 < cur.lineTo && docText[pos + 1] === "[" && docText[pos + 2] === "[") {
				const close = docText.indexOf("]]", pos + 3);
				if (close > pos + 3 && close + 2 <= cur.lineTo) {
					const inner = docText.slice(pos + 3, close);
					if (!inner.includes("[") && !inner.includes("]")) {
						const parsed = parseOfficeEmbedLink(inner);
						if (parsed.linkpath) {
							const before = cur.line.slice(0, pos - cur.lineFrom).trim();
							const after = cur.line.slice(close + 2 - cur.lineFrom).trim();
							spans.push({
								from: pos,
								to: close + 2,
								lineFrom: cur.lineFrom,
								lineTo: cur.lineTo,
								isStandaloneLine: !before && !after,
								parsed,
							});
						}
					}
					pos = close + 2;
					continue;
				}
			}
			pos += 1;
		}
	};

	for (let i = 0; i < lines.length; i += 1) {
		const info = lines[i];
		if (!info || info.kind === "fence" || info.kind === "break") continue;
		if (info.kind === "single") {
			scanParagraph(i, i);
			continue;
		}
		const start = i;
		while (i + 1 < lines.length && lines[i + 1]?.kind === "text") i += 1;
		scanParagraph(start, i);
	}
	return spans;
}
