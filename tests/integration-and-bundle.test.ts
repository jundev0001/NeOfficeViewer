import { AdapterRegistry } from "../src/registry/adapter-registry";
import { execFile } from "node:child_process";
import { existsSync, readFileSync } from "node:fs";
import { resolve } from "node:path";
import { promisify } from "node:util";

const execFileAsync = promisify(execFile);
import { EditorState } from "@codemirror/state";
import { Decoration, EditorView, WidgetType } from "@codemirror/view";
import * as XLSX from "@e965/xlsx";
import { zipSync } from "fflate";
import {
	editorInfoField,
	editorLivePreviewField,
	MarkdownRenderChild,
	Menu,
	TFile,
	TFolder,
	type App,
	type Command,
	type MarkdownFileInfo,
	type MarkdownPostProcessorContext,
	type WorkspaceLeaf,
} from "obsidian";
import UTIF from "utif2";
import { afterEach, beforeAll, describe, expect, it, vi } from "vitest";
import {
	countLatexEquations,
	createOrOpenCompanionNote,
	exportDocumentToMarkdownClipboard,
	formatCitedQuoteCallout,
	formatCompanionNoteMarkdown,
} from "../src/companion/companion-note";
import {
	ALL_SUPPORTED_EXTENSIONS,
	CorruptedDocumentError,
	PasswordRequiredError,
	type FormatRendererAdapter,
	type FormatRenderSession,
} from "../src/contracts/types";
import {
	createLivePreviewEmbedExtension,
	createOfficeEmbedPostProcessor,
	extractOfficeHoverTarget,
	findOfficeEmbedSpansInMarkdown,
	OfficeLinkHoverPreviewController,
} from "../src/embeds";
import { ensureRhwpInitialized, setRhwpWasmBytesForTest } from "../src/formats/hwp";
import { t } from "../src/i18n";
import NeOfficeViewerPlugin, { NeOfficeFileView } from "../src/main";
import { VaultOfficeIndexer, VaultSearchModal } from "../src/search";
import { DEFAULT_SETTINGS } from "../src/settings";
import { NeOfficeCacheStore } from "../src/storage/indexeddb-cache";
import * as passwordModal from "../src/ui/password-modal";
import { ViewerShortcutsModal } from "../src/ui/shortcuts-modal";
import { ViewerToolbar, type ViewerToolbarCallbacks, type ViewerToolbarState } from "../src/ui/toolbar";
import { __setMockLanguage } from "./mocks/obsidian";

const utf8Encoder = new TextEncoder();

function toExactArrayBuffer(bytes: Uint8Array): ArrayBuffer {
	const copy = new ArrayBuffer(bytes.byteLength);
	new Uint8Array(copy).set(bytes);
	return copy;
}

/**
 * Adds Obsidian's HTMLElement helper methods onto an element tree for NeOfficeFileView tests.
 */
function enhanceObsidianElement<T extends HTMLElement>(el: T): T {
	const patch = (node: HTMLElement): HTMLElement => {
		const record = node as unknown as Record<string, unknown>;
		if (typeof record.empty !== "function") {
			record.empty = () => {
				node.replaceChildren();
			};
		}
		if (typeof record.addClass !== "function") {
			record.addClass = (...classes: string[]) => {
				for (const cls of classes) {
					for (const part of cls.split(/\s+/).filter(Boolean)) {
						node.classList.add(part);
					}
				}
			};
		}
		if (typeof record.removeClass !== "function") {
			record.removeClass = (...classes: string[]) => {
				for (const cls of classes) {
					for (const part of cls.split(/\s+/).filter(Boolean)) {
						node.classList.remove(part);
					}
				}
			};
		}
		if (typeof record.toggleClass !== "function") {
			record.toggleClass = (cls: string, force: boolean) => {
				node.classList.toggle(cls, force);
			};
		}
		if (typeof record.setText !== "function") {
			record.setText = (text: string) => {
				node.textContent = text;
			};
		}
		if (typeof record.setCssProps !== "function") {
			record.setCssProps = (props: Record<string, string>) => {
				for (const [k, v] of Object.entries(props)) {
					node.style.setProperty(k, v);
				}
			};
		}
		if (typeof record.createEl !== "function") {
			record.createEl = (
				tag: string,
				options?: { cls?: string; text?: string; attr?: Record<string, string> }
			) => {
				const child = patch(node.ownerDocument.createElement(tag));
				if (options?.cls) {
					for (const part of options.cls.split(/\s+/).filter(Boolean)) {
						child.classList.add(part);
					}
				}
				if (options?.text !== undefined) {
					child.textContent = options.text;
				}
				if (options?.attr) {
					for (const [attrName, attrValue] of Object.entries(options.attr)) {
						child.setAttribute(attrName, attrValue);
					}
				}
				node.appendChild(child);
				return child;
			};
		}
		if (typeof record.createDiv !== "function") {
			record.createDiv = (options?: { cls?: string; text?: string; attr?: Record<string, string> }) =>
				(record.createEl as (t: string, o?: unknown) => HTMLElement)("div", options);
		}
		if (typeof record.createSpan !== "function") {
			record.createSpan = (options?: { cls?: string; text?: string; attr?: Record<string, string> }) =>
				(record.createEl as (t: string, o?: unknown) => HTMLElement)("span", options);
		}
		return node;
	};
	return patch(el) as T;
}

function buildSyntheticDocx(): Uint8Array {
	const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>`;

	const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

	const docRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`;

	const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:pPr><w:outlineLvl w:val="0"/></w:pPr>
  </w:style>
</w:styles>`;

	const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document
  xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
  <w:body>
    <w:p>
      <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
      <w:r><w:t>Overview</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t>Quarterly quantum roadmap summary with energy relation: </w:t></w:r>
      <m:oMath>
        <m:r><m:t>E=mc</m:t></m:r>
        <m:sSup>
          <m:e><m:r><m:t>c</m:t></m:r></m:e>
          <m:sup><m:r><m:t>2</m:t></m:r></m:sup>
        </m:sSup>
      </m:oMath>
    </w:p>
    <w:p>
      <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
      <w:r><w:t>Details</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t>Detailed implementation metrics and architecture targets.</w:t></w:r>
    </w:p>
    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
  </w:body>
</w:document>`;

	return zipSync(
		{
			"[Content_Types].xml": utf8Encoder.encode(contentTypes),
			"_rels/.rels": utf8Encoder.encode(rootRels),
			"word/_rels/document.xml.rels": utf8Encoder.encode(docRels),
			"word/styles.xml": utf8Encoder.encode(stylesXml),
			"word/document.xml": utf8Encoder.encode(documentXml),
		},
		{ level: 1 }
	);
}

function buildSyntheticPptx(slides: ReadonlyArray<{ title: string; body: string }>): Uint8Array {
	const slideOverrides = slides
		.map(
			(_s, idx) =>
				`<Override PartName="/ppt/slides/slide${idx + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`
		)
		.join("\n  ");

	const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  ${slideOverrides}
</Types>`;

	const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`;

	const sldIdLst = slides
		.map((_s, idx) => `<p:sldId id="${256 + idx}" r:id="rIdSlide${idx + 1}"/>`)
		.join("");

	const presentationXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldIdLst>${sldIdLst}</p:sldIdLst>
  <p:sldSz cx="9144000" cy="5143500" type="screen16x9"/>
</p:presentation>`;

	const presRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${slides
		.map(
			(_s, idx) =>
				`<Relationship Id="rIdSlide${idx + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${idx + 1}.xml"/>`
		)
		.join("\n  ")}
</Relationships>`;

	const files: Record<string, Uint8Array> = {
		"[Content_Types].xml": utf8Encoder.encode(contentTypes),
		"_rels/.rels": utf8Encoder.encode(rootRels),
		"ppt/presentation.xml": utf8Encoder.encode(presentationXml),
		"ppt/_rels/presentation.xml.rels": utf8Encoder.encode(presRels),
	};

	slides.forEach((slide, idx) => {
		const slideXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="457200" y="274638"/><a:ext cx="8229600" cy="914400"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${slide.title}</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Body"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="457200" y="1371600"/><a:ext cx="8229600" cy="2743200"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${slide.body}</a:t></a:r></a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>`;
		files[`ppt/slides/slide${idx + 1}.xml`] = utf8Encoder.encode(slideXml);
	});

	return zipSync(files, { level: 1 });
}

function buildSyntheticXlsx(): Uint8Array {
	const wb = XLSX.utils.book_new();
	const ws1 = XLSX.utils.aoa_to_sheet([
		["Region", "Revenue", "Growth"],
		["Seoul", 4200, "18%"],
		["Busan", 2850, "12%"],
	]);
	XLSX.utils.book_append_sheet(wb, ws1, "Sheet1");
	const raw = XLSX.write(wb, { bookType: "xlsx", type: "array" }) as ArrayBuffer;
	return new Uint8Array(raw);
}

function buildMultiPageTiff(pageCount: number): Uint8Array {
	const width = 4;
	const height = 4;
	const byteCount = width * height * 4;
	const pixelBase = 2048;
	const ifds: Record<string, unknown>[] = [];
	const chunks: Uint8Array[] = [];
	let offset = pixelBase;

	for (let p = 0; p < pageCount; p += 1) {
		const rgba = new Uint8Array(byteCount);
		for (let i = 0; i < width * height; i += 1) {
			rgba[i * 4] = p === 0 ? 40 : 200;
			rgba[i * 4 + 1] = 120;
			rgba[i * 4 + 2] = 220;
			rgba[i * 4 + 3] = 255;
		}
		ifds.push({
			t256: [width],
			t257: [height],
			t258: [8, 8, 8, 8],
			t259: [1],
			t262: [2],
			t273: [offset],
			t277: [4],
			t278: [height],
			t279: [byteCount],
			t282: [[150, 1]],
			t283: [[150, 1]],
			t284: [1],
			t296: [2],
			t338: [1],
		});
		chunks.push(rgba);
		offset += byteCount;
	}

	const header = new Uint8Array(UTIF.encode(ifds));
	const out = new Uint8Array(offset);
	out.set(header, 0);
	let writePos = pixelBase;
	for (const chunk of chunks) {
		out.set(chunk, writePos);
		writePos += chunk.byteLength;
	}
	return out;
}

async function buildSyntheticHwpxFixtures(): Promise<{
	hwpxBytes: Uint8Array;
	encryptedHwpxBytes: Uint8Array;
}> {
	const rhwp = await ensureRhwpInitialized();
	const doc = rhwp.HwpDocument.createEmpty();
	try {
		doc.createBlankDocument();
		doc.insertText(0, 0, 0, "네오피스뷰어 한글 색인 검증 문서");
		doc.insertParagraph(0, 1);
		doc.insertText(0, 1, 0, "오프라인 웹어셈블리 통합 테스트 본문입니다.");
		return {
			hwpxBytes: doc.exportHwpx(),
			encryptedHwpxBytes: doc.exportHwpxWithPassword("secret-123"),
		};
	} finally {
		doc.free();
	}
}

function createMockTFile(path: string, mtime = 1000, size = 0): TFile {
	const normalized = path.replace(/\\/g, "/").replace(/^\/+/, "").replace(/\/+$/, "");
	const slashIdx = normalized.lastIndexOf("/");
	const name = slashIdx >= 0 ? normalized.slice(slashIdx + 1) : normalized;
	const dotIdx = name.lastIndexOf(".");
	const basename = dotIdx > 0 ? name.slice(0, dotIdx) : name;
	const extension = dotIdx > 0 ? name.slice(dotIdx + 1) : "";
	const parentPath = slashIdx > 0 ? normalized.slice(0, slashIdx) : "";
	const parent = Object.assign(new TFolder(), {
		path: parentPath,
		name: parentPath.split("/").pop() ?? "",
		parent: null,
		children: [],
	});

	return Object.assign(new TFile(), {
		path: normalized,
		name,
		basename,
		extension,
		parent,
		stat: { ctime: mtime, mtime, size },
	});
}

interface MockVaultHarness {
	app: App;
	files: Map<string, { file: TFile; binary?: ArrayBuffer; text?: string }>;
	folders: Set<string>;
	openLinkTextMock: ReturnType<typeof vi.fn>;
	openFileMock: ReturnType<typeof vi.fn>;
	getLeafMock: ReturnType<typeof vi.fn>;
	createMock: ReturnType<typeof vi.fn>;
	appendMock: ReturnType<typeof vi.fn>;
	readBinaryMock: ReturnType<typeof vi.fn>;
	fileMenuListeners: Array<(menu: Menu, file: TFile) => void>;
	addBinaryFile: (path: string, bytes: Uint8Array, mtime?: number) => TFile;
	addTextFile: (path: string, content: string, mtime?: number) => TFile;
}

function createMockVaultHarness(): MockVaultHarness {
	const files = new Map<string, { file: TFile; binary?: ArrayBuffer; text?: string }>();
	const folders = new Set<string>();
	const fileMenuListeners: Array<(menu: Menu, file: TFile) => void> = [];
	const openLinkTextMock = vi.fn().mockResolvedValue(undefined);
	const openFileMock = vi.fn().mockResolvedValue(undefined);
	const getLeafMock = vi.fn((_newLeaf?: boolean | string) => ({ openFile: openFileMock }));

	const readBinaryMock = vi.fn((file: TFile): Promise<ArrayBuffer> => {
		const entry = files.get(file.path);
		if (!entry?.binary) {
			return Promise.reject(new Error(`Binary not found: ${file.path}`));
		}
		return Promise.resolve(entry.binary);
	});

	const createMock = vi.fn((path: string, content: string): Promise<TFile> => {
		const created = createMockTFile(path, Date.now(), content.length);
		files.set(created.path, { file: created, text: content });
		return Promise.resolve(created);
	});

	const appendMock = vi.fn((file: TFile, data: string): Promise<void> => {
		const entry = files.get(file.path);
		if (!entry || entry.text === undefined) {
			return Promise.reject(new Error(`Text not found: ${file.path}`));
		}
		entry.text += data;
		return Promise.resolve();
	});

	const addBinaryFile = (path: string, bytes: Uint8Array, mtime = 1000): TFile => {
		const file = createMockTFile(path, mtime, bytes.byteLength);
		files.set(file.path, { file, binary: toExactArrayBuffer(bytes) });
		return file;
	};

	const addTextFile = (path: string, content: string, mtime = 1000): TFile => {
		const file = createMockTFile(path, mtime, content.length);
		files.set(file.path, { file, text: content });
		return file;
	};

	const app = {
		appId: "integration-test-vault",
		vault: {
			getName: () => "IntegrationTestVault",
			getFiles: () => Array.from(files.values()).map((entry) => entry.file),
			getAbstractFileByPath: (path: string) => {
				const foundFile = files.get(path)?.file;
				if (foundFile) {
					return foundFile;
				}
				if (folders.has(path)) {
					return { path };
				}
				return null;
			},
			createFolder: vi.fn((folderPath: string) => {
				folders.add(folderPath);
				return Promise.resolve();
			}),
			create: createMock,
			append: appendMock,
			read: vi.fn((file: TFile): Promise<string> => {
				const entry = files.get(file.path);
				if (entry?.text === undefined) {
					return Promise.reject(new Error(`Text not found: ${file.path}`));
				}
				return Promise.resolve(entry.text);
			}),
			cachedRead: vi.fn((file: TFile): Promise<string> => {
				const entry = files.get(file.path);
				if (entry?.text === undefined) {
					return Promise.reject(new Error(`Text not found: ${file.path}`));
				}
				return Promise.resolve(entry.text);
			}),
			readBinary: readBinaryMock,
			on: vi.fn(() => ({})),
		},
		metadataCache: {
			getFirstLinkpathDest: (linkpath: string, _sourcePath: string) => {
				const normalized = linkpath.replace(/\\/g, "/").replace(/^\/+/, "");
				const direct = files.get(normalized)?.file;
				if (direct) {
					return direct;
				}
				for (const entry of files.values()) {
					if (entry.file.name === normalized || entry.file.path.endsWith(`/${normalized}`)) {
						return entry.file;
					}
				}
				return null;
			},
		},
		workspace: {
			openLinkText: openLinkTextMock,
			getLeaf: getLeafMock,
			getActiveViewOfType: vi.fn(() => null),
			getActiveFile: vi.fn(() => null),
			onLayoutReady: vi.fn((_cb: () => void) => {
				// Controlled explicitly in tests to avoid background races.
			}),
			on: vi.fn((name: string, cb: (menu: Menu, file: TFile) => void) => {
				if (name === "file-menu") {
					fileMenuListeners.push(cb);
				}
				return {};
			}),
		},
	} as unknown as App;

	return {
		app,
		files,
		folders,
		openLinkTextMock,
		openFileMock,
		getLeafMock,
		createMock,
		appendMock,
		readBinaryMock,
		fileMenuListeners,
		addBinaryFile,
		addTextFile,
	};
}

class ControllableIntersectionObserver implements IntersectionObserver {
	static instances: ControllableIntersectionObserver[] = [];

	readonly root: Element | Document | null = null;
	readonly rootMargin = "250px 0px";
	readonly thresholds: ReadonlyArray<number> = [0.01];
	readonly observed = new Set<Element>();
	private readonly callback: IntersectionObserverCallback;

	constructor(callback: IntersectionObserverCallback) {
		this.callback = callback;
		ControllableIntersectionObserver.instances.push(this);
	}

	observe(target: Element): void {
		this.observed.add(target);
	}

	unobserve(target: Element): void {
		this.observed.delete(target);
	}

	disconnect(): void {
		this.observed.clear();
	}

	takeRecords(): IntersectionObserverEntry[] {
		return [];
	}

	triggerAllIntersecting(): void {
		const entries = Array.from(this.observed).map(
			(target) =>
				({
					target,
					isIntersecting: true,
					intersectionRatio: 1,
				}) as IntersectionObserverEntry
		);
		if (entries.length > 0) {
			this.callback(entries, this);
		}
	}
}

describe("Review regressions", () => {
	it.each(["null", "throw", "read"])("removes stale index content after %s failure", async (failure) => {
		const harness = createMockVaultHarness();
		const file = harness.addBinaryFile("report.docx", new Uint8Array([1]));
		const cache = new NeOfficeCacheStore({ vaultId: `stale-${failure}`, forceMemory: true });
		const registry = new AdapterRegistry();
		const extractIndexData = vi.fn().mockResolvedValue({
			path: file.path, mtime: file.stat.mtime, size: file.stat.size,
			family: "word", title: "Old content", sections: [],
		});
		registry.registerFormatAdapter({
			id: "test", family: "word", extensions: ["docx"],
			render: () => Promise.reject(new Error("unused")), extractIndexData,
		});
		const indexer = new VaultOfficeIndexer({ app: harness.app, cache, registry, settings: DEFAULT_SETTINGS });
		await indexer.syncVaultIndex({ yieldBetweenFiles: false });
		expect(await cache.listIndexRecords()).toHaveLength(1);
		file.stat.mtime += 1;
		if (failure === "null") extractIndexData.mockResolvedValue(null);
		else if (failure === "throw") extractIndexData.mockRejectedValue(new PasswordRequiredError("docx"));
		else harness.readBinaryMock.mockRejectedValue(new Error("unreadable"));
		const summary = await indexer.syncVaultIndex({ yieldBetweenFiles: false });
		expect(summary.skippedFailedCount).toBe(1);
		expect(summary.removedCount).toBe(1);
		expect(await cache.listIndexRecords()).toEqual([]);
		await indexer.syncVaultIndex({ yieldBetweenFiles: false });
		expect(await cache.listIndexRecords()).toEqual([]);
		// Even a forced attempt at an unchanged cached record must remove it on failure.
		await cache.putIndexRecord({ path: file.path, mtime: file.stat.mtime, size: file.stat.size,
			family: "word", title: "Old content", sections: [] });
		await indexer.syncVaultIndex({ forceReindex: true, yieldBetweenFiles: false });
		expect(await cache.listIndexRecords()).toEqual([]);
		indexer.dispose();
		cache.close();
	});

	it("keeps companions separate across folders, formats and unrelated notes", async () => {
		const harness = createMockVaultHarness();
		const unrelated = harness.addTextFile("Companions/report.md", "Personal notes");
		const host = { app: harness.app, registry: new AdapterRegistry(),
			settings: { ...DEFAULT_SETTINGS, companionNoteFolder: "Companions" } };
		const toMarkdown = vi.fn().mockResolvedValue("Extracted text");
		const activeSession = { getOutline: () => [], toMarkdown } as unknown as FormatRenderSession;
		const sources = ["Clients/A/report.docx", "Clients/B/report.docx", "Clients/B/report.xlsx"];
		for (const [idx, source] of sources.entries()) {
			const file = harness.addBinaryFile(source, new Uint8Array([1]));
			const created = await createOrOpenCompanionNote(host, file, { activeSession });
			expect(created?.status).toBe("created");
			expect(created?.path).toBe(`Companions/report (${idx + 1}).md`);
			const entry = harness.files.get(created!.path)!;
			entry.text += "\nUser edits";
			toMarkdown.mockClear();
			const opened = await createOrOpenCompanionNote(host, file, { activeSession });
			expect(opened?.status).toBe("opened");
			expect(opened?.path).toBe(created?.path);
			expect(toMarkdown).not.toHaveBeenCalled();
			expect(entry.text).toContain("User edits");
		}
		expect(harness.files.get(unrelated.path)?.text).toBe("Personal notes");
		expect(harness.createMock).toHaveBeenCalledTimes(3);
	});

	it.each(["`", "``"])("ignores multiline %s code spans and resumes after their end", (ticks) => {
		const markdown = [
			`Before ${ticks}literal`, "![[hidden.docx]]", "a ``` longer run",
			`end${ticks} ![[visible.docx]]`, "![[after.docx]]",
		].join("\n");
		const spans = findOfficeEmbedSpansInMarkdown(markdown);
		expect(spans.map((span) => span.parsed.linkpath)).toEqual(["visible.docx", "after.docx"]);
		expect(spans[0]?.from).toBe(markdown.indexOf("![[visible.docx]]"));
		expect(findOfficeEmbedSpansInMarkdown("Unmatched `\n![[visible.docx]]")).toHaveLength(1);
	});
});

describe("End-to-End Integration, Obsidian Knowledge Workflow & Bundle Compliance", () => {
	let docxBytes: Uint8Array;
	let pptxBytes: Uint8Array;
	let xlsxBytes: Uint8Array;
	let tiffBytes: Uint8Array;
	let hwpxBytes: Uint8Array;
	let encryptedHwpxBytes: Uint8Array;

	beforeAll(async () => {
		const wasmPath = resolve("node_modules/@rhwp/core/rhwp_bg.wasm");
		setRhwpWasmBytesForTest(new Uint8Array(readFileSync(wasmPath)));

		docxBytes = buildSyntheticDocx();
		pptxBytes = buildSyntheticPptx([
			{ title: "Agenda Overview", body: "Kickoff slide body content" },
			{ title: "Architecture Deep Dive", body: "Quantum pipeline telemetry benchmarks" },
			{ title: "Release Checklist", body: "Final rollout milestones and readiness" },
		]);
		xlsxBytes = buildSyntheticXlsx();
		tiffBytes = buildMultiPageTiff(2);
		const hangulFixtures = await buildSyntheticHwpxFixtures();
		hwpxBytes = hangulFixtures.hwpxBytes;
		encryptedHwpxBytes = hangulFixtures.encryptedHwpxBytes;
	});

	afterEach(() => {
		ControllableIntersectionObserver.instances = [];
		vi.restoreAllMocks();
		vi.unstubAllGlobals();
	});

	it("1. wires all 5 adapters & 22 extensions, survives csv/tif plugin conflicts, handles password retry without double prompts, and deep-links #slide=2 via setEphemeralState", async () => {
		const harness = createMockVaultHarness();
		const pptFile = harness.addBinaryFile("decks/deck.pptx", pptxBytes, 100);

		const plugin = new NeOfficeViewerPlugin(harness.app, {
			id: "ne-office-viewer",
			name: "NeOfficeViewer",
			version: "0.1.0",
			minAppVersion: "1.5.0",
			author: "jundev0001",
			description: "Test",
		});

		const claimedByAnotherPlugin = new Set<string>(["csv", "tif"]);
		const registeredCalls: string[] = [];
		vi.spyOn(plugin, "registerExtensions").mockImplementation((exts: string[]) => {
			for (const ext of exts) {
				if (claimedByAnotherPlugin.has(ext)) {
					throw new Error(`Type ${ext} is already registered`);
				}
				registeredCalls.push(ext);
			}
		});

		await plugin.onload();

		// All 5 format adapters & all 22 extensions are registered in the adapter registry.
		expect(plugin.registry.getAllAdapters()).toHaveLength(5);
		for (const ext of ALL_SUPPORTED_EXTENSIONS) {
			expect(plugin.registry.hasAdapterForExtension(ext)).toBe(true);
		}
		// Conflicting csv & tif were cleanly skipped while all remaining 20 extensions registered!
		expect(plugin.skippedExtensions.has("csv")).toBe(true);
		expect(plugin.skippedExtensions.has("tif")).toBe(true);
		expect(plugin.registeredExtensions.size).toBe(24);
		expect(registeredCalls).toContain("tsv");
		expect(registeredCalls).toContain("tiff");
		expect(registeredCalls).toContain("docx");
		expect(registeredCalls).toContain("pptx");
		expect(registeredCalls).toContain("hwpx");

		// Test deep-link setEphemeralState({ subpath: "#slide=2" }) inside NeOfficeFileView.
		vi.stubGlobal("activeDocument", document);
		const view = new NeOfficeFileView({} as WorkspaceLeaf, plugin);
		const stageEl = enhanceObsidianElement(document.createElement("div"));
		document.body.appendChild(stageEl);
		Object.assign(view, {
			app: harness.app,
			stageEl,
			file: pptFile,
		});

		view.setEphemeralState({ subpath: "#slide=2" });
		await view.onLoadFile(pptFile);

		const slideCanvas = stageEl.querySelector<HTMLElement>("[data-active-slide]");
		expect(slideCanvas).not.toBeNull();
		expect(slideCanvas?.getAttribute("data-active-slide")).toBe("2");
		expect(slideCanvas?.textContent).toContain("Architecture Deep Dive");

		// Live deep-link navigation while already loaded jumps directly to slide 3.
		view.setEphemeralState({ subpath: "#slide=3" });
		expect(slideCanvas?.getAttribute("data-active-slide")).toBe("3");
		expect(slideCanvas?.textContent).toContain("Release Checklist");
		await view.onUnloadFile(pptFile);

		// Test password retry flow (adapter calls requestPassword -> cancel shows unlock UI with 1 prompt, no double prompt;
		// clicking retry -> wrong password -> retry prompt -> correct password -> renders cleanly!).
		let attempt = 0;
		const lockedAdapter: FormatRendererAdapter = {
			id: "locked-word-test",
			family: "word",
			extensions: ["docx"],
			render: async (ctx) => {
				attempt += 1;
				let pw = ctx.password;
				if (pw === undefined && ctx.requestPassword) {
					const prompted = await ctx.requestPassword("missing");
					if (prompted !== null) {
						pw = prompted;
					}
				}
				if (pw === undefined) {
					throw new PasswordRequiredError("docx", "missing");
				}
				if (pw !== "open-sesame") {
					throw new PasswordRequiredError("docx", "incorrect");
				}
				const okEl = ctx.containerEl.ownerDocument.createElement("div");
				okEl.className = "ne-unlocked-ok";
				okEl.textContent = "Unlocked content";
				ctx.containerEl.appendChild(okEl);
				const session: FormatRenderSession = {
					family: "word",
					getOutline: () => [],
					navigateTo: () => false,
					search: () => [],
					highlightMatch: () => {},
					clearSearch: () => {},
					toMarkdown: () => "Unlocked content",
					destroy: () => okEl.remove(),
				};
				return session;
			},
		};
		plugin.registerFormatAdapter(lockedAdapter);

		const lockedFile = harness.addBinaryFile("vault/secret.docx", new Uint8Array([1, 2, 3]), 200);
		Object.assign(view, { file: lockedFile });

		const promptSpy = vi
			.spyOn(passwordModal, "promptForDocumentPassword")
			.mockResolvedValueOnce(null) // Cancel on initial load
			.mockResolvedValueOnce("wrong-pw") // Wrong password after clicking Retry
			.mockResolvedValueOnce("open-sesame"); // Correct password on retry prompt

		await view.onLoadFile(lockedFile);
		expect(promptSpy).toHaveBeenCalledTimes(1); // Zero double prompt on cancel!
		const retryBtn = stageEl.querySelector<HTMLButtonElement>("button.mod-cta");
		expect(retryBtn).not.toBeNull();

		retryBtn?.click();
		await vi.waitFor(() => {
			expect(stageEl.querySelector(".ne-unlocked-ok")?.textContent).toBe("Unlocked content");
		});
		expect(promptSpy).toHaveBeenCalledTimes(3);
		expect(attempt).toBe(3);

		// Verify corrupted document error renders cleanly too.
		const brokenAdapter: FormatRendererAdapter = {
			id: "broken-word-test",
			family: "word",
			extensions: ["docx"],
			render: () => Promise.reject(new CorruptedDocumentError("Bad ZIP", "docx")),
		};
		plugin.registerFormatAdapter(brokenAdapter);
		await view.onLoadFile(lockedFile);
		expect(stageEl.textContent).toContain("Bad ZIP");

		stageEl.remove();
		plugin.onunload();
	});

	it("2. mounts lazy IntersectionObserver embeds in Reading View and cursor-aware inline widgets in CodeMirror 6 Live Preview", async () => {
		const harness = createMockVaultHarness();
		harness.addBinaryFile("decks/deck.pptx", pptxBytes, 100);
		harness.addBinaryFile("sheets/data.xlsx", xlsxBytes, 100);
		harness.addBinaryFile("docs/report.docx", docxBytes, 100);
		harness.addBinaryFile("scans/scan.tiff", tiffBytes, 100);
		harness.addBinaryFile("hangul/note.hwpx", hwpxBytes, 100);

		const plugin = new NeOfficeViewerPlugin(harness.app, {
			id: "ne-office-viewer",
			name: "NeOfficeViewer",
			version: "0.1.0",
			minAppVersion: "1.5.0",
			author: "jundev0001",
			description: "Test",
		});
		await plugin.onload();

		// Install controllable IntersectionObserver to verify lazy hydration.
		vi.stubGlobal("IntersectionObserver", ControllableIntersectionObserver);

		// --- A. Reading View Post-Processor ---
		const postProcessor = createOfficeEmbedPostProcessor(plugin);
		const readingRoot = document.createElement("div");
		const embedSpecs = [
			{ src: "deck.pptx#slide=2", expectedSubpath: "#slide=2", openTarget: "decks/deck.pptx#slide=2" },
			{ src: "data.xlsx#Sheet1!A1:B2", expectedSubpath: "#Sheet1!A1:B2", openTarget: "sheets/data.xlsx#Sheet1!A1:B2" },
			{ src: "report.docx#Overview", expectedSubpath: "#Overview", openTarget: "docs/report.docx#Overview" },
			{ src: "scan.tiff#page=1", expectedSubpath: "#page=1", openTarget: "scans/scan.tiff#page=1" },
			{ src: "note.hwpx#page=1", expectedSubpath: "#page=1", openTarget: "hangul/note.hwpx#page=1" },
		];

		for (const spec of embedSpecs) {
			const span = document.createElement("span");
			span.className = "internal-embed";
			span.setAttribute("src", spec.src);
			readingRoot.appendChild(span);
		}
		document.body.appendChild(readingRoot);

		const mountedChildren: MarkdownRenderChild[] = [];
		const ctx = {
			sourcePath: "notes/summary.md",
			addChild: (child: MarkdownRenderChild) => {
				mountedChildren.push(child);
				child.load();
			},
		} as unknown as MarkdownPostProcessorContext;

		const nativeTargets = readingRoot.querySelectorAll(".internal-embed");
		await postProcessor(readingRoot, ctx);
		// Simulate Obsidian completing its generic file previews after post-processing.
		for (const target of nativeTargets) target.replaceChildren(document.createTextNode("File icon"));
		await postProcessor(readingRoot, ctx);
		expect(mountedChildren).toHaveLength(5);

		// Before intersection, all embeds remain lazily pending with zero binary reads!
		expect(harness.readBinaryMock).toHaveBeenCalledTimes(0);
		const cards = Array.from(readingRoot.querySelectorAll<HTMLElement>(".ne-embed-card"));
		expect(cards).toHaveLength(5);
		expect(cards.every((c) => c.getAttribute("data-embed-state") === "pending")).toBe(true);

		// Trigger intersection -> all 5 hydrate cleanly!
		for (const obs of ControllableIntersectionObserver.instances) {
			obs.triggerAllIntersecting();
		}

		await vi.waitFor(() => {
			expect(cards.every((c) => c.getAttribute("data-embed-state") === "rendered")).toBe(true);
		});

		// Verify header badges, rendered format content, and "Open at location" action.
		expect(cards[0]?.querySelector(".ne-embed-subpath-badge")?.textContent).toBe("#slide=2");
		expect(cards[0]?.textContent).toContain("Architecture Deep Dive");

		expect(cards[1]?.querySelector(".ne-embed-subpath-badge")?.textContent).toBe("#Sheet1!A1:B2");
		expect(cards[1]?.querySelectorAll("tr")).toHaveLength(2);
		expect(cards[1]?.textContent).toContain("Seoul");
		expect(cards[1]?.textContent).not.toContain("Busan");

		expect(cards[2]?.querySelector(".ne-embed-subpath-badge")?.textContent).toBe("#Overview");
		expect(cards[2]?.textContent).toContain("Overview");
		expect(cards[2]?.textContent).not.toContain("Detailed implementation metrics");

		expect(cards[3]?.querySelector(".ne-embed-subpath-badge")?.textContent).toBe("#page=1");
		expect(cards[3]?.querySelector("img.ne-tiff-embed-image")).not.toBeNull();

		expect(cards[4]?.querySelector(".ne-embed-subpath-badge")?.textContent).toBe("#page=1");
		expect(cards[4]?.querySelector("svg.ne-hwp-page-svg")).not.toBeNull();

		// Click "Open at location" on slide 2 embed -> opens deck.pptx#slide=2!
		cards[0]?.querySelector<HTMLButtonElement>(".ne-embed-open-btn")?.click();
		expect(harness.openLinkTextMock).toHaveBeenCalledWith(
			"decks/deck.pptx#slide=2",
			"notes/summary.md",
			false
		);

		for (const child of mountedChildren) {
			child.unload();
		}
		readingRoot.remove();

		// --- B. CodeMirror 6 Live Preview Extension ---
		const markdownDoc = [
			"Note intro line",
			"",
			"![[deck.pptx#slide=2]]",
			"![[data.xlsx#Sheet1!A1:B2]]",
			"![[report.docx#Overview]]",
			"![[scan.tiff#page=1]]",
			"",
			"```markdown",
			"![[deck.pptx#slide=1]]",
			"```",
		].join("\n");

		// Parser strictly ignores embeds inside fenced code blocks and inline code.
		const parsedSpans = findOfficeEmbedSpansInMarkdown(
			`${markdownDoc}\nInline code \`![[deck.pptx#slide=3]]\` ignored.`
		);
		expect(parsedSpans).toHaveLength(4);

		ControllableIntersectionObserver.instances = [];
		const cmParent = document.createElement("div");
		document.body.appendChild(cmParent);
		const noteFile = createMockTFile("notes/live.md");
		const editorFileInfo = {
			app: harness.app,
			file: noteFile,
			hoverPopover: null,
		} as unknown as MarkdownFileInfo;

		// Obsidian also contributes a generic block widget for standalone files.
		class FileIcon extends WidgetType {
			toDOM(): HTMLElement {
				return document.createElement("span");
			}
		}
		const firstEmbed = parsedSpans[0]!;
		const nativeEmbed = Decoration.replace({ block: true, widget: new FileIcon() });
		const cmView = new EditorView({
			parent: cmParent,
			state: EditorState.create({
				doc: markdownDoc,
				selection: { anchor: 0 },
				extensions: [
					editorLivePreviewField.init(() => true),
					editorInfoField.init(() => editorFileInfo),
					EditorView.decorations.compute(["selection"], (state) =>
						state.selection.main.head < firstEmbed.from
							? Decoration.set([nativeEmbed.range(firstEmbed.from, firstEmbed.to)])
							: Decoration.none
					),
					createLivePreviewEmbedExtension(plugin),
				],
			}),
		});

		// Cursor at pos 0 -> all 4 non-code embeds render inline as Live Preview widget cards.
		const lpCards = cmView.dom.querySelectorAll<HTMLElement>(".ne-embed-card--live-preview");
		expect(lpCards).toHaveLength(4);

		for (const obs of ControllableIntersectionObserver.instances) {
			obs.triggerAllIntersecting();
		}
		await vi.waitFor(() => {
			const renderedCount = Array.from(
				cmView.dom.querySelectorAll<HTMLElement>(".ne-embed-card--live-preview")
			).filter((el) => el.getAttribute("data-embed-state") === "rendered").length;
			expect(renderedCount).toBe(4);
		});

		// Move cursor onto the `![[deck.pptx#slide=2]]` line -> reveals raw markdown while keeping the other 3 rendered!
		const slideEmbedPos = markdownDoc.indexOf("![[deck.pptx#slide=2]]") + 4;
		cmView.dispatch({ selection: { anchor: slideEmbedPos } });
		const afterMoveCards = cmView.dom.querySelectorAll<HTMLElement>(".ne-embed-card--live-preview");
		expect(afterMoveCards).toHaveLength(3);
		expect(cmView.dom.textContent).toContain("![[deck.pptx#slide=2]]");

		cmView.destroy();
		cmParent.remove();

		// Source mode (`editorLivePreviewField` = false) never injects inline embed widgets.
		const sourceState = EditorState.create({
			doc: markdownDoc,
			selection: { anchor: 0 },
			extensions: [
				editorLivePreviewField.init(() => false),
				editorInfoField.init(() => editorFileInfo),
				createLivePreviewEmbedExtension(plugin),
			],
		});
		const sourceParent = document.createElement("div");
		document.body.appendChild(sourceParent);
		const sourceView = new EditorView({ parent: sourceParent, state: sourceState });
		expect(sourceView.dom.querySelectorAll(".ne-embed-card--live-preview")).toHaveLength(0);
		sourceView.destroy();
		sourceParent.remove();

		plugin.onunload();
	});

	it("3. creates companion notes strictly opt-in (zero auto .md on open), writes frontmatter/outline/LaTeX, and opens existing notes without overwriting edits", async () => {
		const harness = createMockVaultHarness();
		const docxFile = harness.addBinaryFile("docs/report.docx", docxBytes, 500);
		const pptFile = harness.addBinaryFile("decks/deck.pptx", pptxBytes, 500);

		const clipboardWriteText = vi.fn().mockResolvedValue(undefined);
		Object.defineProperty(window.navigator, "clipboard", {
			value: { writeText: clipboardWriteText },
			configurable: true,
		});

		const plugin = new NeOfficeViewerPlugin(harness.app, {
			id: "ne-office-viewer",
			name: "NeOfficeViewer",
			version: "0.1.0",
			minAppVersion: "1.5.0",
			author: "jundev0001",
			description: "Test",
		});
		await plugin.onload();
		plugin.settings = {
			...DEFAULT_SETTINGS,
			companionNoteFolder: "Notes/Companions",
		};

		// Opening a document in NeOfficeFileView must NEVER auto-create any .md file!
		vi.stubGlobal("activeDocument", document);
		const view = new NeOfficeFileView({} as WorkspaceLeaf, plugin);
		const stageEl = enhanceObsidianElement(document.createElement("div"));
		document.body.appendChild(stageEl);
		Object.assign(view, { app: harness.app, stageEl, file: docxFile });

		await view.onLoadFile(docxFile);
		expect(harness.createMock).toHaveBeenCalledTimes(0);

		// Explicit user trigger creates companion note with YAML frontmatter, outline links & LaTeX.
		const createdRes = await createOrOpenCompanionNote(plugin, docxFile, {
			activeSession: view.getActiveSession(),
			extractedAtIso: "2026-12-21T03:00:00.000Z",
		});

		expect(createdRes?.status).toBe("created");
		expect(createdRes?.path).toBe("Notes/Companions/report.md");
		expect(harness.createMock).toHaveBeenCalledTimes(1);

		const writtenEntry = harness.files.get("Notes/Companions/report.md");
		const writtenText = writtenEntry?.text ?? "";
		expect(writtenText).toContain('source: "[[docs/report.docx]]"');
		expect(writtenText).toContain("format: docx");
		expect(writtenText).toContain("extracted: 2026-12-21T03:00:00.000Z");
		expect(writtenText).toContain("## Outline");
		expect(writtenText).toContain("[[docs/report.docx#");
		expect(writtenText).toContain("$E=mc");

		// Simulate user editing the companion note, then triggering again -> opens existing without overwriting!
		if (writtenEntry) {
			writtenEntry.text = `${writtenText}\n## My Personal Notes\nDo not overwrite this!\n`;
		}
		const secondRes = await createOrOpenCompanionNote(plugin, docxFile, {
			activeSession: view.getActiveSession(),
		});
		expect(secondRes?.status).toBe("opened");
		expect(harness.createMock).toHaveBeenCalledTimes(1);
		expect(harness.files.get("Notes/Companions/report.md")?.text).toContain(
			"Do not overwrite this!"
		);
		expect(harness.openFileMock).toHaveBeenCalledWith(secondRes?.file);

		// Verify File Explorer context menu registers both opt-in actions and Export to Markdown copies cleanly.
		const menu = new Menu();
		for (const listener of harness.fileMenuListeners) {
			listener(menu, pptFile);
		}
		const menuItems = (menu as unknown as { items: Array<{ title: string }> }).items;
		expect(menuItems.map((item) => item.title)).toEqual([
			"Create companion Markdown note",
			"Export to Markdown",
		]);

		const exportedMd = await exportDocumentToMarkdownClipboard(plugin, pptFile);
		expect(exportedMd).toContain("Architecture Deep Dive");
		expect(clipboardWriteText).toHaveBeenCalledWith(expect.stringContaining("Agenda Overview"));

		await view.onUnloadFile(docxFile);
		stageEl.remove();
		plugin.onunload();
	});

	it("4. indexes vault incrementally by mtime+size (0 re-parses on cache hit), skips encrypted files, and deep-links VaultSearchModal hits", async () => {
		const harness = createMockVaultHarness();
		harness.addBinaryFile("docs/report.docx", docxBytes, 1000);
		const pptFile = harness.addBinaryFile("decks/deck.pptx", pptxBytes, 1000);
		harness.addBinaryFile("sheets/data.xlsx", xlsxBytes, 1000);
		harness.addBinaryFile("hangul/note.hwpx", hwpxBytes, 1000);
		harness.addBinaryFile("scans/scan.tiff", tiffBytes, 1000);
		// Real password-encrypted HWPX file must be skipped cleanly without aborting indexing!
		harness.addBinaryFile("locked/secret.hwpx", encryptedHwpxBytes, 1000);

		const plugin = new NeOfficeViewerPlugin(harness.app, {
			id: "ne-office-viewer",
			name: "NeOfficeViewer",
			version: "0.1.0",
			minAppVersion: "1.5.0",
			author: "jundev0001",
			description: "Test",
		});
		await plugin.onload();

		// Use memory-backed IndexedDB store for deterministic test isolation.
		const cache = new NeOfficeCacheStore({ vaultId: "search-int-test", forceMemory: true });
		const indexer = new VaultOfficeIndexer({
			app: harness.app,
			registry: plugin.registry,
			cache,
			settings: DEFAULT_SETTINGS,
		});

		// Pass 1: indexes all 5 readable files and cleanly skips the broken/locked file; writes ZERO files in vault.
		const pass1 = await indexer.syncVaultIndex({ yieldBetweenFiles: false });
		expect(pass1.totalFiles).toBe(6);
		expect(pass1.indexedCount).toBe(5);
		expect(pass1.skippedFailedCount).toBe(1);
		expect(harness.createMock).toHaveBeenCalledTimes(0);

		// Pass 2: unchanged mtime + size -> 100% cache hit, ZERO readBinary calls!
		harness.readBinaryMock.mockClear();
		const pass2 = await indexer.syncVaultIndex({ yieldBetweenFiles: false });
		expect(pass2.indexedCount).toBe(0);
		expect(pass2.skippedCachedCount).toBe(6);
		expect(harness.readBinaryMock).toHaveBeenCalledTimes(0);

		// Pass 3: update mtime on deck.pptx only -> re-parses ONLY deck.pptx!
		pptFile.stat.mtime = 2000;
		const pass3 = await indexer.syncVaultIndex({ yieldBetweenFiles: false });
		expect(pass3.indexedCount).toBe(1);
		expect(harness.readBinaryMock).toHaveBeenCalledTimes(1);
		expect(harness.readBinaryMock).toHaveBeenCalledWith(pptFile);

		// Open VaultSearchModal, run English & Korean queries, verify badges & deep-link jump!
		const modal = new VaultSearchModal(harness.app, cache, indexer, {
			debounceMs: 0,
			autoSyncOnOpen: false,
		});
		modal.open();

		const inputEl = modal.contentEl.querySelector<HTMLInputElement>(".ne-vault-search-input");
		expect(inputEl).not.toBeNull();

		// Query matching Slide 2 of deck.pptx
		await modal.executeQuery("telemetry benchmarks");
		const items = modal.contentEl.querySelectorAll<HTMLButtonElement>(".ne-vault-search-item");
		expect(items).toHaveLength(1);
		expect(items[0]?.querySelector(".ne-vault-search-format-badge")?.textContent).toBe("PPTX");
		expect(items[0]?.querySelector(".ne-vault-search-location-badge")?.textContent).toBe("Slide 2");
		expect(items[0]?.querySelector("mark.ne-vault-search-highlight")?.textContent?.toLowerCase()).toBe(
			"telemetry"
		);

		// Query matching Korean HWPX document
		await modal.executeQuery("웹어셈블리");
		const koItems = modal.contentEl.querySelectorAll<HTMLButtonElement>(".ne-vault-search-item");
		expect(koItems).toHaveLength(1);
		expect(koItems[0]?.querySelector(".ne-vault-search-format-badge")?.textContent).toBe("HWPX");
		expect(koItems[0]?.querySelector(".ne-vault-search-location-badge")?.textContent).toBe("Page 1");

		// Press Enter on PPTX query result -> opens decks/deck.pptx#slide=2 directly!
		await modal.executeQuery("telemetry benchmarks");
		inputEl?.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
		await vi.waitFor(() => {
			expect(harness.openLinkTextMock).toHaveBeenCalledWith("decks/deck.pptx#slide=2", "", false);
		});

		indexer.dispose();
		cache.close();
		plugin.onunload();
	});

	it("5. passes Obsidian manifest, versions.json, and production main.js bundle hygiene audit", async () => {
		const manifest = JSON.parse(readFileSync(resolve("manifest.json"), "utf8")) as {
			id: string;
			name: string;
			version: string;
			minAppVersion: string;
			isDesktopOnly: boolean;
		};
		const versions = JSON.parse(readFileSync(resolve("versions.json"), "utf8")) as Record<
			string,
			string
		>;
		const pkg = JSON.parse(readFileSync(resolve("package.json"), "utf8")) as {
			version: string;
		};

		expect(manifest.id).toBe("ne-office-viewer");
		expect(manifest.isDesktopOnly).toBe(false);
		expect(manifest.version).toMatch(/^\d+\.\d+\.\d+$/);
		expect(manifest.version).toBe(pkg.version);
		expect(versions[manifest.version]).toBe(manifest.minAppVersion);

		// Build fresh production bundle asynchronously so Vitest worker RPC heartbeats stay responsive.
		await execFileAsync(process.execPath, [resolve("esbuild.config.mjs"), "production"], {
			cwd: resolve("."),
		});

		const mainJsPath = resolve("main.js");
		const stylesCssPath = resolve("styles.css");
		expect(existsSync(mainJsPath)).toBe(true);
		expect(existsSync(stylesCssPath)).toBe(true);

		const bundle = readFileSync(mainJsPath, "utf8");
		expect(bundle.length).toBeGreaterThan(1000);
		// Brotli q11 + Base91 WASM diet keeps main.js well below the previous ~16.8 MB gzip bundle.
		expect(bundle.length).toBeLessThan(13_500_000);

		// Inspect every CommonJS require(...) specifier in main.js.
		const allowedExternals = new Set(["obsidian", "@codemirror/state", "@codemirror/view"]);
		const requiredModules = Array.from(
			bundle.matchAll(/(?:module\.)?require\s*\(\s*["']([^"']+)["']\s*\)/g),
			(match) => match[1] ?? ""
		);
		expect(requiredModules.length).toBeGreaterThan(0);
		for (const modName of requiredModules) {
			expect(allowedExternals.has(modName)).toBe(true);
		}

		// Explicitly guard against forbidden Node / Electron runtime calls, dynamic execution, and network/bundle regressions.
		expect(bundle).not.toMatch(/module\.require\s*\(\s*["']electron["']\s*\)/);
		expect(bundle).not.toMatch(/\brequire\s*\(\s*["']electron["']\s*\)/);
		expect(bundle).not.toMatch(/\brequire\s*\(\s*["'](?:node:)?(?:fs|child_process|path|os|crypto|net|http|https)["']\s*\)/);
		expect(bundle).not.toMatch(/<script[^>]+src\s*=\s*["']https?:\/\//i);
		expect(bundle).not.toMatch(/createElement\s*\(\s*["']script["']\s*\)/);
		expect(bundle).not.toMatch(/\bnew\s+Function\s*\(/);
		expect(bundle).not.toMatch(/(?:^|[^\w$.])eval\s*\(/);
		expect(bundle).not.toMatch(/\bfetch\s*\(/);
		expect(bundle).not.toMatch(/\bXMLHttpRequest\b/);
		expect(bundle).not.toMatch(/rhwp_bg\.wasm/);
		expect(bundle).not.toMatch(/\bimportScripts\s*\(\s*["']https?:\/\//i);

		const stylesCss = readFileSync(stylesCssPath, "utf8");
		expect(stylesCss).toContain(".ne-embed-card");
		expect(stylesCss).toContain(".ne-vault-search-modal");
		expect(stylesCss).toContain(".ne-hwp-root");
		expect(stylesCss).toContain(".ne-excel-root");
		expect(stylesCss).toContain("@media print");

		// Obsidian Scorecard CSS compatibility guards (0 warnings on community.obsidian.md).
		expect(stylesCss).not.toMatch(/!important/i);
		expect(stylesCss).not.toMatch(/:has\s*\(/i);
		expect(stylesCss).not.toMatch(/text-decoration-line\s*:/i);
		expect(stylesCss).not.toMatch(/text-decoration\s*:[^;]*(?:\bunderline\b[^;]*\bline-through\b|\bline-through\b[^;]*\bunderline\b)/i);
		expect(stylesCss).not.toMatch(/\bmjx-container\b/i);

		// Repository health hygiene: contributor guide exists.
		expect(existsSync(resolve("CONTRIBUTING.md"))).toBe(true);
	}, 180_000);

	it("6. removes stale search records on failed re-extraction, disambiguates colliding companion notes by frontmatter source, and ignores multiline inline code spans", async () => {
		// --- A. Stale search_index record deletion when a changed file fails re-extraction ---
		const searchHarness = createMockVaultHarness();
		const mutableHwpxFile = searchHarness.addBinaryFile("hangul/mutable.hwpx", hwpxBytes, 1000);
		const mutableDocxFile = searchHarness.addBinaryFile("docs/mutable.docx", docxBytes, 1000);

		const searchPlugin = new NeOfficeViewerPlugin(searchHarness.app, {
			id: "ne-office-viewer",
			name: "NeOfficeViewer",
			version: "0.1.0",
			minAppVersion: "1.5.0",
			author: "jundev0001",
			description: "Test",
		});
		await searchPlugin.onload();

		const cache = new NeOfficeCacheStore({ vaultId: "stale-purge-test", forceMemory: true });
		const indexer = new VaultOfficeIndexer({
			app: searchHarness.app,
			registry: searchPlugin.registry,
			cache,
			settings: DEFAULT_SETTINGS,
		});

		await indexer.syncVaultIndex({ yieldBetweenFiles: false });
		expect(await cache.querySearchIndex("웹어셈블리")).toHaveLength(1);
		expect(await cache.querySearchIndex("quantum roadmap")).toHaveLength(1);

		// Replace hangul/mutable.hwpx with a password-protected version (extractIndexData -> null).
		searchHarness.files.set(mutableHwpxFile.path, {
			file: mutableHwpxFile,
			binary: toExactArrayBuffer(encryptedHwpxBytes),
		});
		mutableHwpxFile.stat.mtime = 2000;
		mutableHwpxFile.stat.size = encryptedHwpxBytes.byteLength;

		// Replace word adapter extractIndexData with a throwing implementation for docs/mutable.docx.
		const wordAdapter = searchPlugin.registry.getAdapterForExtension("docx");
		expect(wordAdapter).toBeDefined();
		if (wordAdapter) {
			vi.spyOn(
				wordAdapter as Required<Pick<FormatRendererAdapter, "extractIndexData">>,
				"extractIndexData"
			).mockRejectedValueOnce(new CorruptedDocumentError("Corrupted revision", "docx"));
		}
		mutableDocxFile.stat.mtime = 2000;
		mutableDocxFile.stat.size = docxBytes.byteLength + 16;

		const resync = await indexer.syncVaultIndex({ yieldBetweenFiles: false });
		expect(resync.skippedFailedCount).toBe(2);
		expect(resync.removedCount).toBe(2);
		expect(await cache.getIndexRecord(mutableHwpxFile.path)).toBeNull();
		expect(await cache.getIndexRecord(mutableDocxFile.path)).toBeNull();
		expect(await cache.querySearchIndex("웹어셈블리")).toHaveLength(0);
		expect(await cache.querySearchIndex("quantum roadmap")).toHaveLength(0);

		indexer.dispose();
		cache.close();
		searchPlugin.onunload();

		// --- B. Companion note basename collision disambiguation ---
		const compHarness = createMockVaultHarness();
		const clientA = compHarness.addBinaryFile("Clients/A/report.docx", docxBytes, 500);
		const clientB = compHarness.addBinaryFile("Clients/B/report.docx", docxBytes, 500);
		const clientAPpt = compHarness.addBinaryFile("Clients/A/report.pptx", pptxBytes, 500);
		compHarness.addTextFile("Notes/Companions/memo.md", "# Unrelated personal memo\nNo frontmatter here.");
		const memoDocx = compHarness.addBinaryFile("docs/memo.docx", docxBytes, 500);

		const compPlugin = new NeOfficeViewerPlugin(compHarness.app, {
			id: "ne-office-viewer",
			name: "NeOfficeViewer",
			version: "0.1.0",
			minAppVersion: "1.5.0",
			author: "jundev0001",
			description: "Test",
		});
		await compPlugin.onload();
		compPlugin.settings = {
			...DEFAULT_SETTINGS,
			companionNoteFolder: "Notes/Companions",
		};

		const resA1 = await createOrOpenCompanionNote(compPlugin, clientA);
		expect(resA1?.status).toBe("created");
		expect(resA1?.path).toBe("Notes/Companions/report.md");

		// Simulate user edits to Client A's companion note.
		const entryA = compHarness.files.get("Notes/Companions/report.md");
		if (entryA?.text) {
			entryA.text = `${entryA.text}\nClient A private notes`;
		}

		// Client B shares basename "report" -> must allocate report (1).md rather than opening A's note.
		const resB1 = await createOrOpenCompanionNote(compPlugin, clientB);
		expect(resB1?.status).toBe("created");
		expect(resB1?.path).toBe("Notes/Companions/report (1).md");
		expect(compHarness.files.get("Notes/Companions/report (1).md")?.text).toContain(
			'source: "[[Clients/B/report.docx]]"'
		);

		// A third colliding source (Clients/A/report.pptx) allocates report (2).md.
		const resPpt = await createOrOpenCompanionNote(compPlugin, clientAPpt);
		expect(resPpt?.status).toBe("created");
		expect(resPpt?.path).toBe("Notes/Companions/report (2).md");

		// Re-invoking Client A and Client B reopens their exact matching notes without overwriting edits!
		const resA2 = await createOrOpenCompanionNote(compPlugin, clientA);
		expect(resA2?.status).toBe("opened");
		expect(resA2?.path).toBe("Notes/Companions/report.md");
		expect(compHarness.files.get("Notes/Companions/report.md")?.text).toContain(
			"Client A private notes"
		);

		const resB2 = await createOrOpenCompanionNote(compPlugin, clientB);
		expect(resB2?.status).toBe("opened");
		expect(resB2?.path).toBe("Notes/Companions/report (1).md");

		// Existing unrelated memo.md without matching source -> creates memo (1).md.
		const resMemo = await createOrOpenCompanionNote(compPlugin, memoDocx);
		expect(resMemo?.status).toBe("created");
		expect(resMemo?.path).toBe("Notes/Companions/memo (1).md");
		expect(compHarness.files.get("Notes/Companions/memo.md")?.text).toContain(
			"Unrelated personal memo"
		);

		compPlugin.onunload();

		// --- C. Multiline CommonMark inline backtick code span exclusion ---
		const multilineMarkdown = [
			"`some code",
			"![[docs/report.docx]]",
			"more code`",
			"",
			"``double tick span with `inner`",
			"![[decks/deck.pptx#slide=2]]",
			"still inside``",
			"",
			"`unclosed backtick in previous paragraph",
			"",
			"![[docs/report.docx#Overview]]",
			"closing tick in next paragraph`",
			"",
			"`multiline close` ![[decks/deck.pptx#slide=1]]",
		].join("\n");

		const spans = findOfficeEmbedSpansInMarkdown(multilineMarkdown);
		expect(spans.map((s) => s.parsed.raw)).toEqual([
			"docs/report.docx#Overview",
			"decks/deck.pptx#slide=1",
		]);
		expect(spans[0]?.isStandaloneLine).toBe(true);
		expect(spans[1]?.isStandaloneLine).toBe(false);
	});

	it("13. supports Phase 1 knowledge workflow: cited quotes, structured companion metadata, and hover preview", async () => {
		// 1) countLatexEquations & enriched YAML properties in companion notes
		const sampleMd = "Inline $E=mc^2$ and $\\alpha + \\beta$ plus block:\n$$\n\\sum_{i=1}^n x_i\n$$\nPrice is $100.";
		expect(countLatexEquations(sampleMd)).toBe(3);

		const companionMd = formatCompanionNoteMarkdown({
			filePath: "Lectures/CV-03.pptx",
			basename: "CV-03",
			extension: "pptx",
			extractedAtIso: "2026-12-27T09:00:00.000Z",
			outline: [
				{ id: "s1", title: "Slide 1", level: 1, subpath: "#slide=1", target: { kind: "slide", slide: 1 } },
				{ id: "s2", title: "Slide 2", level: 1, subpath: "#slide=2", target: { kind: "slide", slide: 2 } },
			],
			extractedMarkdown: sampleMd,
		});
		expect(companionMd).toContain("family: ppt");
		expect(companionMd).toContain("sections: 2");
		expect(companionMd).toContain("equations: 3");

		// 2) formatCitedQuoteCallout produces navigable Obsidian callout
		const callout = formatCitedQuoteCallout({
			filePath: "Lectures/CV-03.pptx",
			fileName: "CV-03.pptx",
			target: { kind: "slide", slide: 2 },
			label: "Slide 2",
			text: "Projection equation:\n$x' = K[R|t]X$",
		});
		expect(callout).toBe(
			"> [!quote] [[Lectures/CV-03.pptx#slide=2|CV-03.pptx · Slide 2]]\n> Projection equation:\n> $x' = K[R|t]X$"
		);

		// 3) extractOfficeHoverTarget parses internal Office/Hangul links and ignores Markdown/external links
		const linkEl = window.document.createElement("a");
		linkEl.className = "internal-link";
		linkEl.setAttribute("data-href", "Lectures/CV-03.pptx#slide=2");
		expect(extractOfficeHoverTarget(linkEl)).toEqual({
			linkPath: "Lectures/CV-03.pptx",
			rawSubpath: "#slide=2",
		});

		const mdLinkEl = window.document.createElement("a");
		mdLinkEl.className = "internal-link";
		mdLinkEl.setAttribute("data-href", "Notes/Summary.md#Heading");
		expect(extractOfficeHoverTarget(mdLinkEl)).toBeNull();

		const extLinkEl = window.document.createElement("a");
		extLinkEl.className = "external-link";
		extLinkEl.setAttribute("href", "https://example.com/file.pptx");
		expect(extractOfficeHoverTarget(extLinkEl)).toBeNull();

		// 4) OfficeLinkHoverPreviewController mounts popover on Ctrl+hover and cleans up on Escape / destroy
		const pptFile = Object.assign(new TFile(), {
			path: "Lectures/CV-03.pptx",
			name: "CV-03.pptx",
			basename: "CV-03",
			extension: "pptx",
			stat: { ctime: 1000, mtime: 1000, size: 8 },
		});
		const registry = new AdapterRegistry();
		const destroySpy = vi.fn();
		const renderEmbedSpy = vi.fn((ctx: { containerEl: HTMLElement }) => {
			ctx.containerEl.textContent = "Slide 2 preview";
			return Promise.resolve({
				family: "ppt" as const,
				getOutline: () => [],
				navigateTo: () => true,
				search: () => [],
				highlightMatch: () => {},
				clearSearch: () => {},
				toMarkdown: () => "",
				destroy: destroySpy,
			});
		});
		registry.registerFormatAdapter({
			id: "mock-ppt",
			family: "ppt",
			extensions: ["pptx"],
			render: renderEmbedSpy,
			renderEmbed: renderEmbedSpy,
		});
		const pane = window.document.createElement("div");
		const getFirstLinkpathDest = vi.fn(() => pptFile);
		const mockApp = {
			vault: { readBinary: vi.fn(() => Promise.resolve(new ArrayBuffer(8))) },
			metadataCache: { getFirstLinkpathDest },
			workspace: {
				getActiveFile: () => ({ path: "A/note.md" }),
				getLeavesOfType: () => [{ view: { containerEl: pane, file: { path: "B/note.md" } } }],
				openLinkText: vi.fn(() => Promise.resolve(undefined)),
			},
		} as unknown as App;

		const host = { app: mockApp, registry, settings: { ...DEFAULT_SETTINGS, enableHoverPreview: true } };
		const controller = new OfficeLinkHoverPreviewController(host, window.document, { openDelayMs: 0, closeDelayMs: 0 });
		pane.appendChild(linkEl);
		window.document.body.appendChild(pane);

		// Without Ctrl/Meta -> no popover
		linkEl.dispatchEvent(new MouseEvent("mouseover", { bubbles: true, ctrlKey: false }));
		await new Promise((r) => setTimeout(r, 15));
		expect(window.document.querySelector(".ne-hover-preview-popover")).toBeNull();

		// With Ctrl -> popover mounts and hydrates embed
		linkEl.dispatchEvent(new MouseEvent("mouseover", { bubbles: true, ctrlKey: true, clientX: 120, clientY: 140 }));
		await new Promise((r) => setTimeout(r, 25));
		expect(getFirstLinkpathDest).toHaveBeenCalledWith("Lectures/CV-03.pptx", "B/note.md");
		const popover = window.document.querySelector(".ne-hover-preview-popover");
		expect(popover).not.toBeNull();
		expect(renderEmbedSpy).toHaveBeenCalledTimes(1);

		// Escape closes popover and destroys session
		window.document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
		expect(window.document.querySelector(".ne-hover-preview-popover")).toBeNull();
		expect(destroySpy).toHaveBeenCalledTimes(1);

		controller.destroy();
		pane.remove();
	});

	it("14. renders responsive ViewerToolbar overflow menu with callbacks, markdown visibility, dismiss handlers, and clean destroy", () => {
		expect(t("toolbar.moreActions", undefined, "en")).toBe("More actions");
		expect(t("toolbar.moreActions", undefined, "ko")).toBe("더 보기");

		const host = enhanceObsidianElement(document.createElement("div"));
		document.body.appendChild(host);

		const callbacks: ViewerToolbarCallbacks = {
			onToggleOutline: vi.fn(),
			onChangeLayout: vi.fn(),
			onToggleSpeakerNotes: vi.fn(),
			onZoomIn: vi.fn(),
			onZoomOut: vi.fn(),
			onZoomFit: vi.fn(),
			onSearchQuery: vi.fn(),
			onSearchNext: vi.fn(),
			onSearchPrev: vi.fn(),
			onSearchClose: vi.fn(),
			onToggleThemeMode: vi.fn(),
			onCopyLocationLink: vi.fn(),
			onCopyCitedQuote: vi.fn(),
			onAppendQuoteToCompanion: vi.fn(),
			onCopyMarkdown: vi.fn(),
			onCreateCompanionNote: vi.fn(),
			onPrint: vi.fn(),
			onOpenDefaultApp: vi.fn(),
		};

		const toolbar = new ViewerToolbar(host, callbacks);
		const secondaryWrap = host.querySelector<HTMLElement>(".ne-office-toolbar-secondary");
		const overflowWrap = host.querySelector<HTMLElement>(".ne-office-overflow-wrap");
		const overflowBtn = host.querySelector<HTMLButtonElement>(".ne-office-overflow-btn");
		const overflowMenu = host.querySelector<HTMLElement>(".ne-office-overflow-menu");
		const overflowItems = Array.from(
			host.querySelectorAll<HTMLButtonElement>(".ne-office-overflow-item[role='menuitem']")
		);

		expect(secondaryWrap).not.toBeNull();
		expect(secondaryWrap?.querySelectorAll("button.ne-office-btn")).toHaveLength(7);
		expect(overflowWrap).not.toBeNull();
		expect(overflowBtn).not.toBeNull();
		expect(overflowBtn?.getAttribute("aria-label")).toBe("More actions");
		expect(overflowBtn?.getAttribute("aria-haspopup")).toBe("menu");
		expect(overflowBtn?.getAttribute("aria-expanded")).toBe("false");
		expect(overflowMenu?.getAttribute("role")).toBe("menu");
		expect(overflowMenu?.classList.contains("ne-office-hidden")).toBe(true);
		expect(toolbar.isOverflowOpen()).toBe(false);
		expect(overflowItems).toHaveLength(7);

		// Toggle button opens and closes the overflow menu
		overflowBtn?.click();
		expect(toolbar.isOverflowOpen()).toBe(true);
		expect(overflowMenu?.classList.contains("ne-office-hidden")).toBe(false);
		expect(overflowBtn?.getAttribute("aria-expanded")).toBe("true");

		overflowBtn?.click();
		expect(toolbar.isOverflowOpen()).toBe(false);
		expect(overflowMenu?.classList.contains("ne-office-hidden")).toBe(true);
		expect(overflowBtn?.getAttribute("aria-expanded")).toBe("false");

		// Each overflow menu item invokes its callback (including shiftKey on location link & companion note) and closes the menu
		overflowBtn?.click();
		overflowItems[0]?.dispatchEvent(new MouseEvent("click", { bubbles: true, shiftKey: false }));
		expect(callbacks.onCopyLocationLink).toHaveBeenLastCalledWith(false);
		expect(toolbar.isOverflowOpen()).toBe(false);

		overflowBtn?.click();
		overflowItems[0]?.dispatchEvent(new MouseEvent("click", { bubbles: true, shiftKey: true }));
		expect(callbacks.onCopyLocationLink).toHaveBeenLastCalledWith(true);
		expect(toolbar.isOverflowOpen()).toBe(false);

		overflowBtn?.click();
		overflowItems[1]?.click();
		expect(callbacks.onCopyCitedQuote).toHaveBeenCalledTimes(1);
		expect(toolbar.isOverflowOpen()).toBe(false);

		overflowBtn?.click();
		overflowItems[2]?.click();
		expect(callbacks.onAppendQuoteToCompanion).toHaveBeenCalledTimes(1);
		expect(toolbar.isOverflowOpen()).toBe(false);

		overflowBtn?.click();
		overflowItems[3]?.click();
		expect(callbacks.onCopyMarkdown).toHaveBeenCalledTimes(1);
		expect(toolbar.isOverflowOpen()).toBe(false);

		overflowBtn?.click();
		overflowItems[4]?.dispatchEvent(new MouseEvent("click", { bubbles: true, shiftKey: false }));
		expect(callbacks.onCreateCompanionNote).toHaveBeenLastCalledWith(false);
		expect(toolbar.isOverflowOpen()).toBe(false);

		overflowBtn?.click();
		overflowItems[4]?.dispatchEvent(new MouseEvent("click", { bubbles: true, shiftKey: true }));
		expect(callbacks.onCreateCompanionNote).toHaveBeenLastCalledWith(true);
		expect(toolbar.isOverflowOpen()).toBe(false);

		overflowBtn?.click();
		overflowItems[5]?.click();
		expect(callbacks.onPrint).toHaveBeenCalledTimes(1);
		expect(toolbar.isOverflowOpen()).toBe(false);

		overflowBtn?.click();
		overflowItems[6]?.click();
		expect(callbacks.onOpenDefaultApp).toHaveBeenCalledTimes(1);
		expect(toolbar.isOverflowOpen()).toBe(false);

		// showMarkdownActions: false hides the 5 markdown-dependent overflow items while Print and Open in default app stay visible
		const baseState: ViewerToolbarState = {
			formatBadge: "TIFF",
			themeMode: "original",
			layoutMode: "page",
			zoom: 1,
			showLayoutToggle: false,
			showOutlineToggle: false,
			outlineVisible: false,
			showSpeakerNotesToggle: false,
			speakerNotesVisible: false,
			showMarkdownActions: false,
			matchIndex: 0,
			matchCount: 0,
		};
		toolbar.updateState(baseState);
		expect(overflowItems.slice(0, 5).every((el) => el.classList.contains("ne-office-hidden"))).toBe(true);
		expect(overflowItems[5]?.classList.contains("ne-office-hidden")).toBe(false);
		expect(overflowItems[6]?.classList.contains("ne-office-hidden")).toBe(false);

		toolbar.updateState({ ...baseState, formatBadge: "PPTX", showMarkdownActions: true });
		expect(overflowItems.every((el) => !el.classList.contains("ne-office-hidden"))).toBe(true);

		// Escape key closes open overflow menu
		overflowBtn?.click();
		expect(toolbar.isOverflowOpen()).toBe(true);
		document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
		expect(toolbar.isOverflowOpen()).toBe(false);
		expect(overflowBtn?.getAttribute("aria-expanded")).toBe("false");

		// Clicking inside overflow wrap keeps it open; pointerdown outside closes it
		overflowBtn?.click();
		expect(toolbar.isOverflowOpen()).toBe(true);
		overflowMenu?.dispatchEvent(new Event("pointerdown", { bubbles: true }));
		expect(toolbar.isOverflowOpen()).toBe(true);
		document.body.dispatchEvent(new Event("pointerdown", { bubbles: true }));
		expect(toolbar.isOverflowOpen()).toBe(false);

		// Programmatic closeOverflow() works cleanly
		overflowBtn?.click();
		expect(toolbar.isOverflowOpen()).toBe(true);
		toolbar.closeOverflow();
		expect(toolbar.isOverflowOpen()).toBe(false);

		// destroy() unbinds document listeners and removes DOM cleanly even while open
		const removeDocListenerSpy = vi.spyOn(document, "removeEventListener");
		overflowBtn?.click();
		expect(toolbar.isOverflowOpen()).toBe(true);
		toolbar.destroy();
		expect(toolbar.isOverflowOpen()).toBe(false);
		expect(removeDocListenerSpy).toHaveBeenCalledWith("pointerdown", expect.any(Function));
		expect(removeDocListenerSpy).toHaveBeenCalledWith("keydown", expect.any(Function));
		expect(host.querySelector(".ne-office-toolbar")).toBeNull();

		host.remove();
	});

	it("15. supports ViewerToolbar overflow menu keyboard navigation, focus restoration on Escape, and aria-live search count", () => {
		const host = enhanceObsidianElement(document.createElement("div"));
		document.body.appendChild(host);

		const callbacks: ViewerToolbarCallbacks = {
			onToggleOutline: vi.fn(),
			onChangeLayout: vi.fn(),
			onToggleSpeakerNotes: vi.fn(),
			onZoomIn: vi.fn(),
			onZoomOut: vi.fn(),
			onZoomFit: vi.fn(),
			onSearchQuery: vi.fn(),
			onSearchNext: vi.fn(),
			onSearchPrev: vi.fn(),
			onSearchClose: vi.fn(),
			onToggleThemeMode: vi.fn(),
			onCopyLocationLink: vi.fn(),
			onCopyCitedQuote: vi.fn(),
			onAppendQuoteToCompanion: vi.fn(),
			onCopyMarkdown: vi.fn(),
			onCreateCompanionNote: vi.fn(),
			onPrint: vi.fn(),
			onOpenDefaultApp: vi.fn(),
		};

		const toolbar = new ViewerToolbar(host, callbacks);
		const searchCountEl = host.querySelector<HTMLElement>(".ne-office-search-count");
		const overflowBtn = host.querySelector<HTMLButtonElement>(".ne-office-overflow-btn");
		const overflowMenu = host.querySelector<HTMLElement>(".ne-office-overflow-menu");
		const overflowItems = Array.from(
			host.querySelectorAll<HTMLButtonElement>(".ne-office-overflow-item[role='menuitem']")
		);

		expect(searchCountEl?.getAttribute("aria-live")).toBe("polite");
		expect(searchCountEl?.getAttribute("aria-atomic")).toBe("true");
		expect(overflowBtn).not.toBeNull();
		expect(overflowMenu).not.toBeNull();
		expect(overflowItems).toHaveLength(7);

		// ArrowDown on closed trigger opens menu and focuses the first visible menuitem
		overflowBtn?.focus();
		overflowBtn?.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", bubbles: true }));
		expect(toolbar.isOverflowOpen()).toBe(true);
		expect(document.activeElement).toBe(overflowItems[0]);

		// ArrowDown cycles forward; End jumps to last; ArrowDown wraps to first
		overflowItems[0]?.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", bubbles: true }));
		expect(document.activeElement).toBe(overflowItems[1]);
		overflowItems[1]?.dispatchEvent(new KeyboardEvent("keydown", { key: "End", bubbles: true }));
		expect(document.activeElement).toBe(overflowItems[6]);
		overflowItems[6]?.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", bubbles: true }));
		expect(document.activeElement).toBe(overflowItems[0]);

		// ArrowUp wraps to last; Home jumps back to first
		overflowItems[0]?.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowUp", bubbles: true }));
		expect(document.activeElement).toBe(overflowItems[6]);
		overflowItems[6]?.dispatchEvent(new KeyboardEvent("keydown", { key: "Home", bubbles: true }));
		expect(document.activeElement).toBe(overflowItems[0]);

		// Escape closes menu and restores focus back to the overflow trigger button
		overflowItems[0]?.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
		expect(toolbar.isOverflowOpen()).toBe(false);
		expect(overflowBtn?.getAttribute("aria-expanded")).toBe("false");
		expect(document.activeElement).toBe(overflowBtn);

		// ArrowUp on closed trigger opens menu and focuses the last visible menuitem
		overflowBtn?.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowUp", bubbles: true }));
		expect(toolbar.isOverflowOpen()).toBe(true);
		expect(document.activeElement).toBe(overflowItems[6]);

		// Tab closes menu cleanly without throwing
		overflowItems[6]?.dispatchEvent(new KeyboardEvent("keydown", { key: "Tab", bubbles: true }));
		expect(toolbar.isOverflowOpen()).toBe(false);

		// Enter / Space on trigger opens menu and focuses first visible item
		overflowBtn?.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
		expect(toolbar.isOverflowOpen()).toBe(true);
		expect(document.activeElement).toBe(overflowItems[0]);
		toolbar.closeOverflow(true);
		expect(document.activeElement).toBe(overflowBtn);

		overflowBtn?.dispatchEvent(new KeyboardEvent("keydown", { key: " ", bubbles: true }));
		expect(toolbar.isOverflowOpen()).toBe(true);
		expect(document.activeElement).toBe(overflowItems[0]);
		toolbar.closeOverflow(false);

		// Hidden items (showMarkdownActions: false) are skipped during keyboard navigation
		const hiddenState: ViewerToolbarState = {
			formatBadge: "TIFF",
			themeMode: "original",
			layoutMode: "page",
			zoom: 1,
			showLayoutToggle: false,
			showOutlineToggle: false,
			outlineVisible: false,
			showSpeakerNotesToggle: false,
			speakerNotesVisible: false,
			showMarkdownActions: false,
			matchIndex: 0,
			matchCount: 0,
		};
		toolbar.updateState(hiddenState);

		overflowBtn?.focus();
		overflowBtn?.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", bubbles: true }));
		expect(toolbar.isOverflowOpen()).toBe(true);
		expect(document.activeElement).toBe(overflowItems[5]);

		overflowItems[5]?.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", bubbles: true }));
		expect(document.activeElement).toBe(overflowItems[6]);
		overflowItems[6]?.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", bubbles: true }));
		expect(document.activeElement).toBe(overflowItems[5]);
		overflowItems[5]?.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowUp", bubbles: true }));
		expect(document.activeElement).toBe(overflowItems[6]);
		overflowItems[6]?.dispatchEvent(new KeyboardEvent("keydown", { key: "Home", bubbles: true }));
		expect(document.activeElement).toBe(overflowItems[5]);
		overflowItems[5]?.dispatchEvent(new KeyboardEvent("keydown", { key: "End", bubbles: true }));
		expect(document.activeElement).toBe(overflowItems[6]);
		overflowItems[6]?.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
		expect(toolbar.isOverflowOpen()).toBe(false);
		expect(document.activeElement).toBe(overflowBtn);

		// Opening search closes overflow, and outside inputs keep Home/End/Arrow navigation
		overflowBtn?.click();
		expect(toolbar.isOverflowOpen()).toBe(true);
		const externalInput = document.createElement("input");
		host.appendChild(externalInput);
		externalInput.focus();
		const homeEvt = new KeyboardEvent("keydown", { key: "Home", bubbles: true, cancelable: true });
		externalInput.dispatchEvent(homeEvt);
		expect(homeEvt.defaultPrevented).toBe(false);
		expect(document.activeElement).toBe(externalInput);
		toolbar.openSearch();
		expect(toolbar.isOverflowOpen()).toBe(false);
		externalInput.remove();

		toolbar.destroy();
		host.remove();
	});

	it("16. renders localized ViewerShortcutsModal sections, registers Command Palette entry, and binds ? on NeOfficeFileView", async () => {
		const harness = createMockVaultHarness();

		// 1) Verify ViewerShortcutsModal DOM structure & localization
		try {
			__setMockLanguage("en");
			const modal = new ViewerShortcutsModal(harness.app);
			modal.open();

			expect(modal.titleEl.textContent).toBe("Viewer keyboard shortcuts");
			expect(modal.contentEl.classList.contains("ne-shortcuts-modal")).toBe(true);

			const headings = Array.from(modal.contentEl.querySelectorAll(".ne-shortcuts-heading")).map(
				(el) => el.textContent
			);
			expect(headings).toEqual(["General viewer", "PowerPoint", "Excel & tables"]);

			const kbdLabels = Array.from(modal.contentEl.querySelectorAll("kbd.ne-shortcut-kbd")).map(
				(el) => el.textContent
			);
			expect(kbdLabels).toEqual([
				"Ctrl/Cmd + F",
				"Ctrl/Cmd + Wheel",
				"?",
				"← / →",
				"Home / End",
				"G",
				"T",
				"F",
				"Shift + F",
				"Arrows / Shift+Arrows",
				"Ctrl/Cmd + C",
			]);

			const descriptions = Array.from(modal.contentEl.querySelectorAll(".ne-shortcuts-desc")).map(
				(el) => el.textContent
			);
			expect(descriptions).toContain("Find in document");
			expect(descriptions).toContain("Open keyboard shortcuts help");
			expect(descriptions).toContain("Toggle fullscreen presentation");
			expect(descriptions).toContain("Copy selected cells as TSV");

			modal.close();
			expect(modal.contentEl.childNodes.length).toBe(0);

			// Verify Korean localization renders cleanly
			__setMockLanguage("ko");
			modal.open();
			expect(modal.titleEl.textContent).toBe("뷰어 키보드 단축키");
			const koHeadings = Array.from(modal.contentEl.querySelectorAll(".ne-shortcuts-heading")).map(
				(el) => el.textContent
			);
			expect(koHeadings).toEqual(["일반 뷰어", "PowerPoint", "Excel 및 표"]);
			expect(modal.contentEl.textContent).toContain("키보드 단축키 도움말 열기");
			modal.close();
		} finally {
			__setMockLanguage("en");
		}

		// 2) Verify Command Palette command registration & ? shortcut on NeOfficeFileView
		const plugin = new NeOfficeViewerPlugin(harness.app, {
			id: "ne-office-viewer",
			name: "NeOfficeViewer",
			version: "0.1.0",
			minAppVersion: "1.5.0",
			author: "jundev0001",
			description: "Test",
		});

		const registeredCommands: Command[] = [];
		vi.spyOn(plugin, "addCommand").mockImplementation((cmd: Command) => {
			registeredCommands.push(cmd);
			return cmd;
		});

		await plugin.onload();

		const shortcutsCmd = registeredCommands.find((cmd) => cmd.id === "show-viewer-shortcuts");
		expect(shortcutsCmd).toBeDefined();
		expect(shortcutsCmd?.name).toBe(t("command.showShortcuts"));

		const openModalSpy = vi.spyOn(ViewerShortcutsModal.prototype, "open");
		shortcutsCmd?.callback?.();
		expect(openModalSpy).toHaveBeenCalledTimes(1);

		const view = new NeOfficeFileView({} as WorkspaceLeaf, plugin);
		const contentEl = enhanceObsidianElement(document.createElement("div"));
		document.body.appendChild(contentEl);
		Object.assign(view, { app: harness.app, contentEl });
		await view.onOpen();

		// Pressing ? in viewer opens ViewerShortcutsModal
		const triggerEvt = new KeyboardEvent("keydown", { key: "?", shiftKey: true, bubbles: true, cancelable: true });
		contentEl.dispatchEvent(triggerEvt);
		expect(triggerEvt.defaultPrevented).toBe(true);
		expect(openModalSpy).toHaveBeenCalledTimes(2);

		// Modifier combinations (Ctrl+?) must not trigger the modal
		contentEl.dispatchEvent(new KeyboardEvent("keydown", { key: "?", ctrlKey: true, bubbles: true, cancelable: true }));
		expect(openModalSpy).toHaveBeenCalledTimes(2);

		// Typing ? inside an <input>, <textarea>, <select>, or contenteditable must be ignored
		const searchInput = contentEl.querySelector<HTMLInputElement>(".ne-office-search-input");
		expect(searchInput).not.toBeNull();
		const inputEvt = new KeyboardEvent("keydown", { key: "?", shiftKey: true, bubbles: true, cancelable: true });
		searchInput?.dispatchEvent(inputEvt);
		expect(inputEvt.defaultPrevented).toBe(false);
		expect(openModalSpy).toHaveBeenCalledTimes(2);

		const textareaEl = document.createElement("textarea");
		const selectEl = document.createElement("select");
		const editableEl = document.createElement("div");
		editableEl.setAttribute("contenteditable", "true");
		contentEl.append(textareaEl, selectEl, editableEl);

		textareaEl.dispatchEvent(new KeyboardEvent("keydown", { key: "?", shiftKey: true, bubbles: true, cancelable: true }));
		selectEl.dispatchEvent(new KeyboardEvent("keydown", { key: "?", shiftKey: true, bubbles: true, cancelable: true }));
		editableEl.dispatchEvent(new KeyboardEvent("keydown", { key: "?", shiftKey: true, bubbles: true, cancelable: true }));
		expect(openModalSpy).toHaveBeenCalledTimes(2);

		await view.onClose();
		contentEl.remove();
		plugin.onunload();
	});

	it("17. persists per-document state memory, appends cited quotes to companion notes, opens split companion notes, prints, and registers Wave 3 commands", async () => {
		const harness = createMockVaultHarness();
		const pptFile = harness.addBinaryFile("decks/deck.pptx", pptxBytes, 100);

		const plugin = new NeOfficeViewerPlugin(harness.app, {
			id: "ne-office-viewer",
			name: "NeOfficeViewer",
			version: "0.1.0",
			minAppVersion: "1.5.0",
			author: "jundev0001",
			description: "Test",
		});

		const registeredCommands: Command[] = [];
		vi.spyOn(plugin, "addCommand").mockImplementation((cmd: Command) => {
			registeredCommands.push(cmd);
			return cmd;
		});

		await plugin.onload();

		// Verify all 3 new Wave 3 Command Palette commands are registered
		const openSplitCmd = registeredCommands.find((cmd) => cmd.id === "open-companion-note-split");
		const appendQuoteCmd = registeredCommands.find((cmd) => cmd.id === "append-quote-to-companion");
		const printCmd = registeredCommands.find((cmd) => cmd.id === "print-office-document");
		expect(openSplitCmd?.name).toBe(t("command.openCompanionSplit"));
		expect(appendQuoteCmd?.name).toBe(t("command.appendQuoteToCompanion"));
		expect(printCmd?.name).toBe(t("command.printDocument"));
		expect(openSplitCmd?.checkCallback?.(true)).toBe(false);
		expect(appendQuoteCmd?.checkCallback?.(true)).toBe(false);
		expect(printCmd?.checkCallback?.(true)).toBe(false);

		vi.stubGlobal("activeDocument", document);
		const view = new NeOfficeFileView({} as WorkspaceLeaf, plugin);
		const contentEl = enhanceObsidianElement(document.createElement("div"));
		document.body.appendChild(contentEl);
		Object.assign(view, { app: harness.app, contentEl, file: pptFile });
		await view.onOpen();

		// 1) Open deck.pptx, navigate to Slide 3, zoom to 1.5, toggle Smart Dark Mode, unload -> saved in cache
		await view.onLoadFile(pptFile);
		expect(contentEl.querySelector("[data-active-slide]")?.getAttribute("data-active-slide")).toBe("1");

		view.setEphemeralState({ subpath: "#slide=3" });
		expect(contentEl.querySelector("[data-active-slide]")?.getAttribute("data-active-slide")).toBe("3");
		view.setZoom(1.5);
		expect(contentEl.querySelector(".ne-office-zoom-label")?.textContent).toBe("150%");
		view.toggleThemeMode();
		expect(contentEl.querySelector(".ne-office-viewport")?.classList.contains("ne-office-smart-dark")).toBe(true);

		await view.onUnloadFile(pptFile);

		const saved = await plugin.cache.getDocState("decks/deck.pptx");
		expect(saved).not.toBeNull();
		expect(saved).toMatchObject({
			path: "decks/deck.pptx",
			subpath: "#slide=3",
			zoom: 1.5,
			themeMode: "smart-dark",
		});

		// 2) Reopen deck.pptx -> restores Slide 3, zoom 1.5, and smart-dark
		await view.onLoadFile(pptFile);
		expect(contentEl.querySelector("[data-active-slide]")?.getAttribute("data-active-slide")).toBe("3");
		expect(contentEl.querySelector("[data-active-slide]")?.textContent).toContain("Release Checklist");
		expect(contentEl.querySelector(".ne-office-zoom-label")?.textContent).toBe("150%");
		expect(
			contentEl.querySelector<HTMLElement>(".ne-office-viewport")?.style.getPropertyValue("--ne-office-zoom")
		).toBe("1.5");
		expect(contentEl.querySelector(".ne-office-viewport")?.classList.contains("ne-office-smart-dark")).toBe(true);
		expect(contentEl.querySelector(".ne-ppt-root")?.getAttribute("data-theme-mode")).toBe("smart-dark");

		// 3) Reopen with explicit setEphemeralState({ subpath: "#slide=2" }) -> deep-link overrides saved Slide 3
		await view.onUnloadFile(pptFile);
		view.setEphemeralState({ subpath: "#slide=2" });
		await view.onLoadFile(pptFile);
		expect(contentEl.querySelector("[data-active-slide]")?.getAttribute("data-active-slide")).toBe("2");
		expect(contentEl.querySelector("[data-active-slide]")?.textContent).toContain("Architecture Deep Dive");

		// 4) Disable rememberDocumentState -> opens at default Slide 1, zoom 100%, and original theme
		plugin.settings.rememberDocumentState = false;
		await view.onUnloadFile(pptFile);
		await view.onLoadFile(pptFile);
		expect(contentEl.querySelector("[data-active-slide]")?.getAttribute("data-active-slide")).toBe("1");
		expect(contentEl.querySelector("[data-active-slide]")?.textContent).toContain("Agenda Overview");
		expect(contentEl.querySelector(".ne-office-zoom-label")?.textContent).toBe("100%");
		expect(contentEl.querySelector(".ne-office-viewport")?.classList.contains("ne-office-smart-dark")).toBe(false);
		expect(contentEl.querySelector(".ne-ppt-root")?.getAttribute("data-theme-mode")).toBe("original");

		// 5) Open companion note in split mode & append cited quote without overwriting existing content
		const getActiveViewSpy = vi
			.spyOn(harness.app.workspace, "getActiveViewOfType")
			.mockReturnValue(view);
		expect(openSplitCmd?.checkCallback?.(true)).toBe(true);
		expect(appendQuoteCmd?.checkCallback?.(true)).toBe(true);
		expect(printCmd?.checkCallback?.(true)).toBe(true);

		openSplitCmd?.checkCallback?.(false);
		await vi.waitFor(() => {
			expect(harness.files.has("decks/deck.md")).toBe(true);
		});
		expect(harness.getLeafMock).toHaveBeenCalledWith("split");

		const companionEntry = harness.files.get("decks/deck.md");
		expect(companionEntry).toBeDefined();
		if (companionEntry && companionEntry.text !== undefined) {
			companionEntry.text = `${companionEntry.text}\n## My Personal Study Notes\nKeep this intact.\n`;
		}

		view.setEphemeralState({ subpath: "#slide=2" });
		const appended = await view.appendCurrentQuoteToCompanion("none");
		expect(appended).toBe(true);
		const updatedCompanion = harness.files.get("decks/deck.md")?.text ?? "";
		expect(updatedCompanion).toContain("Keep this intact.");
		expect(updatedCompanion).toContain("> [!quote] [[decks/deck.pptx#slide=2|deck.pptx · Slide 2]]");
		expect(updatedCompanion).toContain("Architecture Deep Dive");

		// 6) Session-originated zoom (e.g. PPT wheel/pinch) is captured on unload and restored on reload
		plugin.settings.rememberDocumentState = true;
		view.getActiveSession()?.setZoom?.(1.75);
		await view.onUnloadFile(pptFile);
		const savedAfterSessionZoom = await plugin.cache.getDocState(pptFile.path);
		expect(savedAfterSessionZoom?.zoom).toBe(1.75);

		// 7) printDocument() materializes virtualized Excel sheet during window.print() and cleans up afterward
		const xlsxFile = harness.addBinaryFile("sheets/print-data.xlsx", xlsxBytes, 200);
		Object.assign(view, { file: xlsxFile });
		await view.onLoadFile(xlsxFile);

		const originalPrintDescriptor = Object.getOwnPropertyDescriptor(window, "print");
		let materializedRowsDuringPrint = 0;
		let materializedTitleDuringPrint = "";
		const printMock = vi.fn(() => {
			const printSheet = contentEl.querySelector<HTMLElement>(".ne-excel-print-sheet");
			materializedTitleDuringPrint = printSheet?.querySelector(".ne-excel-print-title")?.textContent ?? "";
			materializedRowsDuringPrint = printSheet?.querySelectorAll("tbody tr").length ?? 0;
		});
		Object.defineProperty(window, "print", {
			value: printMock,
			configurable: true,
			writable: true,
		});
		try {
			expect(view.printDocument()).toBe(true);
			expect(printMock).toHaveBeenCalledTimes(1);
			expect(materializedTitleDuringPrint.length).toBeGreaterThan(0);
			expect(materializedRowsDuringPrint).toBeGreaterThan(0);
			// Print table is cleaned up cleanly after window.print() returns
			expect(contentEl.querySelector(".ne-excel-print-sheet")).toBeNull();

			printCmd?.checkCallback?.(false);
			expect(printMock).toHaveBeenCalledTimes(2);
		} finally {
			if (originalPrintDescriptor) {
				Object.defineProperty(window, "print", originalPrintDescriptor);
			} else {
				delete (window as unknown as { print?: unknown }).print;
			}
		}

		getActiveViewSpy.mockRestore();
		await view.onClose();
		contentEl.remove();
		plugin.onunload();
	});
});
