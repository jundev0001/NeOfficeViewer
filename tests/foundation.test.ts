import { TFile, type App, type WorkspaceLeaf } from "obsidian";
import { beforeEach, describe, expect, it, vi } from "vitest";
import {
	appendQuoteToCompanionNote,
	createOrOpenCompanionNote,
	type CompanionHostContext,
} from "../src/companion/companion-note";
import {
	ALL_SUPPORTED_EXTENSIONS,
	CorruptedDocumentError,
	createEmptySanitizationReport,
	FAMILY_EXTENSIONS,
	formatEmbedSubpath,
	formatLocationLink,
	getFormatBadgeLabel,
	getFormatFamily,
	hasSanitizationActivity,
	isMacroEnabledExtension,
	isOfficeExtension,
	normalizeExtension,
	parseEmbedSubpath,
	PasswordRequiredError,
	UnsupportedStructureError,
	type FormatRendererAdapter,
	type FormatRenderSession,
	type IndexedDocumentRecord,
	type OfficeExtension,
	type OfficeFormatFamily,
} from "../src/contracts/types";
import { resolveLocale, t, TRANSLATIONS, type LocaleCode, type TranslationKey } from "../src/i18n";
import { NeOfficeFileView, type default as NeOfficeViewerPlugin } from "../src/main";
import { AdapterRegistry } from "../src/registry/adapter-registry";
import {
	DEFAULT_INDEX_MAX_FILE_BYTES,
	VaultOfficeIndexer,
	yieldToMainThread,
} from "../src/search/vault-indexer";
import { VaultSearchModal } from "../src/search/vault-search-modal";
import {
	DEFAULT_MAX_INDEX_FILE_SIZE_MB,
	DEFAULT_SETTINGS,
	getEnabledExtensions,
	MAX_INDEX_FILE_SIZE_MB_LIMIT,
	mergeSettings,
	NeOfficeSettingTab,
	resolveMaxIndexFileSizeBytes,
	sanitizeCompanionNoteFolder,
	sanitizeMaxIndexFileSizeMB,
	type NeOfficeSettingsHost,
} from "../src/settings";
import {
	buildParsedCacheKey,
	DEFAULT_MAX_DOC_STATE_ENTRIES,
	NeOfficeCacheStore,
	parseSearchQuery,
} from "../src/storage/indexeddb-cache";
import * as passwordModal from "../src/ui/password-modal";
import {
	buildDocumentCacheKey,
	clearAllSharedDocumentCaches,
	computeBufferFingerprint,
	invalidateSharedDocumentCachesByPath,
	SharedDocumentCache,
} from "../src/utils/document-cache";
import { __setMockApiVersion, __setMockLanguage } from "./mocks/obsidian";

it("shows the normal document error and default-app action when password retry fails", async () => {
	const makeElement = (tag: string) => {
		const el = document.createElement(tag);
		const createEl = (childTag: string, options: { cls?: string; text?: string }) => {
			const child = makeElement(childTag);
			child.className = options.cls ?? "";
			child.textContent = options.text ?? "";
			el.appendChild(child);
			return child;
		};
		return Object.assign(el, {
			empty: () => el.replaceChildren(),
			createEl,
			createDiv: (options: { cls?: string }) => createEl("div", options),
		});
	};
	const stage = makeElement("div");
	const registry = new AdapterRegistry();
	const render = vi.fn()
		.mockRejectedValueOnce(new PasswordRequiredError("docx", "missing"))
		.mockRejectedValueOnce(new CorruptedDocumentError("Damaged document", "docx"));
	registry.registerFormatAdapter({ id: "word", family: "word", extensions: ["docx"], render });
	const file = { name: "locked.docx", path: "locked.docx", extension: "docx" } as TFile;
	const prompt = vi.spyOn(passwordModal, "promptForDocumentPassword").mockResolvedValue(null);
	vi.stubGlobal("activeDocument", document);
	try {
		const view = new NeOfficeFileView({} as WorkspaceLeaf, {
			registry,
			settings: DEFAULT_SETTINGS,
		} as NeOfficeViewerPlugin);
		Object.assign(view, {
			stageEl: stage,
			file,
			app: { vault: { readBinary: () => Promise.resolve(new ArrayBuffer(0)) } },
		});
		await view.onLoadFile(file);
		const retry = stage.querySelector("button.mod-cta");
		expect(retry?.textContent).toBe(t("view.retryUnlock"));
		retry?.dispatchEvent(new MouseEvent("click"));
		await vi.waitFor(() => {
			expect(stage.querySelector("h3")?.textContent).toBe(t("view.errorCorruptedTitle"));
		});
		expect(render).toHaveBeenCalledTimes(2);
		expect(stage.querySelector("p")?.textContent).toBe("Damaged document");
		expect(stage.querySelector("button")?.textContent).toBe(t("toolbar.openInDefaultApp"));
	} finally {
		prompt.mockRestore();
		vi.unstubAllGlobals();
	}
});

describe("Format classification across all 26 extensions", () => {
	const expectedByFamily: Record<OfficeFormatFamily, readonly OfficeExtension[]> = {
		word: ["docx", "docm", "dotx", "dotm", "doc", "rtf", "odt"],
		ppt: ["pptx", "pptm", "ppsx", "potx", "potm", "ppt", "odp"],
		excel: ["xlsx", "xlsm", "xltx", "xltm", "xls", "ods", "csv", "tsv"],
		hwp: ["hwp", "hwpx"],
		tiff: ["tif", "tiff"],
	};

	it("registers exactly 26 unique supported extensions across 5 families", () => {
		expect(ALL_SUPPORTED_EXTENSIONS).toHaveLength(26);
		expect(new Set(ALL_SUPPORTED_EXTENSIONS).size).toBe(26);
		expect(FAMILY_EXTENSIONS).toEqual(expectedByFamily);
	});

	it("detects format family accurately for every supported extension and path form", () => {
		for (const [family, extensions] of Object.entries(expectedByFamily) as Array<
			[OfficeFormatFamily, readonly OfficeExtension[]]
		>) {
			for (const ext of extensions) {
				expect(isOfficeExtension(ext)).toBe(true);
				expect(getFormatFamily(ext)).toBe(family);
				expect(getFormatFamily(`.${ext.toUpperCase()}`)).toBe(family);
				expect(getFormatFamily(`folder/sub/report.${ext}`)).toBe(family);
				expect(getFormatFamily(`C:\\vault\\file.${ext.toUpperCase()}`)).toBe(family);
				expect(getFormatBadgeLabel(`vault/doc.${ext}`)).toBe(ext.toUpperCase());
			}
		}
	});

	it("rejects unsupported extensions cleanly", () => {
		for (const unsupported of ["md", "pdf", "png", "jpg", "txt", "json", ""]) {
			expect(isOfficeExtension(unsupported)).toBe(false);
			expect(getFormatFamily(unsupported)).toBeNull();
		}
		expect(normalizeExtension("  folder/FILE.DOCX#page=2 ")).toBe("docx");
	});

	it("identifies macro-enabled extensions and sanitization activity", () => {
		for (const macroExt of ["docm", "dotm", "pptm", "potm", "xlsm", "xltm"]) {
			expect(isMacroEnabledExtension(macroExt)).toBe(true);
		}
		for (const safeExt of ["docx", "pptx", "xlsx", "hwp", "hwpx", "tiff"]) {
			expect(isMacroEnabledExtension(safeExt)).toBe(false);
		}

		const clean = createEmptySanitizationReport();
		expect(hasSanitizationActivity(clean)).toBe(false);
		expect(hasSanitizationActivity({ ...clean, macrosStripped: true })).toBe(true);
		expect(hasSanitizationActivity({ ...clean, externalTrackingBlocked: 2 })).toBe(true);
	});

	it("filters enabled extensions according to settings", () => {
		expect(getEnabledExtensions({ ...DEFAULT_SETTINGS })).toHaveLength(26);
		const withoutCsv = getEnabledExtensions({ ...DEFAULT_SETTINGS, enableCsvTsv: false });
		expect(withoutCsv).not.toContain("csv");
		expect(withoutCsv).not.toContain("tsv");
		expect(withoutCsv).toContain("xlsx");
		expect(withoutCsv).toContain("ods");
		expect(withoutCsv).toContain("rtf");
		expect(withoutCsv).toContain("odt");
		expect(withoutCsv).toContain("odp");
		expect(withoutCsv).toHaveLength(24);
	});
});

describe("parseEmbedSubpath & formatLocationLink", () => {
	it("parses single slides and slide ranges", () => {
		expect(parseEmbedSubpath("#slide=3")).toEqual({
			kind: "slide",
			slide: 3,
			raw: "#slide=3",
		});
		expect(parseEmbedSubpath("SLIDE=12")).toEqual({
			kind: "slide",
			slide: 12,
			raw: "SLIDE=12",
		});
		expect(parseEmbedSubpath("#slide=2-5")).toEqual({
			kind: "slide-range",
			startSlide: 2,
			endSlide: 5,
			raw: "#slide=2-5",
		});
		expect(parseEmbedSubpath("#slide=5-2")).toEqual({
			kind: "slide-range",
			startSlide: 2,
			endSlide: 5,
			raw: "#slide=5-2",
		});
	});

	it("parses Excel sheets and cell ranges (plain and quoted)", () => {
		expect(parseEmbedSubpath("#Sheet1")).toEqual({
			kind: "sheet",
			sheet: "Sheet1",
			raw: "#Sheet1",
		});
		expect(parseEmbedSubpath("#Budget 2026", "excel")).toEqual({
			kind: "sheet",
			sheet: "Budget 2026",
			raw: "#Budget 2026",
		});
		expect(parseEmbedSubpath("#Sheet1!A1:F20")).toEqual({
			kind: "sheet-range",
			sheet: "Sheet1",
			range: "A1:F20",
			raw: "#Sheet1!A1:F20",
		});
		expect(parseEmbedSubpath("#'Q1 Sales'!$b$2:$d$15")).toEqual({
			kind: "sheet-range",
			sheet: "Q1 Sales",
			range: "$B$2:$D$15",
			raw: "#'Q1 Sales'!$b$2:$d$15",
		});
		expect(parseEmbedSubpath("#Summary!c4")).toEqual({
			kind: "sheet-range",
			sheet: "Summary",
			range: "C4",
			raw: "#Summary!c4",
		});
	});

	it("parses pages, headings, and empty subpaths", () => {
		expect(parseEmbedSubpath("#page=2")).toEqual({
			kind: "page",
			page: 2,
			raw: "#page=2",
		});
		expect(parseEmbedSubpath("#heading-slug")).toEqual({
			kind: "heading",
			heading: "heading-slug",
			raw: "#heading-slug",
		});
		expect(parseEmbedSubpath("#2-핵심-요약")).toEqual({
			kind: "heading",
			heading: "2-핵심-요약",
			raw: "#2-핵심-요약",
		});
		expect(parseEmbedSubpath("")).toEqual({ kind: "none", raw: "" });
		expect(parseEmbedSubpath("   #  ")).toEqual({ kind: "none", raw: "#" });
	});

	it("formats Obsidian wikilinks with and without aliases and round-trips cleanly", () => {
		expect(formatLocationLink("decks/q4.pptx", { kind: "slide", slide: 3 })).toBe(
			"[[decks/q4.pptx#slide=3]]"
		);
		expect(
			formatLocationLink(
				"decks/q4.pptx",
				{ kind: "slide-range", startSlide: 2, endSlide: 5 },
				"Key Slides"
			)
		).toBe("[[decks/q4.pptx#slide=2-5|Key Slides]]");
		expect(
			formatLocationLink("sheets/finance.xlsx", {
				kind: "sheet-range",
				sheet: "Sheet1",
				range: "a1:f20",
			})
		).toBe("[[sheets/finance.xlsx#Sheet1!A1:F20]]");
		expect(
			formatLocationLink("sheets/finance.xlsx", {
				kind: "sheet-range",
				sheet: "Q1 Sales",
				range: "A1:C5",
			})
		).toBe("[[sheets/finance.xlsx#'Q1 Sales'!A1:C5]]");
		expect(formatLocationLink("docs/spec.docx", { kind: "page", page: 2 })).toBe(
			"[[docs/spec.docx#page=2]]"
		);
		expect(
			formatLocationLink("docs/spec.docx", { kind: "heading", heading: "heading-slug" })
		).toBe("[[docs/spec.docx#heading-slug]]");
		expect(formatLocationLink("docs/spec.docx", { kind: "none" }, "Spec")).toBe(
			"[[docs/spec.docx|Spec]]"
		);

		const quotedRangeSubpath = formatEmbedSubpath({
			kind: "sheet-range",
			sheet: "Q1 Sales",
			range: "A1:C5",
		});
		expect(parseEmbedSubpath(quotedRangeSubpath, "excel")).toEqual({
			kind: "sheet-range",
			sheet: "Q1 Sales",
			range: "A1:C5",
			raw: "#'Q1 Sales'!A1:C5",
		});
	});
});

describe("NeOfficeCacheStore caching, LRU eviction & search ranking", () => {
	it("scopes database name by vaultId and keys parsed cache by path, mtime, and size", () => {
		const store = new NeOfficeCacheStore({ vaultId: "vault/alpha 01", forceMemory: true });
		expect(store.dbName).toBe("ne-office-viewer:vault_alpha_01");
		expect(buildParsedCacheKey("docs/a.docx", 1700000000, 4096)).toBe(
			"docs/a.docx::1700000000::4096"
		);
	});

	it("stores, retrieves, invalidates, and evicts entries using LRU by entry count", async () => {
		const store = new NeOfficeCacheStore({
			vaultId: "test-lru-count",
			maxEntries: 2,
			maxTotalBytes: 1024 * 1024,
			forceMemory: true,
		});

		await store.setParsed("a.docx", 1, 100, { html: "A" }, 100);
		await store.setParsed("b.docx", 1, 100, { html: "B" }, 100);

		// Touch "a.docx" so "b.docx" becomes the least-recently-used entry.
		expect(await store.getParsed<{ html: string }>("a.docx", 1, 100)).toEqual({ html: "A" });
		// Mismatched mtime/size must miss.
		expect(await store.getParsed("a.docx", 2, 100)).toBeNull();

		// Adding "c.docx" should evict "b.docx" while keeping "a.docx" and "c.docx".
		await store.setParsed("c.docx", 1, 100, { html: "C" }, 100);

		expect(await store.getParsed("b.docx", 1, 100)).toBeNull();
		expect(await store.getParsed<{ html: string }>("a.docx", 1, 100)).toEqual({ html: "A" });
		expect(await store.getParsed<{ html: string }>("c.docx", 1, 100)).toEqual({ html: "C" });

		await store.deleteParsedByPath("a.docx");
		expect(await store.getParsed("a.docx", 1, 100)).toBeNull();
	});

	it("evicts least-recently-used entries when byte budget is exceeded", async () => {
		const store = new NeOfficeCacheStore({
			vaultId: "test-lru-bytes",
			maxEntries: 10,
			maxTotalBytes: 1500,
			forceMemory: true,
		});

		await store.setParsed("doc1.pptx", 1, 600, "p1", 600);
		await store.setParsed("doc2.pptx", 1, 600, "p2", 600);
		await store.setParsed("doc3.pptx", 1, 600, "p3", 600);

		const stats = await store.getParsedStats();
		expect(stats.count).toBe(2);
		expect(stats.totalBytes).toBeLessThanOrEqual(1500);
		expect(await store.getParsed("doc1.pptx", 1, 600)).toBeNull();
		expect(await store.getParsed("doc2.pptx", 1, 600)).toBe("p2");
		expect(await store.getParsed("doc3.pptx", 1, 600)).toBe("p3");
	});

	it("ranks indexed English and Korean documents with BM25-lite scoring", async () => {
		const store = new NeOfficeCacheStore({ vaultId: "test-search", forceMemory: true });

		const records: IndexedDocumentRecord[] = [
			{
				path: "finance/q4-budget.xlsx",
				mtime: 100,
				size: 2048,
				family: "excel",
				title: "Q4 Budget Forecast",
				sections: [
					{
						locationLabel: "Sheet1",
						subpath: "#Sheet1",
						text: "Quarterly budget forecast revenue target Q4 budget summary.",
					},
					{
						locationLabel: "Notes",
						subpath: "#Notes",
						text: "General operational comments with no numbers.",
					},
				],
			},
			{
				path: "meetings/weekly.docx",
				mtime: 101,
				size: 1024,
				family: "word",
				title: "Weekly Sync",
				sections: [
					{
						locationLabel: "Page 1",
						subpath: "#page=1",
						text: "We briefly mentioned budget during the sync.",
					},
				],
			},
			{
				path: "reports/korean-plan.hwpx",
				mtime: 102,
				size: 4096,
				family: "hwp",
				title: "2026년 분기 예산안 보고서",
				sections: [
					{
						locationLabel: "1쪽",
						subpath: "#page=1",
						text: "2026년 상반기 핵심 예산안이 승인되었으며 인프라 투자 계획이 포함되었습니다.",
					},
				],
			},
		];

		for (const record of records) {
			await store.putIndexRecord(record);
		}

		const enHits = await store.querySearchIndex("budget forecast");
		expect(enHits.length).toBeGreaterThanOrEqual(2);
		expect(enHits[0]?.path).toBe("finance/q4-budget.xlsx");
		expect(enHits[0]?.subpath).toBe("#Sheet1");
		expect(enHits[0]?.score).toBeGreaterThan(enHits[1]?.score ?? 0);

		const koHits = await store.querySearchIndex("예산안 인프라");
		expect(koHits).toHaveLength(1);
		expect(koHits[0]?.path).toBe("reports/korean-plan.hwpx");
		expect(koHits[0]?.family).toBe("hwp");
		expect(koHits[0]?.snippet).toContain("예산안");

		expect(await store.querySearchIndex("   ")).toEqual([]);
		expect(await store.querySearchIndex("budget", 1)).toHaveLength(1);

		await store.clearAll();
		expect(await store.listIndexRecords()).toEqual([]);
	});

	it("caches search index snapshots across repeated reads and invalidates on writes, deletes, clears, and close", async () => {
		const backing = new Map<string, IndexedDocumentRecord>();
		let getAllCalls = 0;

		const makeReq = <T>(getResult: () => T): IDBRequest<T> => {
			const req = {
				result: undefined as unknown as T,
				error: null,
				onsuccess: null as ((ev: Event) => void) | null,
				onerror: null as ((ev: Event) => void) | null,
			};
			queueMicrotask(() => {
				req.result = getResult();
				req.onsuccess?.(new Event("success"));
			});
			return req as unknown as IDBRequest<T>;
		};

		const dbHooks: { onVersionChange: (() => void) | null } = { onVersionChange: null };
		const fakeDb = {
			objectStoreNames: { contains: () => true },
			close: vi.fn(),
			set onversionchange(fn: (() => void) | null) {
				dbHooks.onVersionChange = fn;
			},
			get onversionchange(): (() => void) | null {
				return dbHooks.onVersionChange;
			},
			transaction: (_storeName: string, _mode: IDBTransactionMode) => {
				const tx = {
					error: null,
					oncomplete: null as ((ev: Event) => void) | null,
					onerror: null as ((ev: Event) => void) | null,
					onabort: null as ((ev: Event) => void) | null,
					objectStore: () => ({
						put: (rec: IndexedDocumentRecord) => {
							backing.set(rec.path, rec);
							return makeReq(() => rec.path);
						},
						get: (path: string) => makeReq(() => backing.get(path)),
						delete: (path: string) => {
							backing.delete(path);
							return makeReq(() => undefined);
						},
						getAll: () => {
							getAllCalls += 1;
							return makeReq(() => Array.from(backing.values()));
						},
						clear: () => {
							backing.clear();
							return makeReq(() => undefined);
						},
					}),
				};
				window.setTimeout(() => {
					tx.oncomplete?.(new Event("complete"));
				}, 0);
				return tx as unknown as IDBTransaction;
			},
		} as unknown as IDBDatabase;

		const fakeIdb = {
			open: () => {
				const req = {
					result: fakeDb,
					error: null,
					onupgradeneeded: null as ((ev: Event) => void) | null,
					onsuccess: null as ((ev: Event) => void) | null,
					onerror: null as ((ev: Event) => void) | null,
				};
				queueMicrotask(() => {
					req.onsuccess?.(new Event("success"));
				});
				return req as unknown as IDBOpenDBRequest;
			},
		} as unknown as IDBFactory;

		const originalDescriptor = Object.getOwnPropertyDescriptor(window, "indexedDB");
		Object.defineProperty(window, "indexedDB", { value: fakeIdb, configurable: true });
		const store = new NeOfficeCacheStore({ vaultId: "snapshot-idb-test" });

		try {
			const recA: IndexedDocumentRecord = {
				path: "lectures/week1.pptx",
				mtime: 10,
				size: 100,
				family: "ppt",
				title: "Week 1",
				sections: [{ locationLabel: "Slide 1", subpath: "#slide=1", text: "Linear algebra overview" }],
			};
			const recB: IndexedDocumentRecord = {
				path: "docs/notes.docx",
				mtime: 20,
				size: 200,
				family: "word",
				title: "Notes",
				sections: [{ locationLabel: "Page 1", subpath: "#page=1", text: "Linear algebra proofs" }],
			};
			await store.putIndexRecord(recA);
			await store.putIndexRecord(recB);

			const first = await store.listIndexRecords();
			expect(first).toHaveLength(2);
			expect(getAllCalls).toBe(1);

			// Mutating caller copy must not affect internal cached snapshot.
			first.pop();
			const second = await store.listIndexRecords();
			expect(second).toHaveLength(2);
			expect(getAllCalls).toBe(1);

			// Repeated search queries reuse the warm snapshot without hitting IndexedDB again.
			const hits1 = await store.querySearchIndex("algebra");
			const hits2 = await store.querySearchIndex("linear");
			expect(hits1).toHaveLength(2);
			expect(hits2).toHaveLength(2);
			expect(getAllCalls).toBe(1);

			// putIndexRecord invalidates the snapshot cache.
			await store.putIndexRecord({
				path: "sheets/budget.xlsx",
				mtime: 30,
				size: 300,
				family: "excel",
				title: "Budget",
				sections: [{ locationLabel: "Sheet1", subpath: "#Sheet1", text: "Algebra tools budget" }],
			});
			expect(await store.listIndexRecords()).toHaveLength(3);
			expect(getAllCalls).toBe(2);

			// deleteIndexRecord invalidates the snapshot cache.
			await store.deleteIndexRecord("docs/notes.docx");
			expect(await store.listIndexRecords()).toHaveLength(2);
			expect(getAllCalls).toBe(3);

			// clearSearchIndex invalidates the snapshot cache.
			await store.clearSearchIndex();
			expect(await store.listIndexRecords()).toEqual([]);
			expect(getAllCalls).toBe(4);

			// close() and onversionchange also invalidate the snapshot cache.
			await store.putIndexRecord(recA);
			expect(await store.listIndexRecords()).toHaveLength(1);
			expect(getAllCalls).toBe(5);
			dbHooks.onVersionChange?.();
			expect(await store.listIndexRecords()).toHaveLength(1);
			expect(getAllCalls).toBe(6);
			store.close();
			expect(await store.listIndexRecords()).toHaveLength(1);
			expect(getAllCalls).toBe(7);
		} finally {
			store.close();
			if (originalDescriptor) {
				Object.defineProperty(window, "indexedDB", originalDescriptor);
			} else {
				delete (window as unknown as { indexedDB?: IDBFactory }).indexedDB;
			}
		}
	});

	it("parses search query operators cleanly and filters/ranks documents accurately", async () => {
		expect(
			parseSearchQuery(
				'  "exact phrase" "EXACT PHRASE" -draft -"old notes" -DRAFT type:PPTX ext:.XLSX ext:xlsx path:Lectures path:"My Folder/2026" keyword KEYWORD '
			)
		).toEqual({
			terms: ["keyword"],
			phrases: ["exact phrase"],
			excludeTerms: ["draft", "old notes"],
			familyFilter: "ppt",
			extFilters: ["xlsx"],
			pathFilters: ["lectures", "my folder/2026"],
		});

		expect(parseSearchQuery("type:doc").familyFilter).toBe("word");
		expect(parseSearchQuery("type:rtf").familyFilter).toBe("word");
		expect(parseSearchQuery("type:odt").familyFilter).toBe("word");
		expect(parseSearchQuery("type:ppsx").familyFilter).toBe("ppt");
		expect(parseSearchQuery("type:odp").familyFilter).toBe("ppt");
		expect(parseSearchQuery("type:csv").familyFilter).toBe("excel");
		expect(parseSearchQuery("type:ods").familyFilter).toBe("excel");
		expect(parseSearchQuery("type:hangul").familyFilter).toBe("hwp");
		expect(parseSearchQuery("type:tif").familyFilter).toBe("tiff");

		const store = new NeOfficeCacheStore({ vaultId: "test-advanced-query", forceMemory: true });
		const records: IndexedDocumentRecord[] = [
			{
				path: "lectures/week1.pptx",
				mtime: 100,
				size: 1000,
				family: "ppt",
				title: "Lecture 1",
				sections: [
					{
						locationLabel: "Slide 1",
						subpath: "#slide=1",
						text: "Deep neural network architecture for vision tasks.",
					},
					{
						locationLabel: "Slide 2",
						subpath: "#slide=2",
						text: "Draft notes about neural layers and network latency.",
					},
				],
			},
			{
				path: "lectures/week2.pptm",
				mtime: 101,
				size: 1200,
				family: "ppt",
				title: "Lecture 2",
				sections: [
					{
						locationLabel: "Slide 1",
						subpath: "#slide=1",
						text: "Transformer attention benchmarks for vision tasks.",
					},
				],
			},
			{
				path: "finance/q4-budget.xlsx",
				mtime: 102,
				size: 2048,
				family: "excel",
				title: "Q4 Budget",
				sections: [
					{
						locationLabel: "Sheet1",
						subpath: "#Sheet1",
						text: "Neural network GPU cluster budget forecast.",
					},
				],
			},
			{
				path: "My Folder/specs/report.docx",
				mtime: 103,
				size: 1500,
				family: "word",
				title: "Architecture Report",
				sections: [
					{
						locationLabel: "Page 1",
						subpath: "#page=1",
						text: "Preliminary neural network deployment checklist.",
					},
				],
			},
		];
		for (const rec of records) {
			await store.putIndexRecord(rec);
		}

		// Exact phrase only matches contiguous "neural network" (excludes Slide 2 where words are separated).
		const phraseHits = await store.querySearchIndex('"neural network"');
		expect(phraseHits.map((h) => `${h.path}${h.subpath}`)).toEqual(
			expect.arrayContaining([
				"lectures/week1.pptx#slide=1",
				"finance/q4-budget.xlsx#Sheet1",
				"My Folder/specs/report.docx#page=1",
			])
		);
		expect(phraseHits.some((h) => h.subpath === "#slide=2")).toBe(false);

		// Negated keyword and negated phrase filter out excluded sections.
		const excludedHits = await store.querySearchIndex('neural -draft -"deployment checklist"');
		expect(excludedHits.map((h) => `${h.path}${h.subpath}`)).toEqual(
			expect.arrayContaining(["lectures/week1.pptx#slide=1", "finance/q4-budget.xlsx#Sheet1"])
		);
		expect(excludedHits.some((h) => h.subpath === "#slide=2")).toBe(false);
		expect(excludedHits.some((h) => h.path === "My Folder/specs/report.docx")).toBe(false);

		// Operator-only queries (type:, ext:, path:) list matching documents with score = 1.
		const typePptHits = await store.querySearchIndex("type:ppt");
		expect(typePptHits).toHaveLength(2);
		expect(typePptHits.every((h) => h.family === "ppt" && h.score === 1)).toBe(true);

		const extXlsxHits = await store.querySearchIndex("ext:xlsx");
		expect(extXlsxHits).toHaveLength(1);
		expect(extXlsxHits[0]?.path).toBe("finance/q4-budget.xlsx");

		const pathLecturesHits = await store.querySearchIndex("path:lectures vision");
		expect(pathLecturesHits).toHaveLength(2);
		expect(pathLecturesHits.every((h) => h.path.startsWith("lectures/"))).toBe(true);

		const quotedPathHits = await store.querySearchIndex('path:"my folder"');
		expect(quotedPathHits).toHaveLength(1);
		expect(quotedPathHits[0]?.path).toBe("My Folder/specs/report.docx");

		// options.family filtering & conflict handling with query type: operator.
		const optionPptHits = await store.querySearchIndex("", 50, { family: "ppt" });
		expect(optionPptHits).toHaveLength(2);
		expect(optionPptHits.every((h) => h.family === "ppt")).toBe(true);

		const optionExcelSearch = await store.querySearchIndex('"neural network"', 50, { family: "excel" });
		expect(optionExcelSearch).toHaveLength(1);
		expect(optionExcelSearch[0]?.path).toBe("finance/q4-budget.xlsx");

		expect(await store.querySearchIndex("type:ppt", 50, { family: "excel" })).toEqual([]);
		expect(await store.querySearchIndex("type:ppt", 50, { family: "ppt" })).toHaveLength(2);
		expect(await store.querySearchIndex("-draft")).toEqual([]);
	});

	it("supports VaultSearchModal family filter chips, Shift+Enter, and insert-link with editor/clipboard fallback", async () => {
		const cache = new NeOfficeCacheStore({ vaultId: "vault-modal-ux", forceMemory: true });
		await cache.putIndexRecord({
			path: "decks/roadmap.pptx",
			mtime: 100,
			size: 512,
			family: "ppt",
			title: "Product Roadmap",
			sections: [
				{
					locationLabel: "Slide 2",
					subpath: "#slide=2",
					text: "Quarterly roadmap milestones and deliverables.",
				},
			],
		});
		await cache.putIndexRecord({
			path: "docs/roadmap-spec.docx",
			mtime: 101,
			size: 512,
			family: "word",
			title: "Roadmap Spec",
			sections: [
				{
					locationLabel: "Page 1",
					subpath: "#page=1",
					text: "Detailed roadmap engineering specification.",
				},
			],
		});

		const openLinkText = vi.fn().mockResolvedValue(undefined);
		const replaceSelection = vi.fn();
		const getActiveViewOfType = vi.fn<() => { editor?: { replaceSelection?: (text: string) => void } } | null>(
			() => ({ editor: { replaceSelection } })
		);
		const clipboardWriteText = vi.fn().mockResolvedValue(undefined);
		Object.defineProperty(window.navigator, "clipboard", {
			value: { writeText: clipboardWriteText },
			configurable: true,
		});

		const app = {
			vault: { getFiles: () => [], readBinary: vi.fn() },
			workspace: { openLinkText, getActiveViewOfType },
		} as unknown as App;
		const indexer = new VaultOfficeIndexer({
			app,
			cache,
			registry: new AdapterRegistry(),
			settings: DEFAULT_SETTINGS,
		});

		const modal = new VaultSearchModal(app, cache, indexer, {
			debounceMs: 0,
			autoSyncOnOpen: false,
		});
		modal.open();

		// Filter chip bar renders all 6 chips with All initially active.
		const chips = Array.from(
			modal.contentEl.querySelectorAll<HTMLButtonElement>(".ne-vault-search-filter-chip")
		);
		expect(chips.map((c) => c.getAttribute("data-family"))).toEqual([
			"all",
			"word",
			"ppt",
			"excel",
			"hwp",
			"tiff",
		]);
		expect(chips[0]?.getAttribute("aria-pressed")).toBe("true");
		expect(chips[0]?.classList.contains("is-active")).toBe(true);

		// Clicking PowerPoint chip with empty query lists PPT docs immediately.
		const pptChip = modal.contentEl.querySelector<HTMLButtonElement>(
			'.ne-vault-search-filter-chip[data-family="ppt"]'
		);
		pptChip?.click();
		await vi.waitFor(() => {
			expect(modal.contentEl.querySelectorAll(".ne-vault-search-item")).toHaveLength(1);
		});
		expect(pptChip?.getAttribute("aria-pressed")).toBe("true");
		expect(pptChip?.classList.contains("is-active")).toBe(true);

		const hitRow = modal.contentEl.querySelector<HTMLElement>(".ne-vault-search-item");
		expect(hitRow?.tagName).toBe("DIV");
		expect(hitRow?.getAttribute("role")).toBe("option");
		expect(hitRow?.getAttribute("tabindex")).toBe("-1");
		expect(hitRow?.getAttribute("data-hit-path")).toBe("decks/roadmap.pptx");

		// Clicking insert-link button inserts into active MarkdownView editor without opening the document.
		const insertBtn = hitRow?.querySelector<HTMLButtonElement>(".ne-vault-search-insert-btn");
		expect(insertBtn).not.toBeNull();
		insertBtn?.click();
		await vi.waitFor(() => {
			expect(replaceSelection).toHaveBeenCalledWith("[[decks/roadmap.pptx#slide=2]]");
		});
		expect(openLinkText).not.toHaveBeenCalled();
		expect(clipboardWriteText).not.toHaveBeenCalled();

		// Reopening resets activeFamily back to All, and Shift+Enter inserts selected hit link into editor.
		replaceSelection.mockClear();
		modal.open();
		expect(
			modal.contentEl
				.querySelector<HTMLButtonElement>('.ne-vault-search-filter-chip[data-family="all"]')
				?.getAttribute("aria-pressed")
		).toBe("true");
		await modal.executeQuery("milestones");
		const inputEl = modal.contentEl.querySelector<HTMLInputElement>(".ne-vault-search-input");
		inputEl?.dispatchEvent(
			new KeyboardEvent("keydown", { key: "Enter", shiftKey: true, bubbles: true })
		);
		await vi.waitFor(() => {
			expect(replaceSelection).toHaveBeenCalledWith("[[decks/roadmap.pptx#slide=2]]");
		});
		expect(openLinkText).not.toHaveBeenCalled();

		// When no MarkdownView is active, insert-link falls back to copying wikilink to clipboard.
		getActiveViewOfType.mockReturnValue(null);
		modal.open();
		await modal.executeQuery("milestones");
		modal.contentEl.querySelector<HTMLButtonElement>(".ne-vault-search-insert-btn")?.click();
		await vi.waitFor(() => {
			expect(clipboardWriteText).toHaveBeenCalledWith("[[decks/roadmap.pptx#slide=2]]");
		});
		expect(openLinkText).not.toHaveBeenCalled();

		indexer.dispose();
		cache.close();
	});
});

describe("i18n en/ko/ja/zh parity & locale resolution", () => {
	beforeEach(() => {
		__setMockLanguage("en");
		__setMockApiVersion("1.16.0");
	});

	it("maintains exact key, non-empty value, and interpolation placeholder parity across all 4 locales (en, ko, ja, zh)", () => {
		const locales: readonly LocaleCode[] = ["en", "ko", "ja", "zh"];
		const enKeys = Object.keys(TRANSLATIONS.en).sort();
		const placeholderPattern = /\{(\w+)\}/g;

		for (const locale of locales) {
			const localeKeys = Object.keys(TRANSLATIONS[locale]).sort();
			expect(localeKeys).toEqual(enKeys);
		}

		for (const key of enKeys as TranslationKey[]) {
			const enVal = TRANSLATIONS.en[key];
			expect(enVal.trim().length).toBeGreaterThan(0);
			const enTokens = Array.from(enVal.matchAll(placeholderPattern), (m) => m[1]).sort();

			for (const locale of locales) {
				const val = TRANSLATIONS[locale][key];
				expect(val.trim().length).toBeGreaterThan(0);
				const tokens = Array.from(val.matchAll(placeholderPattern), (m) => m[1]).sort();
				expect(tokens).toEqual(enTokens);
			}
		}
	});

	it("resolves locale overrides and Obsidian getLanguage with safe fallback for older app versions", () => {
		expect(resolveLocale("ja-JP")).toBe("ja");
		expect(resolveLocale("zh-CN")).toBe("zh");
		expect(resolveLocale("zh-TW")).toBe("zh");
		expect(resolveLocale("ko-KR")).toBe("ko");
		expect(resolveLocale("fr")).toBe("en");

		__setMockLanguage("ko");
		expect(resolveLocale()).toBe("ko");
		expect(t("toolbar.smartDarkMode")).toBe("스마트 다크 모드");

		__setMockLanguage("ko-KR");
		expect(resolveLocale()).toBe("ko");

		__setMockLanguage("ja-JP");
		expect(resolveLocale()).toBe("ja");

		__setMockLanguage("zh-CN");
		expect(resolveLocale()).toBe("zh");

		__setMockLanguage("fr");
		expect(resolveLocale()).toBe("en");

		__setMockLanguage("ko");
		__setMockApiVersion("1.5.0");
		expect(resolveLocale()).toBe("en");

		expect(t("password.description", { name: "secret.docx" }, "en")).toBe(
			'Enter the password to open "secret.docx".'
		);
		expect(t("password.description", { name: "secret.docx" }, "ko")).toBe(
			'"secret.docx" 문서를 열려면 비밀번호를 입력하세요.'
		);
	});

	it("dynamically localizes format-session keys when Obsidian language changes and restores cleanly", () => {
		try {
			__setMockLanguage("ko");
			expect(t("ppt.copyPng")).toBe("PNG 복사");
			expect(t("excel.filterPlaceholder")).toBe("행 필터...");
			expect(t("word.commentsCount", { count: 2 })).toBe("주석 (2)");
			expect(t("hwp.copyTable")).toBe("표 복사");
			expect(t("tiff.copyPageImage")).toBe("페이지 이미지 복사");
		} finally {
			__setMockLanguage("en");
		}
		expect(resolveLocale()).toBe("en");
		expect(t("ppt.copyPng")).toBe("Copy PNG");
	});
});

describe("AdapterRegistry, settings normalization & custom errors", () => {
	it("registers, resolves, and unregisters format adapters cleanly", () => {
		const registry = new AdapterRegistry();
		const mockSession: FormatRenderSession = {
			family: "word",
			getOutline: () => [],
			navigateTo: () => false,
			search: () => [],
			highlightMatch: () => {},
			clearSearch: () => {},
			toMarkdown: () => "",
			destroy: () => {},
		};
		const wordAdapter: FormatRendererAdapter = {
			id: "word-adapter",
			family: "word",
			extensions: ["docx", "doc"],
			render: () => Promise.resolve(mockSession),
		};

		registry.registerFormatAdapter(wordAdapter);
		expect(registry.hasAdapterForExtension("docx")).toBe(true);
		expect(registry.getAdapterForExtension("folder/report.DOCX")?.id).toBe("word-adapter");
		expect(registry.getRegisteredExtensions()).toEqual(["docx", "doc"]);

		registry.unregisterFormatAdapter("word-adapter");
		expect(registry.hasAdapterForExtension("docx")).toBe(false);
	});

	it("normalizes settings and companion note folder paths", () => {
		expect(DEFAULT_SETTINGS.defaultThemeMode).toBe("original");
		expect(DEFAULT_SETTINGS.defaultWordLayout).toBe("page");
		expect(sanitizeCompanionNoteFolder("  /Notes\\Office/  ")).toBe("Notes/Office");
		expect(sanitizeCompanionNoteFolder("   ")).toBe("");

		const merged = mergeSettings({
			defaultThemeMode: "smart-dark",
			companionNoteFolder: "\\Attachments//Notes/",
		});
		expect(merged.defaultThemeMode).toBe("smart-dark");
		expect(merged.companionNoteFolder).toBe("Attachments/Notes");
		expect(merged.enableWord).toBe(true);
	});

	it("preserves prototype chain and metadata on custom error classes", () => {
		const pwErr = new PasswordRequiredError("docx", "incorrect");
		expect(pwErr).toBeInstanceOf(Error);
		expect(pwErr).toBeInstanceOf(PasswordRequiredError);
		expect(pwErr.format).toBe("docx");
		expect(pwErr.reason).toBe("incorrect");

		const structErr = new UnsupportedStructureError("Unsupported chart", "pptx", "3d-chart");
		expect(structErr).toBeInstanceOf(UnsupportedStructureError);
		expect(structErr.detail).toBe("3d-chart");

		const corruptErr = new CorruptedDocumentError("Bad ZIP header", "xlsx");
		expect(corruptErr).toBeInstanceOf(CorruptedDocumentError);
		expect(corruptErr.format).toBe("xlsx");
	});

	it("passes PPT rail and equations bar preferences through NeOfficeFileView and persists toggles", async () => {
		const makeElement = (tag: string) => {
			const el = document.createElement(tag);
			const createEl = (childTag: string, options: { cls?: string; text?: string }) => {
				const child = makeElement(childTag);
				child.className = options.cls ?? "";
				child.textContent = options.text ?? "";
				el.appendChild(child);
				return child;
			};
			return Object.assign(el, {
				empty: () => el.replaceChildren(),
				createEl,
				createDiv: (options: { cls?: string }) => createEl("div", options),
			});
		};
		const stage = makeElement("div");
		const registry = new AdapterRegistry();
		const saveSettings = vi.fn().mockResolvedValue(undefined);
		const settings = mergeSettings({ pptShowThumbnails: false, pptShowEquationsBar: true });
		const mockSession: FormatRenderSession = {
			family: "ppt",
			getOutline: () => [],
			navigateTo: () => false,
			search: () => [],
			highlightMatch: () => {},
			clearSearch: () => {},
			toMarkdown: () => "",
			destroy: () => {},
		};
		const render = vi.fn().mockResolvedValue(mockSession);
		registry.registerFormatAdapter({ id: "ppt", family: "ppt", extensions: ["pptx"], render });

		const file = { name: "deck.pptx", path: "decks/deck.pptx", extension: "pptx" } as TFile;
		const view = new NeOfficeFileView({} as WorkspaceLeaf, {
			registry,
			settings,
			saveSettings,
		} as unknown as NeOfficeViewerPlugin);
		Object.assign(view, {
			stageEl: stage,
			file,
			app: { vault: { readBinary: () => Promise.resolve(new ArrayBuffer(0)) } },
		});

		await view.onLoadFile(file);
		expect(render).toHaveBeenCalledTimes(1);
		const renderCtx = render.mock.calls[0]?.[0] as {
			initialPptRailVisible?: boolean;
			initialPptEquationsBarVisible?: boolean;
			onPptRailToggle?: (visible: boolean) => void;
			onPptEquationsBarToggle?: (visible: boolean) => void;
		};
		expect(renderCtx.initialPptRailVisible).toBe(false);
		expect(renderCtx.initialPptEquationsBarVisible).toBe(true);

		renderCtx.onPptRailToggle?.(true);
		expect(settings.pptShowThumbnails).toBe(true);
		expect(saveSettings).toHaveBeenCalledTimes(1);

		renderCtx.onPptEquationsBarToggle?.(false);
		expect(settings.pptShowEquationsBar).toBe(false);
		expect(saveSettings).toHaveBeenCalledTimes(2);
	});
});

describe("SharedDocumentCache & buffer fingerprinting", () => {
	function createDeferred<T>() {
		let resolve!: (value: T) => void;
		let reject!: (reason?: unknown) => void;
		const promise = new Promise<T>((res, rej) => {
			resolve = res;
			reject = rej;
		});
		return { promise, resolve, reject };
	}

	it("deduplicates concurrent acquire() calls and keeps entry warm after last release", async () => {
		const dispose = vi.fn();
		const cache = new SharedDocumentCache<{ id: string }>({ maxIdleEntries: 2, dispose });
		const deferred = createDeferred<{ id: string }>();
		const loader = vi.fn(() => deferred.promise);

		const p1 = cache.acquire("xlsx|a.xlsx|fp1", "a.xlsx", loader);
		const p2 = cache.acquire("xlsx|a.xlsx|fp1", "a.xlsx", loader);
		expect(loader).toHaveBeenCalledTimes(1);

		const docValue = { id: "doc-1" };
		deferred.resolve(docValue);

		const [lease1, lease2] = await Promise.all([p1, p2]);
		expect(lease1.value).toBe(docValue);
		expect(lease2.value).toBe(docValue);
		expect(lease1.cacheHit).toBe(false);
		expect(lease2.cacheHit).toBe(true);
		expect(cache.size).toBe(1);

		lease1.release();
		// Duplicate release on the same lease must be a no-op.
		lease1.release();
		expect(dispose).not.toHaveBeenCalled();
		expect(cache.size).toBe(1);

		lease2.release();
		// Entry stays warm in idle LRU without disposal.
		expect(dispose).not.toHaveBeenCalled();
		expect(cache.size).toBe(1);

		const lease3 = await cache.acquire("xlsx|a.xlsx|fp1", "a.xlsx", loader);
		expect(loader).toHaveBeenCalledTimes(1);
		expect(lease3.value).toBe(docValue);
		expect(lease3.cacheHit).toBe(true);
		lease3.release();
		cache.clear();
	});

	it("evicts and disposes the oldest idle entry only when idle count exceeds maxIdleEntries", async () => {
		const dispose = vi.fn();
		const cache = new SharedDocumentCache<{ id: string }>({ maxIdleEntries: 2, dispose });

		const a = await cache.acquire("kA", "a.xlsx", () => Promise.resolve({ id: "A" }));
		const b = await cache.acquire("kB", "b.xlsx", () => Promise.resolve({ id: "B" }));
		a.release();
		b.release();
		expect(dispose).not.toHaveBeenCalled();
		expect(cache.size).toBe(2);

		// Touch A so B becomes the least-recently-released idle entry.
		const aAgain = await cache.acquire("kA", "a.xlsx", () => Promise.resolve({ id: "A-dup" }));
		expect(aAgain.cacheHit).toBe(true);
		expect(aAgain.value.id).toBe("A");
		aAgain.release();

		// Acquire C; while C is active, only 2 entries (A, B) are idle so nothing is evicted yet.
		const c = await cache.acquire("kC", "c.xlsx", () => Promise.resolve({ id: "C" }));
		expect(dispose).not.toHaveBeenCalled();
		expect(cache.size).toBe(3);

		// Releasing C brings idle count to 3 > maxIdleEntries (2), evicting oldest idle entry B.
		c.release();
		expect(dispose).toHaveBeenCalledTimes(1);
		expect(dispose).toHaveBeenCalledWith({ id: "B" });
		expect(cache.size).toBe(2);

		// A and C remain warm in cache while B was evicted.
		const checkA = await cache.acquire("kA", "a.xlsx", () => Promise.resolve({ id: "A-reloaded" }));
		const checkC = await cache.acquire("kC", "c.xlsx", () => Promise.resolve({ id: "C-reloaded" }));
		expect(checkA.cacheHit).toBe(true);
		expect(checkC.cacheHit).toBe(true);
		checkA.release();
		checkC.release();
		cache.clear();
	});

	it("invalidateByPath() disposes idle entries immediately and defers active entry disposal until last release", async () => {
		const dispose = vi.fn();
		const cache = new SharedDocumentCache<{ id: string }>({ maxIdleEntries: 4, dispose });

		const idleLease = await cache.acquire("kIdle", "docs/idle.xlsx", () => Promise.resolve({ id: "idle" }));
		const otherLease = await cache.acquire("kOther", "docs/other.xlsx", () => Promise.resolve({ id: "other" }));
		idleLease.release();
		otherLease.release();

		cache.invalidateByPath("docs/idle.xlsx");
		expect(dispose).toHaveBeenCalledTimes(1);
		expect(dispose).toHaveBeenCalledWith({ id: "idle" });
		expect(cache.size).toBe(1);

		const active1 = await cache.acquire("kActive", "docs/active.xlsx", () => Promise.resolve({ id: "active-v1" }));
		const active2 = await cache.acquire("kActive", "docs/active.xlsx", () => Promise.resolve({ id: "active-unused" }));
		expect(active2.cacheHit).toBe(true);
		expect(active2.value).toBe(active1.value);

		cache.invalidateByPath("docs/active.xlsx");
		// Active entry is removed from cache map but not disposed while leases are held.
		expect(dispose).toHaveBeenCalledTimes(1);
		expect(cache.size).toBe(1);

		// Re-acquiring the same key after invalidation loads a fresh instance.
		const fresh = await cache.acquire("kActive", "docs/active.xlsx", () => Promise.resolve({ id: "active-v2" }));
		expect(fresh.cacheHit).toBe(false);
		expect(fresh.value.id).toBe("active-v2");

		active1.release();
		expect(dispose).toHaveBeenCalledTimes(1);

		active2.release();
		expect(dispose).toHaveBeenCalledTimes(2);
		expect(dispose).toHaveBeenLastCalledWith({ id: "active-v1" });

		fresh.release();
		cache.clear();
	});

	it("handles mid-flight invalidateByPath() across 2 concurrent waiters without caching and disposes once after both release", async () => {
		const dispose = vi.fn();
		const cache = new SharedDocumentCache<{ id: string }>({ maxIdleEntries: 3, dispose });
		const inflight = createDeferred<{ id: string }>();
		const loader = vi
			.fn<() => Promise<{ id: string }>>()
			.mockImplementationOnce(() => inflight.promise)
			.mockImplementationOnce(() => Promise.resolve({ id: "fresh-v2" }));

		const waiter1 = cache.acquire("pptx|deck.pptx|fp", "deck.pptx", loader);
		const waiter2 = cache.acquire("pptx|deck.pptx|fp", "deck.pptx", loader);
		expect(loader).toHaveBeenCalledTimes(1);

		// Invalidate while both concurrent callers await the same in-flight promise.
		cache.invalidateByPath("deck.pptx");

		const staleValue = { id: "stale-v1" };
		inflight.resolve(staleValue);

		const [lease1, lease2] = await Promise.all([waiter1, waiter2]);
		expect(lease1.value).toBe(staleValue);
		expect(lease2.value).toBe(staleValue);
		expect(lease1.cacheHit).toBe(false);
		expect(lease2.cacheHit).toBe(false);
		expect(cache.size).toBe(0);
		expect(dispose).not.toHaveBeenCalled();

		// Subsequent acquire loads fresh data rather than reusing the invalidated result.
		const freshLease = await cache.acquire("pptx|deck.pptx|fp", "deck.pptx", loader);
		expect(loader).toHaveBeenCalledTimes(2);
		expect(freshLease.value.id).toBe("fresh-v2");
		expect(cache.size).toBe(1);

		lease1.release();
		expect(dispose).not.toHaveBeenCalled();

		lease2.release();
		expect(dispose).toHaveBeenCalledTimes(1);
		expect(dispose).toHaveBeenCalledWith(staleValue);

		freshLease.release();
		cache.clear();
	});

	it("bypasses cache when cacheable is false and disposes immediately on release()", async () => {
		const dispose = vi.fn();
		const cache = new SharedDocumentCache<{ id: number }>({ maxIdleEntries: 3, dispose });
		let seq = 0;
		const loader = vi.fn(() => Promise.resolve({ id: ++seq }));

		const lease1 = await cache.acquire("xlsx|secret.xlsx|fp", "secret.xlsx", loader, false);
		const lease2 = await cache.acquire("xlsx|secret.xlsx|fp", "secret.xlsx", loader, false);
		expect(loader).toHaveBeenCalledTimes(2);
		expect(lease1.cacheHit).toBe(false);
		expect(lease2.cacheHit).toBe(false);
		expect(lease1.value).not.toBe(lease2.value);
		expect(cache.size).toBe(0);

		lease1.release();
		lease1.release();
		expect(dispose).toHaveBeenCalledTimes(1);
		expect(dispose).toHaveBeenCalledWith(lease1.value);

		lease2.release();
		expect(dispose).toHaveBeenCalledTimes(2);
		expect(dispose).toHaveBeenLastCalledWith(lease2.value);
	});

	it("invalidates by path and clears all registered caches via global helpers", async () => {
		const dispose1 = vi.fn();
		const dispose2 = vi.fn();
		const cache1 = new SharedDocumentCache<{ id: string }>({ maxIdleEntries: 3, dispose: dispose1 });
		const cache2 = new SharedDocumentCache<{ id: string }>({ maxIdleEntries: 3, dispose: dispose2 });

		const l1 = await cache1.acquire("k1", "shared/a.docx", () => Promise.resolve({ id: "c1-a" }));
		const l2 = await cache2.acquire("k2", "shared/a.docx", () => Promise.resolve({ id: "c2-a" }));
		const l3 = await cache1.acquire("k3", "shared/b.docx", () => Promise.resolve({ id: "c1-b" }));
		const active = await cache2.acquire("k4", "shared/c.docx", () => Promise.resolve({ id: "c2-c" }));
		l1.release();
		l2.release();
		l3.release();

		invalidateSharedDocumentCachesByPath("shared/a.docx");
		expect(dispose1).toHaveBeenCalledWith({ id: "c1-a" });
		expect(dispose2).toHaveBeenCalledWith({ id: "c2-a" });
		expect(cache1.size).toBe(1);
		expect(cache2.size).toBe(1);

		clearAllSharedDocumentCaches();
		expect(cache1.size).toBe(0);
		expect(cache2.size).toBe(0);
		expect(dispose1).toHaveBeenCalledWith({ id: "c1-b" });
		expect(dispose2).toHaveBeenCalledTimes(1);

		active.release();
		expect(dispose2).toHaveBeenCalledTimes(2);
		expect(dispose2).toHaveBeenLastCalledWith({ id: "c2-c" });
	});

	it("computes deterministic buffer fingerprints for small and large buffers and detects byte edits", () => {
		// Small buffer (< 64 KiB)
		const smallA = new Uint8Array(1024);
		for (let i = 0; i < smallA.length; i += 1) smallA[i] = (i * 31) & 0xff;
		const smallCopy = smallA.slice();
		const fpSmallA = computeBufferFingerprint(smallA);
		expect(fpSmallA).toBe(computeBufferFingerprint(smallCopy.buffer));

		const smallEdited = smallA.slice();
		smallEdited[512] = (smallEdited[512] ?? 0) ^ 0x01;
		expect(computeBufferFingerprint(smallEdited)).not.toBe(fpSmallA);

		const smallShorter = smallA.slice(0, 1023);
		expect(computeBufferFingerprint(smallShorter)).not.toBe(fpSmallA);

		// Large buffer (> 128 KiB)
		const largeSize = 200 * 1024;
		const largeA = new Uint8Array(largeSize);
		for (let i = 0; i < largeSize; i += 1) largeA[i] = (i * 17 + 3) & 0xff;
		const fpLargeA = computeBufferFingerprint(largeA);
		expect(fpLargeA).toBe(computeBufferFingerprint(largeA.slice().buffer));

		const largeEditHead = largeA.slice();
		largeEditHead[42] = (largeEditHead[42] ?? 0) ^ 0xff;
		expect(computeBufferFingerprint(largeEditHead)).not.toBe(fpLargeA);

		const largeEditMid = largeA.slice();
		largeEditMid[largeSize >>> 1] = (largeEditMid[largeSize >>> 1] ?? 0) ^ 0xff;
		expect(computeBufferFingerprint(largeEditMid)).not.toBe(fpLargeA);

		const largeEditTail = largeA.slice();
		largeEditTail[largeSize - 17] = (largeEditTail[largeSize - 17] ?? 0) ^ 0xff;
		expect(computeBufferFingerprint(largeEditTail)).not.toBe(fpLargeA);

		// Cache key normalizes extension case and isolates paths/contents
		expect(buildDocumentCacheKey("XLSX", "sheets/q1.xlsx", smallA)).toBe(
			buildDocumentCacheKey("xlsx", "sheets/q1.xlsx", smallCopy.buffer)
		);
		expect(buildDocumentCacheKey("xlsx", "sheets/q1.xlsx", smallA)).not.toBe(
			buildDocumentCacheKey("xlsx", "sheets/q2.xlsx", smallA)
		);
		expect(buildDocumentCacheKey("xlsx", "sheets/q1.xlsx", smallA)).not.toBe(
			buildDocumentCacheKey("xlsx", "sheets/q1.xlsx", smallEdited)
		);
	});

	it("retains idle entries within maxIdleBytes and exposes accurate idleBytes and totalBytes", async () => {
		const dispose = vi.fn();
		const cache = new SharedDocumentCache<{ id: string; bytes: number }>({
			maxIdleEntries: 5,
			maxIdleBytes: 1000,
			estimateBytes: (entry) => entry.bytes,
			dispose,
		});

		// Max of estimateBytes(value) and caller-supplied estimatedBytes is stored.
		const a = await cache.acquire("kA", "a.docx", () => Promise.resolve({ id: "A", bytes: 300 }), true, 200);
		const b = await cache.acquire("kB", "b.docx", () => Promise.resolve({ id: "B", bytes: 250 }), true, 400);

		expect(cache.totalBytes).toBe(700);
		expect(cache.idleBytes).toBe(0);

		a.release();
		expect(cache.totalBytes).toBe(700);
		expect(cache.idleBytes).toBe(300);

		b.release();
		expect(cache.totalBytes).toBe(700);
		expect(cache.idleBytes).toBe(700);
		expect(cache.size).toBe(2);
		expect(dispose).not.toHaveBeenCalled();

		cache.clear();
		expect(cache.idleBytes).toBe(0);
		expect(cache.totalBytes).toBe(0);
	});

	it("evicts LRU idle entries when idleBytes exceeds maxIdleBytes even below maxIdleEntries", async () => {
		const dispose = vi.fn();
		const cache = new SharedDocumentCache<{ id: string; bytes: number }>({
			maxIdleEntries: 10,
			maxIdleBytes: 1000,
			estimateBytes: (entry) => entry.bytes,
			dispose,
		});

		const a = await cache.acquire("kA", "a.pptx", () => Promise.resolve({ id: "A", bytes: 400 }));
		const b = await cache.acquire("kB", "b.pptx", () => Promise.resolve({ id: "B", bytes: 400 }));
		a.release();
		b.release();

		// Re-touch A so B is now the oldest idle entry.
		const aTouch = await cache.acquire("kA", "a.pptx", () => Promise.resolve({ id: "A-dup", bytes: 400 }));
		expect(aTouch.cacheHit).toBe(true);
		aTouch.release();

		// Acquiring and releasing C (500B) brings idleBytes to 1300 > 1000 while idleCount (3) < maxIdleEntries (10).
		const c = await cache.acquire("kC", "c.pptx", () => Promise.resolve({ id: "C", bytes: 500 }));
		expect(cache.totalBytes).toBe(1300);
		expect(cache.idleBytes).toBe(800);
		expect(dispose).not.toHaveBeenCalled();

		c.release();
		// Evicts B (400B) -> remaining A (400B) + C (500B) = 900B <= 1000B.
		expect(dispose).toHaveBeenCalledTimes(1);
		expect(dispose).toHaveBeenCalledWith({ id: "B", bytes: 400 });
		expect(cache.size).toBe(2);
		expect(cache.idleBytes).toBe(900);
		expect(cache.totalBytes).toBe(900);

		const checkA = await cache.acquire("kA", "a.pptx", () => Promise.resolve({ id: "A-new", bytes: 400 }));
		const checkC = await cache.acquire("kC", "c.pptx", () => Promise.resolve({ id: "C-new", bytes: 500 }));
		expect(checkA.cacheHit).toBe(true);
		expect(checkC.cacheHit).toBe(true);
		checkA.release();
		checkC.release();
		cache.clear();
	});

	it("never evicts active entries above maxIdleBytes and immediately disposes an oversized entry on last release", async () => {
		const dispose = vi.fn();
		const cache = new SharedDocumentCache<{ id: string; bytes: number }>({
			maxIdleEntries: 5,
			maxIdleBytes: 1000,
			estimateBytes: (entry) => entry.bytes,
			dispose,
		});

		const warm = await cache.acquire("kWarm", "warm.xlsx", () => Promise.resolve({ id: "warm", bytes: 300 }));
		warm.release();
		expect(cache.idleBytes).toBe(300);

		const huge1 = await cache.acquire("kHuge", "huge.pptx", () => Promise.resolve({ id: "huge", bytes: 2500 }));
		const huge2 = await cache.acquire("kHuge", "huge.pptx", () => Promise.resolve({ id: "huge-dup", bytes: 2500 }));
		expect(huge2.cacheHit).toBe(true);
		expect(cache.totalBytes).toBe(2800);
		expect(cache.idleBytes).toBe(300);
		expect(dispose).not.toHaveBeenCalled();

		// First release still leaves one active lease; huge entry must remain intact.
		huge1.release();
		expect(dispose).not.toHaveBeenCalled();
		expect(cache.totalBytes).toBe(2800);
		expect(cache.idleBytes).toBe(300);

		// Last release immediately evicts and disposes the oversized entry without evicting the warm within-budget entry.
		huge2.release();
		expect(dispose).toHaveBeenCalledTimes(1);
		expect(dispose).toHaveBeenCalledWith({ id: "huge", bytes: 2500 });
		expect(cache.size).toBe(1);
		expect(cache.idleBytes).toBe(300);
		expect(cache.totalBytes).toBe(300);

		const warmCheck = await cache.acquire("kWarm", "warm.xlsx", () => Promise.resolve({ id: "warm-new", bytes: 300 }));
		expect(warmCheck.cacheHit).toBe(true);
		warmCheck.release();
		cache.clear();
	});
});

describe("VaultOfficeIndexer oversized-file guard & main-thread yield", () => {
	it("skips oversized files without readBinary, caches their signature, removes stale records, and indexes smaller files", async () => {
		expect(DEFAULT_INDEX_MAX_FILE_BYTES).toBe(40 * 1024 * 1024);

		const smallFile = {
			path: "docs/small.docx",
			name: "small.docx",
			extension: "docx",
			stat: { mtime: 100, ctime: 100, size: 500 },
		} as TFile;
		const oversizedFile = {
			path: "decks/huge.pptx",
			name: "huge.pptx",
			extension: "pptx",
			stat: { mtime: 200, ctime: 200, size: 5000 },
		} as TFile;
		const files: TFile[] = [smallFile, oversizedFile];

		const readBinary = vi.fn((file: TFile) => Promise.resolve(new ArrayBuffer(file.stat.size)));
		const app = {
			vault: {
				getFiles: () => files,
				readBinary,
			},
		} as unknown as App;

		const extractWord = vi.fn(
			(_data: ArrayBuffer, filePath: string, _ext: OfficeExtension, mtime: number, size: number) =>
				Promise.resolve<IndexedDocumentRecord>({
					path: filePath,
					mtime,
					size,
					family: "word",
					title: "Small Doc",
					sections: [{ locationLabel: "Page 1", subpath: "#page=1", text: "Small content" }],
				})
		);
		const extractPpt = vi.fn(
			(_data: ArrayBuffer, filePath: string, _ext: OfficeExtension, mtime: number, size: number) =>
				Promise.resolve<IndexedDocumentRecord>({
					path: filePath,
					mtime,
					size,
					family: "ppt",
					title: "Huge Deck",
					sections: [{ locationLabel: "Slide 1", subpath: "#slide=1", text: "Deck content" }],
				})
		);

		const registry = new AdapterRegistry();
		registry.registerFormatAdapter({
			id: "word",
			family: "word",
			extensions: ["docx"],
			render: () => Promise.reject(new Error("unused")),
			extractIndexData: extractWord,
		});
		registry.registerFormatAdapter({
			id: "ppt",
			family: "ppt",
			extensions: ["pptx"],
			render: () => Promise.reject(new Error("unused")),
			extractIndexData: extractPpt,
		});

		const cache = new NeOfficeCacheStore({ vaultId: "indexer-oversized-test", forceMemory: true });
		// Seed a stale record for the now-oversized file to verify it gets purged.
		await cache.putIndexRecord({
			path: oversizedFile.path,
			mtime: 150,
			size: 800,
			family: "ppt",
			title: "Old Small Deck",
			sections: [{ locationLabel: "Slide 1", subpath: "#slide=1", text: "Stale text" }],
		});

		const indexer = new VaultOfficeIndexer({ app, registry, cache, settings: DEFAULT_SETTINGS });
		const progressPaths: string[] = [];

		const pass1 = await indexer.syncVaultIndex({
			maxFileSizeBytes: 1024,
			yieldBetweenFiles: false,
			onProgress: (p) => {
				if (p.currentPath) progressPaths.push(p.currentPath);
			},
		});

		expect(pass1).toEqual({
			totalFiles: 2,
			indexedCount: 1,
			skippedCachedCount: 0,
			skippedFailedCount: 0,
			skippedOversizedCount: 1,
			removedCount: 1,
		});
		expect(readBinary).toHaveBeenCalledTimes(1);
		expect(readBinary).toHaveBeenCalledWith(smallFile);
		expect(extractWord).toHaveBeenCalledTimes(1);
		expect(extractPpt).not.toHaveBeenCalled();
		expect(progressPaths).toEqual(["docs/small.docx", "decks/huge.pptx"]);
		expect(await cache.getIndexRecord(smallFile.path)).not.toBeNull();
		expect(await cache.getIndexRecord(oversizedFile.path)).toBeNull();

		// Second sync with unchanged signatures counts both the indexed file and cached oversized file as cached.
		readBinary.mockClear();
		const pass2 = await indexer.syncVaultIndex({
			maxFileSizeBytes: 1024,
			yieldBetweenFiles: false,
		});
		expect(pass2).toEqual({
			totalFiles: 2,
			indexedCount: 0,
			skippedCachedCount: 2,
			skippedFailedCount: 0,
			skippedOversizedCount: 0,
			removedCount: 0,
		});
		expect(readBinary).not.toHaveBeenCalled();

		// Disabling the guard with Infinity + forceReindex allows indexing the large file.
		const pass3 = await indexer.syncVaultIndex({
			maxFileSizeBytes: Infinity,
			forceReindex: true,
			yieldBetweenFiles: false,
		});
		expect(pass3.indexedCount).toBe(2);
		expect(pass3.skippedOversizedCount).toBe(0);
		expect(readBinary).toHaveBeenCalledTimes(2);
		expect(extractPpt).toHaveBeenCalledTimes(1);

		indexer.dispose();
		cache.close();
	});

	it("sanitizes maxIndexFileSizeMB setting and applies it dynamically in VaultOfficeIndexer (including 0 = unlimited)", async () => {
		expect(DEFAULT_SETTINGS.maxIndexFileSizeMB).toBe(DEFAULT_MAX_INDEX_FILE_SIZE_MB);
		expect(sanitizeMaxIndexFileSizeMB(undefined)).toBe(40);
		expect(sanitizeMaxIndexFileSizeMB("")).toBe(40);
		expect(sanitizeMaxIndexFileSizeMB(-5)).toBe(40);
		expect(sanitizeMaxIndexFileSizeMB(Number.NaN)).toBe(40);
		expect(sanitizeMaxIndexFileSizeMB("0")).toBe(0);
		expect(sanitizeMaxIndexFileSizeMB(0)).toBe(0);
		expect(sanitizeMaxIndexFileSizeMB("75.6")).toBe(76);
		expect(sanitizeMaxIndexFileSizeMB(999_999)).toBe(MAX_INDEX_FILE_SIZE_MB_LIMIT);

		expect(resolveMaxIndexFileSizeBytes({ maxIndexFileSizeMB: 40 })).toBe(40 * 1024 * 1024);
		expect(resolveMaxIndexFileSizeBytes({ maxIndexFileSizeMB: 0 })).toBe(Infinity);
		expect(mergeSettings({ maxIndexFileSizeMB: 120 }).maxIndexFileSizeMB).toBe(120);
		expect(mergeSettings({ maxIndexFileSizeMB: -10 }).maxIndexFileSizeMB).toBe(40);

		// Verify NeOfficeSettingTab exposes declarative control & persists sanitized updates
		const saveSettings = vi.fn(() => Promise.resolve());
		const settings = mergeSettings({ maxIndexFileSizeMB: 1 });
		const host = {
			settings,
			saveSettings,
			clearCache: vi.fn(() => Promise.resolve()),
		} as unknown as NeOfficeSettingsHost;
		const tab = new NeOfficeSettingTab({} as App, host);
		const defs = tab.getSettingDefinitions();
		const searchGroup = defs.find((d) => "type" in d && d.type === "group" && d.heading === t("settings.sectionSearch"));
		const searchItems = searchGroup && "items" in searchGroup ? searchGroup.items ?? [] : [];
		const sizeDef = searchItems.find(
			(item) => "control" in item && item.control !== undefined && item.control.key === "maxIndexFileSizeMB"
		);
		expect(sizeDef && "control" in sizeDef && sizeDef.control?.type).toBe("number");
		expect(tab.getControlValue("maxIndexFileSizeMB")).toBe(1);
		await tab.setControlValue("maxIndexFileSizeMB", 128);
		expect(settings.maxIndexFileSizeMB).toBe(128);
		expect(saveSettings).toHaveBeenCalledTimes(1);
		await tab.setControlValue("maxIndexFileSizeMB", 0);
		expect(settings.maxIndexFileSizeMB).toBe(0);

		// Verify VaultOfficeIndexer honors live settings.maxIndexFileSizeMB and re-indexes once raised without forceReindex
		const mediumFile = {
			path: "decks/medium.pptx",
			name: "medium.pptx",
			extension: "pptx",
			stat: { mtime: 300, ctime: 300, size: 3 * 1024 * 1024 },
		} as TFile;
		const readBinary = vi.fn(() => Promise.resolve(new ArrayBuffer(16)));
		const app = { vault: { getFiles: () => [mediumFile], readBinary } } as unknown as App;
		const registry = new AdapterRegistry();
		registry.registerFormatAdapter({
			id: "ppt",
			family: "ppt",
			extensions: ["pptx"],
			render: () => Promise.reject(new Error("unused")),
			extractIndexData: (_data, filePath, _ext, mtime, size) =>
				Promise.resolve<IndexedDocumentRecord>({
					path: filePath,
					mtime,
					size,
					family: "ppt",
					title: "Medium Deck",
					sections: [{ locationLabel: "Slide 1", subpath: "#slide=1", text: "Hello" }],
				}),
		});
		const cache = new NeOfficeCacheStore({ vaultId: "indexer-setting-limit-test", forceMemory: true });
		settings.maxIndexFileSizeMB = 1; // 1 MiB limit -> skips 3 MiB file
		const indexer = new VaultOfficeIndexer({ app, registry, cache, settings });

		const run1 = await indexer.syncVaultIndex({ yieldBetweenFiles: false });
		expect(run1.indexedCount).toBe(0);
		expect(run1.skippedOversizedCount).toBe(1);
		expect(readBinary).not.toHaveBeenCalled();

		// Lowering or keeping the limit stays skipped cleanly as cached
		const run2 = await indexer.syncVaultIndex({ yieldBetweenFiles: false });
		expect(run2.skippedCachedCount).toBe(1);
		expect(readBinary).not.toHaveBeenCalled();

		// Raising the limit in settings above 3 MiB (or setting 0 = unlimited) automatically picks it up without forceReindex
		settings.maxIndexFileSizeMB = 0;
		const run3 = await indexer.syncVaultIndex({ yieldBetweenFiles: false });
		expect(run3.indexedCount).toBe(1);
		expect(run3.skippedOversizedCount).toBe(0);
		expect(readBinary).toHaveBeenCalledTimes(1);

		indexer.dispose();
		cache.close();
	});

	it("yieldToMainThread() resolves cleanly both with and without globalThis.scheduler.yield", async () => {
		const schedulerYield = vi.fn(() => Promise.resolve());
		vi.stubGlobal("scheduler", { yield: schedulerYield });
		try {
			await expect(yieldToMainThread()).resolves.toBeUndefined();
			expect(schedulerYield).toHaveBeenCalledTimes(1);
		} finally {
			vi.unstubAllGlobals();
		}

		vi.stubGlobal("scheduler", undefined);
		try {
			await expect(yieldToMainThread()).resolves.toBeUndefined();
		} finally {
			vi.unstubAllGlobals();
		}
	});
});

describe("Wave 3A: per-document state memory, rememberDocumentState setting & companion split/quote append", () => {
	function makeMockTFile(rawPath: string): TFile {
		const normalized = rawPath.replace(/\\/g, "/").replace(/^\/+/, "");
		const slashIdx = normalized.lastIndexOf("/");
		const folderPath = slashIdx >= 0 ? normalized.slice(0, slashIdx) : "";
		const name = slashIdx >= 0 ? normalized.slice(slashIdx + 1) : normalized;
		const dotIdx = name.lastIndexOf(".");
		const file = new TFile();
		file.path = normalized;
		file.name = name;
		file.basename = dotIdx > 0 ? name.slice(0, dotIdx) : name;
		file.extension = dotIdx > 0 ? name.slice(dotIdx + 1) : "";
		file.stat = { ctime: 1000, mtime: 1000, size: 128 };
		file.parent = { path: folderPath } as TFile["parent"];
		return file;
	}

	it("stores, retrieves, updates, deletes, clears, and LRU-caps per-document state entries (500 cap + clearAll)", async () => {
		expect(DEFAULT_MAX_DOC_STATE_ENTRIES).toBe(500);
		const store = new NeOfficeCacheStore({ vaultId: "doc-state-basic", forceMemory: true });

		expect(await store.getDocState("decks/missing.pptx")).toBeNull();

		await store.setDocState({
			path: "decks/intro.pptx",
			subpath: "#slide=4",
			zoom: 1.25,
			themeMode: "smart-dark",
		});
		const saved = await store.getDocState("decks/intro.pptx");
		expect(saved).not.toBeNull();
		expect(saved?.path).toBe("decks/intro.pptx");
		expect(saved?.subpath).toBe("#slide=4");
		expect(saved?.zoom).toBe(1.25);
		expect(saved?.themeMode).toBe("smart-dark");
		expect(typeof saved?.updatedAt).toBe("number");

		// Mutating returned object does not corrupt stored state.
		if (saved) saved.subpath = "#slide=99";
		expect((await store.getDocState("decks/intro.pptx"))?.subpath).toBe("#slide=4");

		await store.setDocState({
			path: "sheets/q1.xlsx",
			subpath: "#Summary",
			zoom: 0.9,
			themeMode: "original",
		});
		await store.deleteDocState("decks/intro.pptx");
		expect(await store.getDocState("decks/intro.pptx")).toBeNull();
		expect((await store.getDocState("sheets/q1.xlsx"))?.subpath).toBe("#Summary");

		await store.clearDocStates();
		expect(await store.getDocState("sheets/q1.xlsx")).toBeNull();

		// clearAll() also clears doc states alongside parsed cache and search index.
		await store.setDocState({ path: "docs/spec.docx", subpath: "#page=3" });
		await store.setParsed("docs/spec.docx", 1, 100, { html: "ok" }, 50);
		await store.clearAll();
		expect(await store.getDocState("docs/spec.docx")).toBeNull();
		expect(await store.getParsed("docs/spec.docx", 1, 100)).toBeNull();

		// Default 500-entry cap evicts oldest updatedAt entries when exceeded.
		const capStore = new NeOfficeCacheStore({ vaultId: "doc-state-cap", forceMemory: true });
		for (let i = 1; i <= 505; i += 1) {
			await capStore.setDocState({
				path: `docs/doc-${i}.docx`,
				subpath: `#page=${i}`,
				updatedAt: i * 10,
			});
		}
		// Refreshing doc-6 with a newer updatedAt keeps it alive when one more entry is added.
		await capStore.setDocState({
			path: "docs/doc-6.docx",
			subpath: "#page=60",
			updatedAt: 99_999,
		});
		await capStore.setDocState({
			path: "docs/doc-506.docx",
			subpath: "#page=506",
			updatedAt: 5060,
		});

		// doc-1..5 were evicted during the loop, and doc-7 (oldest remaining after doc-6 refresh) was evicted for doc-506.
		for (let i = 1; i <= 5; i += 1) {
			expect(await capStore.getDocState(`docs/doc-${i}.docx`)).toBeNull();
		}
		expect(await capStore.getDocState("docs/doc-7.docx")).toBeNull();
		expect((await capStore.getDocState("docs/doc-6.docx"))?.subpath).toBe("#page=60");
		expect((await capStore.getDocState("docs/doc-8.docx"))?.subpath).toBe("#page=8");
		expect((await capStore.getDocState("docs/doc-506.docx"))?.subpath).toBe("#page=506");

		store.close();
		capStore.close();
	});

	it("upgrades IndexedDB schema to v2 with doc_state object store and cleans doc states on file delete/rename", async () => {
		const createdStores: Array<{ name: string; options?: IDBObjectStoreParameters }> = [];
		const backingStores = new Map<string, Map<string, unknown>>();
		let openedVersion = 0;

		const makeReq = <T>(getResult: () => T): IDBRequest<T> => {
			const req = {
				result: undefined as unknown as T,
				error: null,
				onsuccess: null as ((ev: Event) => void) | null,
				onerror: null as ((ev: Event) => void) | null,
			};
			queueMicrotask(() => {
				req.result = getResult();
				req.onsuccess?.(new Event("success"));
			});
			return req as unknown as IDBRequest<T>;
		};

		const fakeDb = {
			objectStoreNames: {
				contains: (name: string) => backingStores.has(name),
			},
			createObjectStore: (name: string, options?: IDBObjectStoreParameters) => {
				createdStores.push({ name, options });
				backingStores.set(name, new Map());
				return { createIndex: vi.fn() };
			},
			close: vi.fn(),
			onversionchange: null as (() => void) | null,
			transaction: (storeName: string, _mode: IDBTransactionMode) => {
				const map = backingStores.get(storeName) ?? new Map<string, unknown>();
				backingStores.set(storeName, map);
				const tx = {
					error: null,
					oncomplete: null as ((ev: Event) => void) | null,
					onerror: null as ((ev: Event) => void) | null,
					onabort: null as ((ev: Event) => void) | null,
					objectStore: () => ({
						put: (item: { path?: string; key?: string }) => {
							const id = item.path ?? item.key ?? "";
							map.set(id, item);
							return makeReq(() => id);
						},
						get: (id: string) => makeReq(() => map.get(id)),
						delete: (id: string) => {
							map.delete(id);
							return makeReq(() => undefined);
						},
						getAll: () => makeReq(() => Array.from(map.values())),
						clear: () => {
							map.clear();
							return makeReq(() => undefined);
						},
						index: () => ({
							getAllKeys: () => makeReq(() => [] as IDBValidKey[]),
						}),
					}),
				};
				window.setTimeout(() => {
					tx.oncomplete?.(new Event("complete"));
				}, 0);
				return tx as unknown as IDBTransaction;
			},
		} as unknown as IDBDatabase;

		const fakeIdb = {
			open: (_name: string, version?: number) => {
				openedVersion = version ?? 0;
				const req = {
					result: fakeDb,
					error: null,
					onupgradeneeded: null as ((ev: Event) => void) | null,
					onsuccess: null as ((ev: Event) => void) | null,
					onerror: null as ((ev: Event) => void) | null,
				};
				queueMicrotask(() => {
					req.onupgradeneeded?.(new Event("upgradeneeded"));
					req.onsuccess?.(new Event("success"));
				});
				return req as unknown as IDBOpenDBRequest;
			},
		} as unknown as IDBFactory;

		const originalDescriptor = Object.getOwnPropertyDescriptor(window, "indexedDB");
		Object.defineProperty(window, "indexedDB", { value: fakeIdb, configurable: true });
		const store = new NeOfficeCacheStore({ vaultId: "doc-state-idb-v2", maxDocStateEntries: 2 });

		try {
			await store.setDocState({ path: "a.docx", subpath: "#page=2", zoom: 1.1, updatedAt: 100 });
			await store.setDocState({ path: "b.pptx", subpath: "#slide=3", themeMode: "smart-dark", updatedAt: 200 });
			await store.setDocState({ path: "c.xlsx", subpath: "#Sheet2", updatedAt: 300 });

			expect(openedVersion).toBe(2);
			expect(createdStores).toContainEqual({ name: "doc_state", options: { keyPath: "path" } });
			expect(await store.getDocState("a.docx")).toBeNull();
			expect((await store.getDocState("b.pptx"))?.subpath).toBe("#slide=3");
			expect((await store.getDocState("c.xlsx"))?.subpath).toBe("#Sheet2");

			// VaultOfficeIndexer deletes stored doc states on delete and rename.
			const indexer = new VaultOfficeIndexer({
				app: { vault: { getFiles: () => [], readBinary: vi.fn() } } as unknown as App,
				registry: new AdapterRegistry(),
				cache: store,
				settings: DEFAULT_SETTINGS,
			});
			await indexer.handleFileDeleted("b.pptx");
			expect(await store.getDocState("b.pptx")).toBeNull();

			await indexer.handleFileRenamed("c.xlsx", makeMockTFile("renamed/c.xlsx"));
			expect(await store.getDocState("c.xlsx")).toBeNull();
			indexer.dispose();
		} finally {
			store.close();
			if (originalDescriptor) {
				Object.defineProperty(window, "indexedDB", originalDescriptor);
			} else {
				delete (window as unknown as { indexedDB?: IDBFactory }).indexedDB;
			}
		}
	});

	it("exposes rememberDocumentState default, mergeSettings preservation, and NeOfficeSettingTab toggle persistence", async () => {
		expect(DEFAULT_SETTINGS.rememberDocumentState).toBe(true);
		expect(mergeSettings(undefined).rememberDocumentState).toBe(true);
		expect(mergeSettings({ rememberDocumentState: false }).rememberDocumentState).toBe(false);
		expect(mergeSettings({ rememberDocumentState: true }).rememberDocumentState).toBe(true);

		const saveSettings = vi.fn(() => Promise.resolve());
		const settings = mergeSettings({});
		const host = {
			settings,
			saveSettings,
			clearCache: vi.fn(() => Promise.resolve()),
		} as unknown as NeOfficeSettingsHost;
		const tab = new NeOfficeSettingTab({} as App, host);

		const defs = tab.getSettingDefinitions();
		const displayGroup = defs.find(
			(d) => "type" in d && d.type === "group" && d.heading === t("settings.sectionDisplay")
		);
		const displayItems = displayGroup && "items" in displayGroup ? displayGroup.items ?? [] : [];
		const rememberDef = displayItems.find(
			(item) => "control" in item && item.control !== undefined && item.control.key === "rememberDocumentState"
		);
		expect(rememberDef).toBeDefined();
		expect(rememberDef && "name" in rememberDef ? rememberDef.name : "").toBe(
			t("settings.rememberDocumentState.name")
		);
		expect(rememberDef && "desc" in rememberDef ? rememberDef.desc : "").toBe(
			t("settings.rememberDocumentState.desc")
		);
		expect(rememberDef && "control" in rememberDef ? rememberDef.control?.type : "").toBe("toggle");

		expect(tab.getControlValue("rememberDocumentState")).toBe(true);
		await tab.setControlValue("rememberDocumentState", false);
		expect(settings.rememberDocumentState).toBe(false);
		expect(tab.getControlValue("rememberDocumentState")).toBe(false);
		expect(saveSettings).toHaveBeenCalledTimes(1);

		await tab.setControlValue("rememberDocumentState", true);
		expect(settings.rememberDocumentState).toBe(true);
		expect(saveSettings).toHaveBeenCalledTimes(2);
	});

	it("opens companion notes in split mode via workspace.getLeaf('split') and supports openMode 'none'", async () => {
		const files = new Map<string, { file: TFile; text: string }>();
		const openFile = vi.fn(() => Promise.resolve());
		const getLeaf = vi.fn(() => ({ openFile }));
		const app = {
			vault: {
				getAbstractFileByPath: (path: string) => files.get(path)?.file ?? null,
				createFolder: vi.fn(() => Promise.resolve()),
				create: vi.fn((path: string, data: string) => {
					const created = makeMockTFile(path);
					files.set(path, { file: created, text: data });
					return Promise.resolve(created);
				}),
				cachedRead: vi.fn((f: TFile) => Promise.resolve(files.get(f.path)?.text ?? "")),
				read: vi.fn((f: TFile) => Promise.resolve(files.get(f.path)?.text ?? "")),
			},
			workspace: { getLeaf },
		} as unknown as App;

		const sourceFile = makeMockTFile("decks/architecture.pptx");
		const activeSession: FormatRenderSession = {
			family: "ppt",
			getOutline: () => [
				{ id: "s1", title: "Overview", level: 1, subpath: "#slide=1", target: { kind: "slide", slide: 1 } },
			],
			navigateTo: () => true,
			search: () => [],
			highlightMatch: () => {},
			clearSearch: () => {},
			toMarkdown: () => "Slide 1 summary text",
			destroy: () => {},
		};
		const host: CompanionHostContext = {
			app,
			registry: new AdapterRegistry(),
			settings: mergeSettings({ companionNoteFolder: "Notes/Companions" }),
		};

		const created = await createOrOpenCompanionNote(host, sourceFile, {
			activeSession,
			openMode: "split",
			extractedAtIso: "2026-12-31T00:00:00.000Z",
		});
		expect(created?.status).toBe("created");
		expect(created?.path).toBe("Notes/Companions/architecture.md");
		expect(getLeaf).toHaveBeenCalledTimes(1);
		expect(getLeaf).toHaveBeenCalledWith("split");
		expect(openFile).toHaveBeenCalledWith(created?.file);

		// Re-opening existing companion note in split mode also routes through getLeaf("split").
		getLeaf.mockClear();
		openFile.mockClear();
		const reopened = await createOrOpenCompanionNote(host, sourceFile, {
			activeSession,
			openMode: "split",
		});
		expect(reopened?.status).toBe("opened");
		expect(getLeaf).toHaveBeenCalledTimes(1);
		expect(getLeaf).toHaveBeenCalledWith("split");
		expect(openFile).toHaveBeenCalledWith(reopened?.file);

		// openMode: "none" opens no workspace leaf.
		getLeaf.mockClear();
		openFile.mockClear();
		const background = await createOrOpenCompanionNote(host, sourceFile, {
			activeSession,
			openMode: "none",
		});
		expect(background?.status).toBe("opened");
		expect(getLeaf).not.toHaveBeenCalled();
		expect(openFile).not.toHaveBeenCalled();
	});

	it("appendQuoteToCompanionNote creates on first append, preserves user edits on subsequent appends, and supports append/process/modify fallbacks", async () => {
		const createHarness = (mode: "append" | "process" | "modify") => {
			const files = new Map<string, { file: TFile; text: string }>();
			const openFile = vi.fn(() => Promise.resolve());
			const getLeaf = vi.fn(() => ({ openFile }));
			const appendMock = vi.fn((f: TFile, data: string) => {
				const entry = files.get(f.path);
				if (entry) entry.text += data;
				return Promise.resolve();
			});
			const processMock = vi.fn((f: TFile, fn: (data: string) => string) => {
				const entry = files.get(f.path);
				const updated = fn(entry?.text ?? "");
				if (entry) entry.text = updated;
				return Promise.resolve(updated);
			});
			const modifyMock = vi.fn((f: TFile, data: string) => {
				const entry = files.get(f.path);
				if (entry) entry.text = data;
				return Promise.resolve();
			});
			const vault: Record<string, unknown> = {
				getAbstractFileByPath: (path: string) => files.get(path)?.file ?? null,
				createFolder: vi.fn(() => Promise.resolve()),
				create: vi.fn((path: string, data: string) => {
					const created = makeMockTFile(path);
					files.set(path, { file: created, text: data });
					return Promise.resolve(created);
				}),
				cachedRead: vi.fn((f: TFile) => Promise.resolve(files.get(f.path)?.text ?? "")),
				read: vi.fn((f: TFile) => Promise.resolve(files.get(f.path)?.text ?? "")),
			};
			if (mode === "append") vault.append = appendMock;
			else if (mode === "process") vault.process = processMock;
			else vault.modify = modifyMock;

			const app = { vault, workspace: { getLeaf } } as unknown as App;
			const host: CompanionHostContext = {
				app,
				registry: new AdapterRegistry(),
				settings: mergeSettings({ companionNoteFolder: "Notes/Quotes" }),
			};
			return { files, host, getLeaf, openFile, appendMock, processMock, modifyMock };
		};

		const sourceFile = makeMockTFile("papers/vision.docx");
		const activeSession: FormatRenderSession = {
			family: "word",
			getOutline: () => [
				{ id: "h1", title: "Abstract", level: 1, subpath: "#page=1", target: { kind: "page", page: 1 } },
			],
			navigateTo: () => true,
			search: () => [],
			highlightMatch: () => {},
			clearSearch: () => {},
			toMarkdown: () => "Paper extracted body.",
			destroy: () => {},
		};

		// 1) Empty quote text returns null without creating a note.
		const hAppend = createHarness("append");
		const emptyRes = await appendQuoteToCompanionNote(
			hAppend.host,
			sourceFile,
			{
				filePath: sourceFile.path,
				fileName: sourceFile.name,
				target: { kind: "page", page: 1 },
				label: "Page 1",
				text: "   \n  ",
			},
			{ activeSession }
		);
		expect(emptyRes).toBeNull();
		expect(hAppend.files.size).toBe(0);

		// 2) First append creates companion note and appends formatted quote callout (default openMode: "none").
		const first = await appendQuoteToCompanionNote(
			hAppend.host,
			sourceFile,
			{
				filePath: sourceFile.path,
				fileName: sourceFile.name,
				target: { kind: "page", page: 2 },
				label: "Page 2",
				text: "Key finding:\nAccuracy reached 98.4%.",
			},
			{ activeSession, extractedAtIso: "2026-12-31T00:00:00.000Z" }
		);
		expect(first).not.toBeNull();
		expect(first?.status).toBe("created");
		expect(first?.path).toBe("Notes/Quotes/vision.md");
		expect(first?.callout).toBe(
			"> [!quote] [[papers/vision.docx#page=2|vision.docx · Page 2]]\n> Key finding:\n> Accuracy reached 98.4%."
		);
		expect(hAppend.appendMock).toHaveBeenCalledTimes(1);
		expect(hAppend.getLeaf).not.toHaveBeenCalled();

		const noteEntry = hAppend.files.get("Notes/Quotes/vision.md")!;
		expect(noteEntry.text).toContain("Paper extracted body.\n\n> [!quote] [[papers/vision.docx#page=2|vision.docx · Page 2]]");
		expect(noteEntry.text).not.toContain("\n\n\n> [!quote]");

		// 3) User edits companion note (ending with \n\n); subsequent append preserves edits & avoids extra blank lines.
		noteEntry.text += "\n## My Research Notes\nImportant follow-up experiment.\n\n";
		const second = await appendQuoteToCompanionNote(
			hAppend.host,
			sourceFile,
			{
				filePath: sourceFile.path,
				fileName: sourceFile.name,
				target: { kind: "page", page: 5 },
				label: "Page 5",
				text: "Latency dropped by 42%.",
			},
			{ activeSession, openMode: "split" }
		);
		expect(second?.status).toBe("opened");
		expect(second?.path).toBe("Notes/Quotes/vision.md");
		expect(hAppend.appendMock).toHaveBeenCalledTimes(2);
		expect(hAppend.getLeaf).toHaveBeenCalledWith("split");
		expect(hAppend.openFile).toHaveBeenCalledWith(second?.file);
		expect(noteEntry.text).toContain("## My Research Notes\nImportant follow-up experiment.");
		expect(noteEntry.text).toContain("Important follow-up experiment.\n\n> [!quote] [[papers/vision.docx#page=5|vision.docx · Page 5]]\n> Latency dropped by 42%.\n");
		expect(noteEntry.text).not.toContain("\n\n\n> [!quote]");

		// 4) Fallback to vault.process when vault.append is unavailable.
		const hProcess = createHarness("process");
		const procRes = await appendQuoteToCompanionNote(
			hProcess.host,
			sourceFile,
			{
				filePath: sourceFile.path,
				fileName: sourceFile.name,
				target: { kind: "page", page: 3 },
				label: "Page 3",
				text: "Processed quote text.",
			},
			{ activeSession }
		);
		expect(procRes?.status).toBe("created");
		expect(hProcess.processMock).toHaveBeenCalledTimes(1);
		expect(hProcess.files.get("Notes/Quotes/vision.md")?.text).toContain("> Processed quote text.");

		// 5) Fallback to vault.read + vault.modify when append and process are unavailable.
		const hModify = createHarness("modify");
		const modRes = await appendQuoteToCompanionNote(
			hModify.host,
			sourceFile,
			{
				filePath: sourceFile.path,
				fileName: sourceFile.name,
				target: { kind: "page", page: 4 },
				label: "Page 4",
				text: "Modified quote text.",
			},
			{ activeSession }
		);
		expect(modRes?.status).toBe("created");
		expect(hModify.modifyMock).toHaveBeenCalledTimes(1);
		expect(hModify.files.get("Notes/Quotes/vision.md")?.text).toContain("> Modified quote text.");
	});
});
