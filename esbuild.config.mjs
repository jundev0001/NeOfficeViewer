import esbuild from "esbuild";
import { Buffer } from "node:buffer";
import { createHash } from "node:crypto";
import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { resolve } from "node:path";
import process from "node:process";
import { brotliCompressSync, constants as zlibConstants } from "node:zlib";

// 91 printable ASCII chars (0x21..0x7E minus '"', "'", and '\') so JSON.stringify emits zero escapes.
const BASE91_ALPHABET =
	"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789!#$%&()*+,-./:;<=>?@[]^_`{|}~";
const BASE91_CODES = Buffer.from(BASE91_ALPHABET, "ascii");

function encodeBase91(bytes) {
	if (bytes.length === 0) return "";
	const out = Buffer.allocUnsafe(Math.ceil((bytes.length * 16) / 13) + 2);
	let pos = 0;
	let b = 0;
	let n = 0;
	for (let i = 0; i < bytes.length; i += 1) {
		b |= bytes[i] << n;
		n += 8;
		if (n > 13) {
			let v = b & 8191;
			if (v > 88) {
				b >>>= 13;
				n -= 13;
			} else {
				v = b & 16383;
				b >>>= 14;
				n -= 14;
			}
			out[pos++] = BASE91_CODES[v % 91];
			out[pos++] = BASE91_CODES[(v / 91) | 0];
		}
	}
	if (n > 0) {
		out[pos++] = BASE91_CODES[b % 91];
		if (n > 7 || b > 90) {
			out[pos++] = BASE91_CODES[(b / 91) | 0];
		}
	}
	return out.subarray(0, pos).toString("ascii");
}

const isProduction = process.argv[2] === "production";

const STYLE_SOURCES = [
	"styles/font-fallbacks.css",
	"styles/base.css",
	"styles/word.css",
	"styles/ppt.css",
	"styles/excel.css",
	"styles/hwp-tiff.css",
	"styles/print.css",
];

function buildStylesheet() {
	const chunks = [];
	for (const relPath of STYLE_SOURCES) {
		const absPath = resolve(relPath);
		if (existsSync(absPath)) {
			const css = readFileSync(absPath, "utf8").trim();
			if (css.length > 0) {
				chunks.push(`/* Source: ${relPath} */\n${css}`);
			}
		}
	}
	const output = chunks.join("\n\n") + "\n";
	writeFileSync(resolve("styles.css"), output, "utf8");
}

function loadRhwpWasmDefines() {
	const wasmPath = resolve("node_modules/@rhwp/core/rhwp_bg.wasm");
	const wasmBytes = readFileSync(wasmPath);
	const sha256 = createHash("sha256").update(wasmBytes).digest("hex");
	const quality = isProduction ? 11 : 5;
	const cacheDir = resolve("node_modules/.cache/ne-office-viewer");
	const cacheFile = resolve(cacheDir, `rhwp-br-${sha256.slice(0, 16)}-q${quality}.b91`);

	let encoded = "";
	try {
		if (existsSync(cacheFile)) {
			encoded = readFileSync(cacheFile, "ascii");
		}
	} catch {
		encoded = "";
	}

	if (!encoded) {
		// Deterministic Brotli parameters ensure identical cross-platform release builds.
		const wasmBrotli = brotliCompressSync(wasmBytes, {
			params: {
				[zlibConstants.BROTLI_PARAM_MODE]: zlibConstants.BROTLI_MODE_GENERIC,
				[zlibConstants.BROTLI_PARAM_QUALITY]: quality,
				[zlibConstants.BROTLI_PARAM_LGWIN]: 22,
				[zlibConstants.BROTLI_PARAM_SIZE_HINT]: wasmBytes.byteLength,
			},
		});
		encoded = encodeBase91(wasmBrotli);
		try {
			mkdirSync(cacheDir, { recursive: true });
			writeFileSync(cacheFile, encoded, "ascii");
		} catch {
			// Ignore cache write errors in read-only environments.
		}
	}

	return {
		__RHWP_WASM_GZIP__: JSON.stringify(`br91:${encoded}`),
		__RHWP_WASM_SHA256__: JSON.stringify(sha256),
	};
}

const PRODUCTION_BANNER = `/*
 * NeOfficeViewer — Cross-platform offline Office, HWP/HWPX, and TIFF viewer for Obsidian
 * Copyright (c) 2026 jundev0001 (MIT License)
 *
 * Includes third-party open-source software:
 * - @rhwp/core (MIT)
 * - @aiden0z/pptx-renderer, docx-preview, @file-viewer/ppt, @e965/xlsx, cfb (Apache-2.0)
 * - brotli, rtf.js, utif2, fflate, jszip (MIT)
 * - dompurify (Apache-2.0 / MPL-2.0)
 * See THIRD_PARTY_NOTICES.md for full license details.
 */`;

const styleConcatPlugin = {
	name: "ne-office-viewer-styles",
	setup(build) {
		build.onEnd((result) => {
			if (result.errors.length === 0) {
				buildStylesheet();
			}
		});
	},
};

/**
 * Strips dead IE8 polyfill fallbacks (createElement("script"), new Function) and unused
 * browser network loaders (fetch / XMLHttpRequest / rhwp_bg.wasm URL) from third-party
 * dependencies so the offline bundle stays free of dynamic script injection and network calls.
 */
const bundleHygienePlugin = {
	name: "ne-office-viewer-bundle-hygiene",
	setup(build) {
		// Replace legacy IE8 setimmediate / immediate polyfills with native ES2022 microtasks/timers.
		build.onResolve({ filter: /^(?:setimmediate|immediate)(?:\/.*)?$/ }, (args) => ({
			path: args.path,
			namespace: "ne-clean-immediate",
		}));
		build.onLoad({ filter: /.*/, namespace: "ne-clean-immediate" }, (args) => {
			if (args.path.startsWith("immediate")) {
				return {
					contents: `export default function immediate(cb) { queueMicrotask(cb); }`,
					loader: "js",
				};
			}
			return {
				contents: `if (typeof globalThis.setImmediate !== "function") {
	globalThis.setImmediate = function(fn, ...args) { return setTimeout(fn, 0, ...args); };
	globalThis.clearImmediate = function(id) { clearTimeout(id); };
}`,
				loader: "js",
			};
		});

		// Strip dead IE8 script-tag/new-Function polyfill branches pre-bundled in jszip and @aiden0z/pptx-renderer.
		build.onLoad({ filter: /(?:jszip[\\/]dist[\\/]jszip(?:\.min)?\.js|@aiden0z[\\/]pptx-renderer[\\/].*\.js)$/ }, (args) => {
			let src = readFileSync(args.path, "utf8");
			src = src.replace(
				/"document"\s*in\s*[a-zA-Z_$][\w$]*\s*&&\s*"onreadystatechange"\s*in\s*[a-zA-Z_$][\w$]*\.document\.createElement\("script"\)\s*\?\s*function\(\)\s*\{[\s\S]*?appendChild\([a-zA-Z_$][\w$]*\)\s*;?\s*\}\s*:\s*/g,
				""
			);
			src = src.replace(
				/[a-zA-Z_$][\w$]*\s*&&\s*"onreadystatechange"\s*in\s*[a-zA-Z_$][\w$]*\.createElement\("script"\)\s*\?\s*\([\s\S]*?appendChild\([a-zA-Z_$][\w$]*\)\s*;?\s*\}\)\s*:\s*/g,
				""
			);
			src = src.replace(
				/(?:"function"\s*!=\s*typeof\s+([a-zA-Z_$][\w$]*)|typeof\s+([a-zA-Z_$][\w$]*)\s*!=\s*"function")\s*&&\s*\(\s*[a-zA-Z_$][\w$]*\s*=\s*new Function\(""\s*\+\s*[a-zA-Z_$][\w$]*\)\s*\);/g,
				(_m, v1, v2) => `if (typeof ${v1 || v2} !== "function") return 0;`
			);
			return { contents: src, loader: "js" };
		});

		// Strip unused fetch(new URL('rhwp_bg.wasm')) fallback in @rhwp/core (we always pass Uint8Array bytes offline).
		build.onLoad({ filter: /@rhwp[\\/]core[\\/]rhwp\.js$/ }, (args) => {
			let src = readFileSync(args.path, "utf8");
			src = src.replace(
				/if \(module_or_path === undefined\) \{\s*module_or_path = new URL\('rhwp_bg\.wasm', import\.meta\.url\);\s*\}/,
				`if (module_or_path === undefined) { throw new Error("WASM bytes required"); }`
			);
			src = src.replace(
				/if \(typeof module_or_path === 'string' \|\| \(typeof Request === 'function' && module_or_path instanceof Request\) \|\| \(typeof URL === 'function' && module_or_path instanceof URL\)\) \{\s*module_or_path = fetch\(module_or_path\);\s*\}/,
				""
			);
			return { contents: src, loader: "js" };
		});

		// Strip unused UTIF.replaceIMG (XMLHttpRequest) helper from utif2.
		build.onLoad({ filter: /utif2[\\/]UTIF\.js$/ }, (args) => {
			let src = readFileSync(args.path, "utf8");
			src = src.replace(
				/UTIF\.replaceIMG = function\(imgs\)\s*\{[\s\S]*?xhr\.send\(\);\s*\}\s*\}/,
				`UTIF.replaceIMG = function() {};`
			);
			return { contents: src, loader: "js" };
		});
	},
};

const wasmDefines = loadRhwpWasmDefines();

const context = await esbuild.context({
	entryPoints: ["src/main.ts"],
	bundle: true,
	format: "cjs",
	platform: "browser",
	target: "es2022",
	outfile: "main.js",
	external: ["obsidian", "@codemirror/state", "@codemirror/view", "electron"],
	define: wasmDefines,
	logLevel: "info",
	sourcemap: isProduction ? false : "inline",
	treeShaking: true,
	minify: isProduction,
	banner: isProduction ? { js: PRODUCTION_BANNER } : undefined,
	plugins: [bundleHygienePlugin, styleConcatPlugin],
});

if (isProduction) {
	await context.rebuild();
	await context.dispose();
} else {
	await context.watch();
}
