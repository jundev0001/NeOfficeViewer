import { defineConfig, globalIgnores } from "eslint/config";
import obsidianmd from "eslint-plugin-obsidianmd";

export default defineConfig([
	globalIgnores([
		"node_modules",
		"dist",
		"main.js",
		"esbuild.config.mjs",
		"scripts/**",
		"vitest.config.*",
		"coverage/**",
	]),
	...obsidianmd.configs.recommended,
	{
		languageOptions: {
			parserOptions: {
				projectService: {
					allowDefaultProject: ["eslint.config.*"],
				},
			},
		},
		rules: {
			"obsidianmd/ui/sentence-case": [
				"error",
				{
					brands: [
						"NeOfficeViewer",
						"Obsidian",
						"Word",
						"PowerPoint",
						"Excel",
						"Hangul",
						"LaTeX",
						"Markdown",
						"IndexedDB",
						"GitHub",
					],
					acronyms: [
						"HWP",
						"HWPX",
						"TIFF",
						"TIF",
						"DOCX",
						"DOCM",
						"DOTX",
						"DOTM",
						"DOC",
						"PPTX",
						"PPTM",
						"PPSX",
						"POTX",
						"POTM",
						"PPT",
						"XLSX",
						"XLSM",
						"XLTX",
						"XLTM",
						"XLS",
						"CSV",
						"TSV",
						"URL",
						"PDF",
						"SVG",
						"OK",
					],
				},
			],
		},
	},
]);
