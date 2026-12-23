export type LegacySymbolFontId =
	| "symbol"
	| "wingdings"
	| "wingdings2"
	| "wingdings3"
	| "webdings"
	| "mtextra";

export interface MapSymbolFontOptions {
	/** When true, only map Private Use Area code points (U+F020..U+F0FF). */
	puaOnly?: boolean;
}

export interface NormalizeSymbolFontsResult {
	xml: string;
	convertedCount: number;
}

type GlyphTable = Readonly<Record<number, string>>;

const FAST_PATH_RE = /wingdings|webdings|symbol|mt\s*extra/i;

const LEGACY_FONT_ALIASES: Readonly<Record<string, LegacySymbolFontId>> = {
	symbol: "symbol",
	wingdings: "wingdings",
	"wingdings 2": "wingdings2",
	wingdings2: "wingdings2",
	"wingdings 3": "wingdings3",
	wingdings3: "wingdings3",
	webdings: "webdings",
	"mt extra": "mtextra",
	mtextra: "mtextra",
};

// Adobe / Windows Symbol font (0x20..0x7E, 0xA1..0xEF, 0xF1..0xFE) -> standard BMP Unicode.
const SYMBOL_TABLE: GlyphTable = {
	0x20: " ", 0x21: "!", 0x22: "\u2200", 0x23: "#", 0x24: "\u2203", 0x25: "%", 0x26: "&", 0x27: "\u220b",
	0x28: "(", 0x29: ")", 0x2a: "\u2217", 0x2b: "+", 0x2c: ",", 0x2d: "\u2212", 0x2e: ".", 0x2f: "/",
	0x30: "0", 0x31: "1", 0x32: "2", 0x33: "3", 0x34: "4", 0x35: "5", 0x36: "6", 0x37: "7",
	0x38: "8", 0x39: "9", 0x3a: ":", 0x3b: ";", 0x3c: "<", 0x3d: "=", 0x3e: ">", 0x3f: "?",
	0x40: "\u2245", 0x41: "\u0391", 0x42: "\u0392", 0x43: "\u03a7", 0x44: "\u0394", 0x45: "\u0395", 0x46: "\u03a6", 0x47: "\u0393",
	0x48: "\u0397", 0x49: "\u0399", 0x4a: "\u03d1", 0x4b: "\u039a", 0x4c: "\u039b", 0x4d: "\u039c", 0x4e: "\u039d", 0x4f: "\u039f",
	0x50: "\u03a0", 0x51: "\u0398", 0x52: "\u03a1", 0x53: "\u03a3", 0x54: "\u03a4", 0x55: "\u03a5", 0x56: "\u03c2", 0x57: "\u03a9",
	0x58: "\u039e", 0x59: "\u03a8", 0x5a: "\u0396", 0x5b: "[", 0x5c: "\u2234", 0x5d: "]", 0x5e: "\u22a5", 0x5f: "_",
	0x60: "\u203e", 0x61: "\u03b1", 0x62: "\u03b2", 0x63: "\u03c7", 0x64: "\u03b4", 0x65: "\u03b5", 0x66: "\u03c6", 0x67: "\u03b3",
	0x68: "\u03b7", 0x69: "\u03b9", 0x6a: "\u03d5", 0x6b: "\u03ba", 0x6c: "\u03bb", 0x6d: "\u03bc", 0x6e: "\u03bd", 0x6f: "\u03bf",
	0x70: "\u03c0", 0x71: "\u03b8", 0x72: "\u03c1", 0x73: "\u03c3", 0x74: "\u03c4", 0x75: "\u03c5", 0x76: "\u03d6", 0x77: "\u03c9",
	0x78: "\u03be", 0x79: "\u03c8", 0x7a: "\u03b6", 0x7b: "{", 0x7c: "|", 0x7d: "}", 0x7e: "\u223c",
	0xa1: "\u03d2", 0xa2: "\u2032", 0xa3: "\u2264", 0xa4: "\u2044", 0xa5: "\u221e", 0xa6: "\u0192", 0xa7: "\u2663",
	0xa8: "\u2666", 0xa9: "\u2665", 0xaa: "\u2660", 0xab: "\u2194", 0xac: "\u2190", 0xad: "\u2191", 0xae: "\u2192", 0xaf: "\u2193",
	0xb0: "\u00b0", 0xb1: "\u00b1", 0xb2: "\u2033", 0xb3: "\u2265", 0xb4: "\u00d7", 0xb5: "\u221d", 0xb6: "\u2202", 0xb7: "\u2022",
	0xb8: "\u00f7", 0xb9: "\u2260", 0xba: "\u2261", 0xbb: "\u2248", 0xbc: "\u2026", 0xbd: "\u2502", 0xbe: "\u2500", 0xbf: "\u21b5",
	0xc0: "\u2135", 0xc1: "\u2111", 0xc2: "\u211c", 0xc3: "\u2118", 0xc4: "\u2297", 0xc5: "\u2295", 0xc6: "\u2205", 0xc7: "\u2229",
	0xc8: "\u222a", 0xc9: "\u2283", 0xca: "\u2287", 0xcb: "\u2284", 0xcc: "\u2282", 0xcd: "\u2286", 0xce: "\u2208", 0xcf: "\u2209",
	0xd0: "\u2220", 0xd1: "\u2207", 0xd2: "\u00ae", 0xd3: "\u00a9", 0xd4: "\u2122", 0xd5: "\u220f", 0xd6: "\u221a", 0xd7: "\u22c5",
	0xd8: "\u00ac", 0xd9: "\u2227", 0xda: "\u2228", 0xdb: "\u21d4", 0xdc: "\u21d0", 0xdd: "\u21d1", 0xde: "\u21d2", 0xdf: "\u21d3",
	0xe0: "\u25ca", 0xe1: "\u27e8", 0xe2: "\u00ae", 0xe3: "\u00a9", 0xe4: "\u2122", 0xe5: "\u2211", 0xe6: "\u239b", 0xe7: "\u239c",
	0xe8: "\u239d", 0xe9: "\u23a1", 0xea: "\u23a2", 0xeb: "\u23a3", 0xec: "\u23a7", 0xed: "\u23a8", 0xee: "\u23a9", 0xef: "\u23aa",
	0xf1: "\u27e9", 0xf2: "\u222b", 0xf3: "\u2320", 0xf4: "\u23ae", 0xf5: "\u2321", 0xf6: "\u239e", 0xf7: "\u239f",
	0xf8: "\u23a0", 0xf9: "\u23a4", 0xfa: "\u23a5", 0xfb: "\u23a6", 0xfc: "\u23ab", 0xfd: "\u23ac", 0xfe: "\u23ad",
};

// Wingdings -> universally supported BMP glyphs (with standard Emoji 1.0 only where no BMP glyph exists).
const WINGDINGS_TABLE: GlyphTable = {
	0x20: " ", 0x21: "\u270f", 0x22: "\u2702", 0x23: "\u2701", 0x24: "\ud83d\udc53", 0x25: "\ud83d\udd14", 0x26: "\ud83d\udcd6", 0x27: "\ud83d\udd6f",
	0x28: "\u260e", 0x29: "\u2706", 0x2a: "\u2709", 0x2b: "\u2709", 0x2c: "\ud83d\udcea", 0x2d: "\ud83d\udceb", 0x2e: "\ud83d\udcec", 0x2f: "\ud83d\udced",
	0x30: "\ud83d\udcc1", 0x31: "\ud83d\udcc2", 0x32: "\ud83d\udcc4", 0x33: "\ud83d\udcc4", 0x34: "\ud83d\udcc3", 0x35: "\ud83d\uddc4", 0x36: "\u231b", 0x37: "\u2328",
	0x38: "\ud83d\uddb1", 0x39: "\ud83d\uddb2", 0x3a: "\ud83d\udcbb", 0x3b: "\ud83d\udcbe", 0x3c: "\ud83d\udcbe", 0x3d: "\ud83d\udcfc", 0x3e: "\ud83d\udcfc", 0x3f: "\u270d",
	0x40: "\u270d", 0x41: "\u270c", 0x42: "\ud83d\udc4c", 0x43: "\ud83d\udc4d", 0x44: "\ud83d\udc4e", 0x45: "\u261c", 0x46: "\u261e", 0x47: "\u261d",
	0x48: "\u261f", 0x49: "\u270b", 0x4a: "\u263a", 0x4b: "\ud83d\ude10", 0x4c: "\u2639", 0x4d: "\ud83d\udca3", 0x4e: "\u2620", 0x4f: "\u2690",
	0x50: "\u2691", 0x51: "\u2708", 0x52: "\u263c", 0x53: "\ud83d\udca7", 0x54: "\u2744", 0x55: "\u271d", 0x56: "\u271e", 0x57: "\u271f",
	0x58: "\u2720", 0x59: "\u2721", 0x5a: "\u262a", 0x5b: "\u262f", 0x5c: "\u0950", 0x5d: "\u2638", 0x5e: "\u2648", 0x5f: "\u2649",
	0x60: "\u264a", 0x61: "\u264b", 0x62: "\u264c", 0x63: "\u264d", 0x64: "\u264e", 0x65: "\u264f", 0x66: "\u2650", 0x67: "\u2651",
	0x68: "\u2652", 0x69: "\u2653", 0x6a: "&", 0x6b: "&", 0x6c: "\u25cf", 0x6d: "\u25cb", 0x6e: "\u25a0", 0x6f: "\u25a1",
	0x70: "\u25a1", 0x71: "\u2751", 0x72: "\u2752", 0x73: "\u25c6", 0x74: "\u25c6", 0x75: "\u25c6", 0x76: "\u2756", 0x77: "\u25c6",
	0x78: "\u2327", 0x79: "\u2353", 0x7a: "\u2318", 0x7b: "\u2740", 0x7c: "\u273f", 0x7d: "\u275d", 0x7e: "\u275e",
	0x80: "\u24ea", 0x81: "\u2460", 0x82: "\u2461", 0x83: "\u2462", 0x84: "\u2463", 0x85: "\u2464", 0x86: "\u2465", 0x87: "\u2466",
	0x88: "\u2467", 0x89: "\u2468", 0x8a: "\u2469", 0x8b: "\u24ff", 0x8c: "\u2776", 0x8d: "\u2777", 0x8e: "\u2778", 0x8f: "\u2779",
	0x90: "\u277a", 0x91: "\u277b", 0x92: "\u277c", 0x93: "\u277d", 0x94: "\u277e", 0x95: "\u277f", 0x96: "\u2766", 0x97: "\u2767",
	0x98: "\u2766", 0x99: "\u2767", 0x9a: "\u2766", 0x9b: "\u2767", 0x9c: "\u2766", 0x9d: "\u2767", 0x9e: "\u00b7", 0x9f: "\u2022",
	0xa0: "\u25aa", 0xa1: "\u25cb", 0xa2: "\u25cb", 0xa3: "\u25cb", 0xa4: "\u25c9", 0xa5: "\u25ce", 0xa6: "\u274d", 0xa7: "\u25aa",
	0xa8: "\u25a1", 0xa9: "\u2726", 0xaa: "\u2726", 0xab: "\u2605", 0xac: "\u2736", 0xad: "\u2734", 0xae: "\u2739", 0xaf: "\u2735",
	0xb0: "\u2316", 0xb1: "\u2316", 0xb2: "\u2727", 0xb3: "\u2726", 0xb4: "\u2370", 0xb5: "\u272a", 0xb6: "\u2730", 0xb7: "\ud83d\udd50",
	0xb8: "\ud83d\udd51", 0xb9: "\ud83d\udd52", 0xba: "\ud83d\udd53", 0xbb: "\ud83d\udd54", 0xbc: "\ud83d\udd55", 0xbd: "\ud83d\udd56", 0xbe: "\ud83d\udd57", 0xbf: "\ud83d\udd58",
	0xc0: "\ud83d\udd59", 0xc1: "\ud83d\udd5a", 0xc2: "\ud83d\udd5b", 0xc3: "\u2766", 0xc4: "\u2767", 0xc5: "\u2766", 0xc6: "\u2767", 0xc7: "\u2766",
	0xc8: "\u2767", 0xc9: "\u2756", 0xca: "\u2756", 0xcb: "\u2756", 0xcc: "\u2756", 0xcd: "\u2756", 0xce: "\u2756", 0xcf: "\u2756",
	0xd0: "\u2756", 0xd1: "\u2756", 0xd2: "\u2756", 0xd3: "\u2756", 0xd4: "\u2756", 0xd5: "\u232b", 0xd6: "\u2326", 0xd7: "\u25c0",
	0xd8: "\u27a4", 0xd9: "\u25b2", 0xda: "\u25bc", 0xdb: "\u2190", 0xdc: "\u2192", 0xdd: "\u2191", 0xde: "\u2193", 0xdf: "\u21e6",
	0xe0: "\u21e8", 0xe1: "\u21e7", 0xe2: "\u21e9", 0xe3: "\u2196", 0xe4: "\u2197", 0xe5: "\u2199", 0xe6: "\u2198", 0xe7: "\u2190",
	0xe8: "\u2794", 0xe9: "\u2191", 0xea: "\u2193", 0xeb: "\u2196", 0xec: "\u2197", 0xed: "\u2199", 0xee: "\u2198", 0xef: "\u21e6",
	0xf0: "\u21e8", 0xf1: "\u21e7", 0xf2: "\u21e9", 0xf3: "\u21d4", 0xf4: "\u21d5", 0xf5: "\u21d6", 0xf6: "\u21d7", 0xf7: "\u21d9",
	0xf8: "\u21d8", 0xf9: "\u25ad", 0xfa: "\u25ac", 0xfb: "\u2717", 0xfc: "\u2713", 0xfd: "\u2612", 0xfe: "\u2611", 0xff: "\u229e",
};

// Wingdings 2 (0x20..0x7E, 0x80..0xF9) -> universally supported BMP glyphs.
const WINGDINGS2_TABLE: GlyphTable = {
	0x20: " ", 0x21: "\u270e", 0x22: "\u2712", 0x23: "\ud83d\udd8c", 0x24: "\ud83d\udd8d", 0x25: "\u2704", 0x26: "\u2702", 0x27: "\u260e",
	0x28: "\u2706", 0x29: "\ud83d\udcc4", 0x2a: "\ud83d\udcc4", 0x2b: "\ud83d\udcc4", 0x2c: "\ud83d\udcc4", 0x2d: "\ud83d\udcc4", 0x2e: "\ud83d\udcc4", 0x2f: "\ud83d\udcc4",
	0x30: "\ud83d\udcc4", 0x31: "\ud83d\udcc4", 0x32: "\ud83d\udccb", 0x33: "\ud83d\uddd1", 0x34: "\u2750", 0x35: "\ud83d\udcbb", 0x36: "\ud83d\udda8", 0x37: "\ud83d\udce0",
	0x38: "\ud83d\udcbf", 0x39: "\ud83d\udcfc", 0x3a: "\ud83d\uddb1", 0x3b: "\ud83d\uddb1", 0x3c: "\ud83d\udc4d", 0x3d: "\ud83d\udc4e", 0x3e: "\u261c", 0x3f: "\u261e",
	0x40: "\u261a", 0x41: "\u261b", 0x42: "\u261c", 0x43: "\u261e", 0x44: "\u261a", 0x45: "\u261b", 0x46: "\u261d", 0x47: "\u261f",
	0x48: "\u261d", 0x49: "\u261f", 0x4a: "\u261d", 0x4b: "\u261f", 0x4c: "\u261d", 0x4d: "\u261f", 0x4e: "\u270b", 0x4f: "\u2717",
	0x50: "\u2713", 0x51: "\u2612", 0x52: "\u2611", 0x53: "\u2612", 0x54: "\u2612", 0x55: "\u2297", 0x56: "\u2297", 0x57: "\u2298",
	0x58: "\u2298", 0x59: "&", 0x5a: "&", 0x5b: "&", 0x5c: "&", 0x5d: "\u203d", 0x5e: "\u203d", 0x5f: "\u203d",
	0x60: "\u203d", 0x61: "\u2766", 0x62: "\u2766", 0x63: "\u2767", 0x64: "\u2767", 0x65: "\u2766", 0x66: "\u2766", 0x67: "\u2767",
	0x68: "\u2767", 0x69: "\u24ea", 0x6a: "\u2460", 0x6b: "\u2461", 0x6c: "\u2462", 0x6d: "\u2463", 0x6e: "\u2464", 0x6f: "\u2465",
	0x70: "\u2466", 0x71: "\u2467", 0x72: "\u2468", 0x73: "\u2469", 0x74: "\u24ff", 0x75: "\u2776", 0x76: "\u2777", 0x77: "\u2778",
	0x78: "\u2779", 0x79: "\u277a", 0x7a: "\u277b", 0x7b: "\u277c", 0x7c: "\u277d", 0x7d: "\u277e", 0x7e: "\u277f",
	0x80: "\u2600", 0x81: "\u25cf", 0x82: "\u263d", 0x83: "\u263e", 0x84: "\u204b", 0x85: "\u271d", 0x86: "\u271a", 0x87: "\ud83d\udd5c",
	0x88: "\ud83d\udd5d", 0x89: "\ud83d\udd5e", 0x8a: "\ud83d\udd5f", 0x8b: "\ud83d\udd60", 0x8c: "\ud83d\udd61", 0x8d: "\ud83d\udd62", 0x8e: "\ud83d\udd63", 0x8f: "\ud83d\udd64",
	0x90: "\ud83d\udd65", 0x91: "\ud83d\udd66", 0x92: "\ud83d\udd67", 0x93: "\u2756", 0x94: "\u2756", 0x95: "\u00b7", 0x96: "\u2022", 0x97: "\u25cf",
	0x98: "\u25cf", 0x99: "\u25e6", 0x9a: "\u25cb", 0x9b: "\u25cb", 0x9c: "\u25cb", 0x9d: "\u25c9", 0x9e: "\u25ce", 0x9f: "\u25aa",
	0xa0: "\u25aa", 0xa1: "\u25a0", 0xa2: "\u25a0", 0xa3: "\u25ab", 0xa4: "\u25a1", 0xa5: "\u25a1", 0xa6: "\u25a1", 0xa7: "\u25a3",
	0xa8: "\u25a3", 0xa9: "\u25a3", 0xaa: "\u25a3", 0xab: "\u25c6", 0xac: "\u25c6", 0xad: "\u25c6", 0xae: "\u25c6", 0xaf: "\u25c7",
	0xb0: "\u25c8", 0xb1: "\u25c8", 0xb2: "\u25c8", 0xb3: "\u25c8", 0xb4: "\u25c6", 0xb5: "\u25c6", 0xb6: "\u25c6", 0xb7: "\u25c6",
	0xb8: "\u25ca", 0xb9: "\u25c8", 0xba: "\u25d0", 0xbb: "\u25d1", 0xbc: "\u25d3", 0xbd: "\u25d2", 0xbe: "\u25a0", 0xbf: "\u25c6",
	0xc0: "\u25c6", 0xc1: "\u25c6", 0xc2: "\u25c6", 0xc3: "\u25c6", 0xc4: "\u25cf", 0xc5: "\u25cf", 0xc6: "+", 0xc7: "\u271a",
	0xc8: "\u271a", 0xc9: "\u271a", 0xca: "\u271a", 0xcb: "\u271a", 0xcc: "\u271a", 0xcd: "\u00d7", 0xce: "\u2715", 0xcf: "\u2715",
	0xd0: "\u2716", 0xd1: "\u2716", 0xd2: "\u2716", 0xd3: "\u2716", 0xd4: "\u2731", 0xd5: "\u2731", 0xd6: "\u2731", 0xd7: "\u2731",
	0xd8: "\u2731", 0xd9: "\u2731", 0xda: "\u2733", 0xdb: "\u2733", 0xdc: "\u2733", 0xdd: "\u2733", 0xde: "\u2733", 0xdf: "\u2733",
	0xe0: "\u2734", 0xe1: "\u2734", 0xe2: "\u2734", 0xe3: "\u2734", 0xe4: "\u2734", 0xe5: "\u2726", 0xe6: "\u2726", 0xe7: "\u2726",
	0xe8: "\u2726", 0xe9: "\u2605", 0xea: "\u2605", 0xeb: "\u2736", 0xec: "\u2736", 0xed: "\u2734", 0xee: "\u2734", 0xef: "\u2739",
	0xf0: "\u2739", 0xf1: "\u2726", 0xf2: "\u2726", 0xf3: "\u2605", 0xf4: "\u2736", 0xf5: "\u2739", 0xf6: "\u2726", 0xf7: "\u2726",
	0xf8: "\u203b", 0xf9: "\u273b",
};

// Wingdings 3 (0x20..0x7E, 0x80..0xF0) -> universally supported BMP arrows & triangles.
const WINGDINGS3_TABLE: GlyphTable = {
	0x20: " ", 0x21: "\u2190", 0x22: "\u2192", 0x23: "\u2191", 0x24: "\u2193", 0x25: "\u2196", 0x26: "\u2197", 0x27: "\u2199",
	0x28: "\u2198", 0x29: "\u21e4", 0x2a: "\u21e5", 0x2b: "\u21a5", 0x2c: "\u21a7", 0x2d: "\u2196", 0x2e: "\u2198", 0x2f: "\u21de",
	0x30: "\u21df", 0x31: "\u2194", 0x32: "\u2195", 0x33: "\u21e0", 0x34: "\u21e2", 0x35: "\u21e1", 0x36: "\u21e3", 0x37: "\u21af",
	0x38: "\u21b5", 0x39: "\u21b3", 0x3a: "\u21b0", 0x3b: "\u21b1", 0x3c: "\u21b6", 0x3d: "\u21b7", 0x3e: "\u21b2", 0x3f: "\u21b3",
	0x40: "\u21b5", 0x41: "\u21b3", 0x42: "\u21b5", 0x43: "\u21b3", 0x44: "\u21c4", 0x45: "\u21c5", 0x46: "\u21c4", 0x47: "\u21c5",
	0x48: "\u21c7", 0x49: "\u21c9", 0x4a: "\u21c8", 0x4b: "\u21ca", 0x4c: "\u21b6", 0x4d: "\u21b7", 0x4e: "\u21a9", 0x4f: "\u21aa",
	0x50: "\u21bb", 0x51: "\u21ba", 0x52: "\u238b", 0x53: "\u23ce", 0x54: "\u2303", 0x55: "\u2325", 0x56: "\u2423", 0x57: "\u2423",
	0x58: "\u21e7", 0x59: "\u21ea", 0x5a: "\u21e6", 0x5b: "\u21e8", 0x5c: "\u21e6", 0x5d: "\u21e8", 0x5e: "\u21e6", 0x5f: "\u21e8",
	0x60: "\u21e6", 0x61: "\u21e8", 0x62: "\u21e6", 0x63: "\u21e8", 0x64: "\u21e6", 0x65: "\u21e8", 0x66: "\u21e6", 0x67: "\u21e8",
	0x68: "\u21e7", 0x69: "\u21e9", 0x6a: "\u21d6", 0x6b: "\u21d7", 0x6c: "\u21d9", 0x6d: "\u21d8", 0x6e: "\u21d4", 0x6f: "\u21d5",
	0x70: "\u25b2", 0x71: "\u25bc", 0x72: "\u25b3", 0x73: "\u25bd", 0x74: "\u25c0", 0x75: "\u25b6", 0x76: "\u25c1", 0x77: "\u25b7",
	0x78: "\u25e3", 0x79: "\u25e2", 0x7a: "\u25e4", 0x7b: "\u25e5", 0x7c: "\u25c0", 0x7d: "\u25b6", 0x7e: "\u25b2",
	0x80: "\u25bc", 0x81: "\u25b2", 0x82: "\u25bc", 0x83: "\u25c0", 0x84: "\u25b6", 0x85: "\u25c4", 0x86: "\u25ba", 0x87: "\u25b2",
	0x88: "\u25bc", 0x89: "\u2190", 0x8a: "\u2192", 0x8b: "\u2191", 0x8c: "\u2193", 0x8d: "\u2190", 0x8e: "\u2192", 0x8f: "\u2191",
	0x90: "\u2193", 0x91: "\u2190", 0x92: "\u2192", 0x93: "\u2191", 0x94: "\u2193", 0x95: "\u2190", 0x96: "\u2192", 0x97: "\u2191",
	0x98: "\u2193", 0x99: "\u2190", 0x9a: "\u2192", 0x9b: "\u2191", 0x9c: "\u2193", 0x9d: "\u2190", 0x9e: "\u2192", 0x9f: "\u2191",
	0xa0: "\u2193", 0xa1: "\u2190", 0xa2: "\u2192", 0xa3: "\u2191", 0xa4: "\u2193", 0xa5: "\u2190", 0xa6: "\u2192", 0xa7: "\u2190",
	0xa8: "\u2192", 0xa9: "\u2190", 0xaa: "\u2192", 0xab: "\u2190", 0xac: "\u2500", 0xad: "\u2500", 0xae: "\u2500", 0xaf: "\u2500",
	0xb0: "\u2192", 0xb1: "\u2190", 0xb2: "\u2192", 0xb3: "\u2190", 0xb4: "\u2192", 0xb5: "\u2190", 0xb6: "\u2192", 0xb7: "\u2191",
	0xb8: "\u2193", 0xb9: "\u2190", 0xba: "\u2192", 0xbb: "\u2191", 0xbc: "\u2193", 0xbd: "\u2190", 0xbe: "\u2192", 0xbf: "\u2191",
	0xc0: "\u2193", 0xc1: "\u2190", 0xc2: "\u2192", 0xc3: "\u2191", 0xc4: "\u2193", 0xc5: "\u2190", 0xc6: "\u2192", 0xc7: "\u2191",
	0xc8: "\u2193", 0xc9: "\u21b5", 0xca: "\u21b3", 0xcb: "\u21b0", 0xcc: "\u21b1", 0xcd: "\u21b0", 0xce: "\u21b1", 0xcf: "\u21b2",
	0xd0: "\u21b3", 0xd1: "\u2190", 0xd2: "\u2192", 0xd3: "\u2191", 0xd4: "\u2193", 0xd5: "\u2196", 0xd6: "\u2197", 0xd7: "\u2199",
	0xd8: "\u2198", 0xd9: "\u2190", 0xda: "\u2192", 0xdb: "\u2191", 0xdc: "\u2193", 0xdd: "\u2196", 0xde: "\u2197", 0xdf: "\u2199",
	0xe0: "\u2198", 0xe1: "\u2190", 0xe2: "\u2192", 0xe3: "\u2191", 0xe4: "\u2193", 0xe5: "\u2196", 0xe6: "\u2197", 0xe7: "\u2199",
	0xe8: "\u2198", 0xe9: "\u2190", 0xea: "\u2192", 0xeb: "\u2191", 0xec: "\u2193", 0xed: "\u21d0", 0xee: "\u21d2", 0xef: "\u21d1",
	0xf0: "\u21d3",
};

// Webdings -> universally supported BMP UI/shape symbols & standard pictographs.
const WEBDINGS_TABLE: GlyphTable = {
	0x20: " ", 0x21: "\ud83d\udd77", 0x22: "\ud83d\udd78", 0x23: "\ud83d\udeab", 0x24: "\ud83d\udd76", 0x25: "\ud83c\udfc6", 0x26: "\ud83c\udf96", 0x27: "\ud83d\udd87",
	0x28: "\ud83d\udde8", 0x29: "\ud83d\uddef", 0x30: "_", 0x31: "\u25a1", 0x32: "\u2750", 0x33: "\u25c0", 0x34: "\u25b6", 0x35: "\u25b2",
	0x36: "\u25bc", 0x37: "\u23ea", 0x38: "\u23e9", 0x39: "\u23ee", 0x3a: "\u23ed", 0x3b: "\u23f8", 0x3c: "\u25a0", 0x3d: "\u25cf",
	0x3e: "\u25cb", 0x3f: "\u25cf", 0x41: "\ud83c\udfc5", 0x42: "\ud83c\udfe0", 0x43: "\ud83c\udfd8", 0x44: "\ud83c\udfd9", 0x45: "\ud83c\udfdb", 0x46: "\ud83c\udfdc",
	0x47: "\ud83c\udfed", 0x48: "\ud83c\udfe0", 0x49: "\ud83c\udfdd", 0x4a: "\u26f0", 0x4b: "\ud83c\udfde", 0x4c: "\ud83d\udd0d", 0x4d: "\ud83c\udfdf", 0x4e: "\ud83d\udc41",
	0x4f: "\ud83d\udc42", 0x55: "\ud83d\udd0a", 0x56: "\ud83d\udd07", 0x57: "\ud83d\udd0a", 0x58: "\ud83d\udd07", 0x59: "\u2665", 0x60: "\u2750", 0x61: "\u2713",
	0x62: "\ud83d\udeb2", 0x63: "\u25a1", 0x64: "\ud83d\udee1", 0x65: "\ud83d\udce6", 0x66: "\ud83d\ude92", 0x67: "\u25a0", 0x68: "\ud83d\ude91", 0x69: "\u2139",
	0x6a: "\u2708", 0x6b: "\ud83d\udef0", 0x6c: "\u2726", 0x6d: "\ud83d\udc68", 0x6e: "\u25cf", 0x6f: "\ud83d\udea4", 0x70: "\ud83d\ude97", 0x71: "\u21bb",
	0x72: "\u2715", 0x73: "?", 0x74: "\ud83d\ude8c", 0x75: "\ud83d\udea9", 0x76: "\ud83d\ude8c", 0x77: "\ud83d\udea9", 0x78: "\u2298", 0x79: "\u2296",
	0x7a: "\ud83d\udead", 0x7b: "\ud83d\udcac", 0x7c: "\ud83d\udcac", 0x7d: "\ud83d\udcad", 0x7e: "\u26a1", 0x80: "\ud83d\udc64", 0x81: "\ud83d\udc65", 0x84: "\u2605",
	0x90: "\ud83d\udd12", 0x91: "\ud83d\udd13", 0x93: "\ud83d\udce9", 0x94: "\ud83d\udce5", 0x95: "\ud83d\udce4", 0x9a: "\ud83c\udf10", 0x9e: "\ud83d\udcc5", 0xa9: "\u2709",
	0xb0: "\u260e", 0xb1: "\ud83d\udcde", 0xb3: "\ud83d\udda8", 0xb7: "\ud83d\udd14", 0xc7: "\u2605", 0xc8: "\u2726", 0xe1: "\ud83c\udf10", 0xfc: "\u2713",
	0xfe: "\u2605", 0xff: "\ud83d\udd4a",
};

// MT Extra (MathType / Microsoft Equation Editor) -> standard BMP math Unicode.
const MTEXTRA_TABLE: GlyphTable = {
	0x20: " ", 0x23: "\u0300", 0x24: "\u0302", 0x25: "\u0303", 0x26: "\u0307", 0x28: "\u2322", 0x29: "\u2323",
	0x31: "\u2570", 0x32: "\u2534", 0x33: "\u256f", 0x34: "\u2500", 0x36: "\u256d", 0x37: "\u252c", 0x38: "\u256e",
	0x3c: "\u25c3", 0x3e: "\u25b9", 0x43: "\u2210", 0x44: "\u019b", 0x49: "\u2229", 0x4b: "\u2026", 0x4c: "\u22ef",
	0x4d: "\u22ee", 0x4e: "\u22f0", 0x4f: "\u22f1", 0x51: "\u2235", 0x55: "\u222a", 0x60: "\u2035", 0x61: "\u21a6",
	0x62: "\u2195", 0x63: "\u21d5", 0x66: "\u227b", 0x68: "\u210f", 0x6c: "\u2113", 0x6d: "\u2213", 0x6f: "\u2218",
	0x70: "\u227a", 0x72: "\u20d7", 0x73: "\u20d6", 0x74: "\u20e1", 0x75: "\u21c0", 0x76: "\u21bc", 0x77: "\u21cc",
	0x7b: "\u23de", 0x7d: "\u23df",
};

const FONT_TABLES: Readonly<Record<LegacySymbolFontId, GlyphTable>> = {
	symbol: SYMBOL_TABLE,
	wingdings: WINGDINGS_TABLE,
	wingdings2: WINGDINGS2_TABLE,
	wingdings3: WINGDINGS3_TABLE,
	webdings: WEBDINGS_TABLE,
	mtextra: MTEXTRA_TABLE,
};

function resolveSymbolFontId(typeface: string | null | undefined): LegacySymbolFontId | null {
	if (!typeface) return null;
	const norm = typeface.trim().toLowerCase().replace(/\s+/g, " ");
	return LEGACY_FONT_ALIASES[norm] ?? null;
}

/** Returns true when `typeface` names a legacy non-Unicode symbol font. */
export function isLegacySymbolFont(typeface: string): boolean {
	return resolveSymbolFontId(typeface) !== null;
}

function mapCodePoint(codePoint: number, fontId: LegacySymbolFontId, puaOnly: boolean): string | null {
	let byteCode: number;
	if (codePoint >= 0xf020 && codePoint <= 0xf0ff) {
		byteCode = codePoint - 0xf000;
	} else if (!puaOnly && codePoint >= 0x20 && codePoint <= 0xff) {
		byteCode = codePoint;
	} else {
		return null;
	}
	return FONT_TABLES[fontId][byteCode] ?? null;
}

function mapTextInternal(
	text: string,
	fontId: LegacySymbolFontId,
	puaOnly: boolean
): { text: string; changedChars: number } {
	let out = "";
	let changedChars = 0;
	for (let i = 0; i < text.length; i++) {
		const cp = text.codePointAt(i);
		if (cp === undefined) continue;
		const charLen = cp > 0xffff ? 2 : 1;
		const mapped = mapCodePoint(cp, fontId, puaOnly);
		if (mapped !== null) {
			const original = text.slice(i, i + charLen);
			out += mapped;
			if (mapped !== original) changedChars++;
		} else {
			out += text.slice(i, i + charLen);
		}
		if (charLen === 2) i++;
	}
	return { text: out, changedChars };
}

/** Converts legacy symbol-font encoded text (`0x20..0xFF` and PUA `U+F020..U+F0FF`) into standard Unicode. */
export function mapSymbolFontText(text: string, typeface: string, options?: MapSymbolFontOptions): string {
	const fontId = resolveSymbolFontId(typeface);
	if (!fontId || !text) return text;
	return mapTextInternal(text, fontId, options?.puaOnly ?? false).text;
}

const XML_ENTITY_RE = /&(?:#[xX]([0-9a-fA-F]+)|#(\d+)|(amp|lt|gt|quot|apos));/g;
const NAMED_ENTITIES: Readonly<Record<string, string>> = {
	amp: "&", lt: "<", gt: ">", quot: '"', apos: "'",
};

function decodeXmlEntities(raw: string): string {
	if (!raw.includes("&")) return raw;
	return raw.replace(XML_ENTITY_RE, (full, hex: string | undefined, dec: string | undefined, named: string | undefined) => {
		if (named !== undefined) return NAMED_ENTITIES[named] ?? full;
		const cp = hex !== undefined ? parseInt(hex, 16) : dec !== undefined ? parseInt(dec, 10) : NaN;
		if (!Number.isFinite(cp) || cp < 0 || cp > 0x10ffff || (cp >= 0xd800 && cp <= 0xdfff)) return full;
		return String.fromCodePoint(cp);
	});
}

function escapeXmlText(text: string): string {
	return text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

function escapeXmlAttr(value: string, quote: string): string {
	const escaped = escapeXmlText(value);
	return quote === "'" ? escaped.replace(/'/g, "&apos;") : escaped.replace(/"/g, "&quot;");
}

function getXmlAttr(attrs: string, name: string): string | null {
	const re = new RegExp(`(?:^|\\s)${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`);
	const m = re.exec(attrs);
	if (!m) return null;
	return decodeXmlEntities(m[1] ?? m[2] ?? "");
}

function replaceXmlAttr(attrs: string, name: string, newValue: string): string {
	const re = new RegExp(`(^|\\s)(${name}\\s*=\\s*)(?:"[^"]*"|'[^']*')`);
	return attrs.replace(re, (full, lead: string, prefix: string) => {
		const quote = full.charAt(lead.length + prefix.length) || '"';
		return `${lead}${prefix}${quote}${escapeXmlAttr(newValue, quote)}${quote}`;
	});
}

function removeXmlAttr(attrs: string, name: string): string {
	const re = new RegExp(`\\s+${name}\\s*=\\s*(?:"[^"]*"|'[^']*')`, "g");
	return attrs.replace(re, "");
}

// Non-self-closing open tag attributes (never matches '/>', avoids lookbehind for Safari/iOS compatibility).
const ATTRS_SAFE = `(?:"[^"]*"|'[^']*'|[^>"'/]|\\/(?!>))*`;

const A_RUN_RE = new RegExp(`<a:r(?:\\s${ATTRS_SAFE})?>([\\s\\S]*?)<\\/a:r>`, "g");
const A_RPR_RE = new RegExp(`(<a:rPr(?:\\s${ATTRS_SAFE})?>)([\\s\\S]*?)(<\\/a:rPr>)`);
const A_T_RE = new RegExp(`(<a:t(?:\\s${ATTRS_SAFE})?>)([\\s\\S]*?)(<\\/a:t>)`, "g");
const A_FONT_EL_RE = new RegExp(`<a:(latin|ea|cs|sym)\\b(${ATTRS_SAFE})(?:\\/>|>\\s*<\\/a:\\1>)`, "g");

const A_PPR_RE = new RegExp(`(<a:(pPr|defPPr|lvl[1-9]pPr)(?:\\s${ATTRS_SAFE})?>)([\\s\\S]*?)(<\\/a:\\2>)`, "g");
const A_BUFONT_RE = new RegExp(`<a:buFont\\b(${ATTRS_SAFE})(?:\\/>|>\\s*<\\/a:buFont>)`);
const A_BUCHAR_RE = new RegExp(`(<a:buChar\\b)(${ATTRS_SAFE})(\\/>|>\\s*<\\/a:buChar>)`);

const W_RUN_TAG_RE = new RegExp(String.raw`<w:r(?:\s${ATTRS_SAFE})?>|</w:r>`, "g");
const W_RPR_RE = new RegExp(`(<w:rPr(?:\\s${ATTRS_SAFE})?>)([\\s\\S]*?)((?:<w:rPrChange\\b[\\s\\S]*?<\\/w:rPrChange>\\s*)?<\\/w:rPr>)`);
const W_RFONTS_RE = new RegExp(`<w:rFonts\\b(${ATTRS_SAFE})(?:\\/>|>\\s*<\\/w:rFonts>)`);
const W_T_RE = new RegExp(`(<w:t(?:\\s${ATTRS_SAFE})?>)([\\s\\S]*?)(<\\/w:t>)`, "g");
const W_SYM_RE = new RegExp(`<w:sym\\b(${ATTRS_SAFE})(?:\\/>|>\\s*<\\/w:sym>)`, "g");

const W_CONTENT_RE = new RegExp(W_T_RE.source + "|" + W_SYM_RE.source, "g");
const W_LVL_RE = new RegExp(`(<w:lvl(?:\\s${ATTRS_SAFE})?>)([\\s\\S]*?)(<\\/w:lvl>)`, "g");
const W_LVLTEXT_RE = new RegExp(`(<w:lvlText\\b)(${ATTRS_SAFE})(\\/>|>\\s*<\\/w:lvlText>)`);

const WHITESPACE_EDGE_RE = /^\s|\s$/;
const HEX_CHAR_RE = /^[0-9a-fA-F]{1,4}$/;
const NUMBERING_PLACEHOLDER_RE = /%[1-9]/;

function replaceWordSymTag(tag: string, attrs: string): { replacement: string; converted: boolean } {
	const fontId = resolveSymbolFontId(getXmlAttr(attrs, "w:font"));
	const charHex = getXmlAttr(attrs, "w:char")?.trim();
	if (!fontId || !charHex || !HEX_CHAR_RE.test(charHex)) {
		return { replacement: tag, converted: false };
	}
	const cp = parseInt(charHex, 16);
	const mapped = mapCodePoint(cp, fontId, false);
	if (mapped === null) return { replacement: tag, converted: false };
	const spaceAttr = WHITESPACE_EDGE_RE.test(mapped) ? ' xml:space="preserve"' : "";
	return { replacement: `<w:t${spaceAttr}>${escapeXmlText(mapped)}</w:t>`, converted: true };
}

function stripLegacyWordRFonts(rPrInner: string): string {
	return rPrInner.replace(W_RFONTS_RE, (full, attrs: string) => {
		let nextAttrs = attrs;
		for (const attrName of ["w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"]) {
			if (resolveSymbolFontId(getXmlAttr(nextAttrs, attrName))) {
				nextAttrs = removeXmlAttr(nextAttrs, attrName);
			}
		}
		if (nextAttrs === attrs) return full;
		return nextAttrs.trim().length === 0 ? "" : `<w:rFonts${nextAttrs}/>`;
	});
}

function resolveWordRFontsTarget(rPrInner: string): { fontId: LegacySymbolFontId; puaOnly: boolean } | null {
	const match = W_RFONTS_RE.exec(rPrInner);
	if (!match) return null;
	const attrs = match[1] ?? "";
	const asciiRaw = getXmlAttr(attrs, "w:ascii");
	const hAnsiRaw = getXmlAttr(attrs, "w:hAnsi");
	const csRaw = getXmlAttr(attrs, "w:cs");
	const asciiId = resolveSymbolFontId(asciiRaw);
	const hAnsiId = resolveSymbolFontId(hAnsiRaw);
	const csId = resolveSymbolFontId(csRaw);

	if (asciiId && (!hAnsiRaw || hAnsiId)) return { fontId: asciiId, puaOnly: false };
	if (hAnsiId && !asciiRaw) return { fontId: hAnsiId, puaOnly: false };
	if (asciiId || hAnsiId) return { fontId: (asciiId ?? hAnsiId) as LegacySymbolFontId, puaOnly: true };
	if (csId && !asciiRaw && !hAnsiRaw) return { fontId: csId, puaOnly: false };
	return null;
}

type FontSelector = (cp: number) => LegacySymbolFontId | null;

function mapRunText(run: string, textRe: RegExp, select: FontSelector, cleaned: string, word: boolean): string {
	const props = (word ? W_RPR_RE : A_RPR_RE).exec(run);
	if (!props) return run;
	const prefix = run.slice(0, props.index);
	const close = word ? "</w:r>" : "</a:r>";
	let changed = false;
	let firstLegacy: boolean | undefined;
	let legacy = false;

	// Split only when an unsupported glyph needs its original font properties.
	function switchFont(keep: boolean): string {
		if (firstLegacy === undefined) firstLegacy = keep;
		else if (legacy !== keep) {
			legacy = keep;
			return close + prefix + (keep ? props![0] : cleaned);
		}
		legacy = keep;
		return "";
	}

	const body = run.slice(props.index + props[0].length).replace(textRe, (full, open: string, raw: string, end: string, sym: string | undefined) => {
		if (word && sym !== undefined) {
			const result = replaceWordSymTag(full, sym);
			if (!result.converted) return full;
			changed = true;
			return switchFont(false) + result.replacement;
		}
		if (!raw) return full;
		let output = "";
		let part = "";
		function flush(): void {
			if (!part) return;
			const preserve = word && WHITESPACE_EDGE_RE.test(part) && !open.includes("xml:space=");
			output += (preserve ? open.slice(0, -1) + ' xml:space="preserve">' : open) + escapeXmlText(part) + end;
			part = "";
		}
		for (const char of decodeXmlEntities(raw)) {
			const cp = char.codePointAt(0)!;
			const font = select(cp);
			const mapped = font && mapCodePoint(cp, font, false);
			const keep = !!font && mapped === null && ((cp >= 0x20 && cp <= 0xff) || (cp >= 0xf000 && cp <= 0xf0ff));
			if (legacy !== keep) flush();
			output += switchFont(keep);
			if (mapped !== null && mapped !== char) changed = true;
			part += mapped ?? char;
		}
		flush();
		return output;
	});
	return changed ? prefix + (firstLegacy ? props[0] : cleaned) + body : run;
}

function normalizeDrawingMlRuns(xml: string): NormalizeSymbolFontsResult {
	let convertedCount = 0;
	const out = xml.replace(A_RUN_RE, (run) => {
		if (!FAST_PATH_RE.test(run)) return run;
		const rPrMatch = A_RPR_RE.exec(run);
		if (!rPrMatch) return run;

		const rPrOpen = rPrMatch[1] ?? "";
		const rPrInner = rPrMatch[2] ?? "";
		const rPrClose = rPrMatch[3] ?? "";

		let symId: LegacySymbolFontId | null = null;
		let latinRaw: string | null = null;
		let latinId: LegacySymbolFontId | null = null;
		let eaId: LegacySymbolFontId | null = null;
		let csId: LegacySymbolFontId | null = null;

		A_FONT_EL_RE.lastIndex = 0;
		let fontMatch: RegExpExecArray | null;
		while ((fontMatch = A_FONT_EL_RE.exec(rPrInner)) !== null) {
			const tag = fontMatch[1];
			const typeface = getXmlAttr(fontMatch[2] ?? "", "typeface");
			const id = resolveSymbolFontId(typeface);
			if (tag === "sym") symId = id;
			else if (tag === "latin") { latinRaw = typeface; latinId = id; }
			else if (tag === "ea") eaId = id;
			else if (tag === "cs") csId = id;
		}

		// Determine primary legacy symbol font and whether a non-symbol <a:latin> limits mapping to PUA only.
		let targetFont: LegacySymbolFontId | null = null;
		let puaOnly = false;
		if (symId) {
			targetFont = symId;
			puaOnly = latinRaw !== null && latinId === null;
		} else if (latinId) {
			targetFont = latinId;
			puaOnly = false;
		} else if (eaId || csId) {
			targetFont = eaId ?? csId;
			puaOnly = latinRaw !== null;
		}
		if (!targetFont) return run;

		const cleanedRPrInner = rPrInner.replace(A_FONT_EL_RE, (elFull, _tag: string, attrs: string) =>
			resolveSymbolFontId(getXmlAttr(attrs, "typeface")) ? "" : elFull
		);
		const updatedRun = mapRunText(run, A_T_RE, cp =>
			cp >= 0xf000 ? targetFont : puaOnly ? null : latinId ?? targetFont,
			rPrOpen + cleanedRPrInner + rPrClose, false);
		if (updatedRun !== run) convertedCount++;
		return updatedRun;
	});
	return { xml: out, convertedCount };
}

function normalizeDrawingMlBullets(xml: string): NormalizeSymbolFontsResult {
	let convertedCount = 0;
	const out = xml.replace(A_PPR_RE, (block, open: string, _tag: string, inner: string, close: string) => {
		if (!FAST_PATH_RE.test(inner) || !inner.includes("buFont") || !inner.includes("buChar")) return block;
		const buFontMatch = A_BUFONT_RE.exec(inner);
		if (!buFontMatch) return block;
		const fontId = resolveSymbolFontId(getXmlAttr(buFontMatch[1] ?? "", "typeface"));
		if (!fontId) return block;

		const buCharMatch = A_BUCHAR_RE.exec(inner);
		if (!buCharMatch) return block;
		const buCharAttrs = buCharMatch[2] ?? "";
		const rawChar = getXmlAttr(buCharAttrs, "char");
		if (rawChar === null || rawChar.length === 0) return block;

		const { text: mapped, changedChars } = mapTextInternal(rawChar, fontId, false);
		if (changedChars === 0) return block;

		const newBuChar = `${buCharMatch[1] ?? ""}${replaceXmlAttr(buCharAttrs, "char", mapped)}${buCharMatch[3] ?? ""}`;
		const updatedInner = inner
			.replace(buCharMatch[0], () => newBuChar)
			.replace(buFontMatch[0], () => "");
		convertedCount++;
		return `${open}${updatedInner}${close}`;
	});
	return { xml: out, convertedCount };
}

function normalizeWordMl(xml: string): NormalizeSymbolFontsResult {
	let convertedCount = 0;

	// 1. Handle <w:r> runs: map <w:t> via legacy <w:rFonts> FIRST, then convert <w:sym>, then clean <w:rFonts>.
	const frame = () => ({ parts: [] as string[], children: [] as string[] });
	const stack = [frame()];
	let offset = 0;
	for (const match of xml.matchAll(W_RUN_TAG_RE)) {
		const parent = stack[stack.length - 1]!;
		parent.parts.push(xml.slice(offset, match.index));
		offset = match.index + match[0].length;
		if (match[0] !== "</w:r>") {
			const next = frame();
			next.parts.push(match[0]);
			stack.push(next);
			continue;
		}
		if (stack.length === 1) return { xml, convertedCount: 0 };
		const { parts, children } = stack.pop()!;
		let run = parts.join("") + match[0];
		if (FAST_PATH_RE.test(run)) {
			const props = W_RPR_RE.exec(run);
			const inner = props?.[2] ?? "";
			const attrs = W_RFONTS_RE.exec(inner)?.[1] ?? "";
			const ascii = getXmlAttr(attrs, "w:ascii");
			const high = getXmlAttr(attrs, "w:hAnsi");
			const fallback = resolveWordRFontsTarget(inner)?.fontId ?? null;
			const lowFont = ascii ? resolveSymbolFontId(ascii) : fallback;
			const highFont = high ? resolveSymbolFontId(high) : fallback;
			const updated = props && fallback
				? mapRunText(run, W_CONTENT_RE, cp => cp < 0x80 ? lowFont : cp >= 0xf000 ? highFont ?? lowFont : highFont,
					(props[1] ?? "") + stripLegacyWordRFonts(inner) + (props[3] ?? ""), true)
				: run.replace(W_SYM_RE, (tag, symAttrs: string) => replaceWordSymTag(tag, symAttrs).replacement);
			if (updated !== run) convertedCount++;
			run = updated;
		}
		let child = 0;
		const owner = stack[stack.length - 1]!;
		const result = run.replace(/\0/g, () => children[child++]!);
		if (stack.length === 1) owner.parts.push(result);
		else {
			// NUL cannot occur in XML. Hide nested runs from the parent's font conversion.
			owner.parts.push("\0");
			owner.children.push(result);
		}
	}
	if (stack.length !== 1) return { xml, convertedCount: 0 };
	let out = stack[0]!.parts.join("") + xml.slice(offset);

	// 2. Fallback for any <w:sym> not enclosed inside a matched <w:r>.
	if (out.includes("<w:sym") && FAST_PATH_RE.test(out)) {
		out = out.replace(W_SYM_RE, (symFull, symAttrs: string) => {
			const res = replaceWordSymTag(symFull, symAttrs);
			if (res.converted) convertedCount++;
			return res.replacement;
		});
	}

	// 3. Word numbering bullet levels (<w:lvl>) referencing legacy symbol fonts.
	if (out.includes("<w:lvl") && out.includes("<w:lvlText") && FAST_PATH_RE.test(out)) {
		out = out.replace(W_LVL_RE, (lvl, open: string, inner: string, close: string) => {
			if (!FAST_PATH_RE.test(inner)) return lvl;
			const rPrMatch = W_RPR_RE.exec(inner);
			const rPrInner = rPrMatch ? (rPrMatch[2] ?? "") : "";
			const target = rPrInner ? resolveWordRFontsTarget(rPrInner) : null;
			if (!target) return lvl;

			const lvlTextMatch = W_LVLTEXT_RE.exec(inner);
			if (!lvlTextMatch) return lvl;
			const lvlAttrs = lvlTextMatch[2] ?? "";
			const val = getXmlAttr(lvlAttrs, "w:val");
			if (!val || NUMBERING_PLACEHOLDER_RE.test(val)) return lvl;

			const { text: mapped, changedChars } = mapTextInternal(val, target.fontId, target.puaOnly);
			if (changedChars === 0) return lvl;

			const newLvlText = `${lvlTextMatch[1] ?? ""}${replaceXmlAttr(lvlAttrs, "w:val", mapped)}${lvlTextMatch[3] ?? ""}`;
			const cleanedRPr = rPrMatch ? `${rPrMatch[1] ?? ""}${stripLegacyWordRFonts(rPrInner)}${rPrMatch[3] ?? ""}` : "";
			let nextInner = inner.replace(lvlTextMatch[0], () => newLvlText);
			if (rPrMatch) nextInner = nextInner.replace(rPrMatch[0], () => cleanedRPr);
			convertedCount++;
			return `${open}${nextInner}${close}`;
		});
	}

	return { xml: out, convertedCount };
}

/**
 * Normalizes legacy symbol-font glyphs (`Symbol`, `Wingdings`, `Wingdings 2`, `Wingdings 3`,
 * `Webdings`, `MT Extra`) in OOXML parts (DrawingML & WordprocessingML) into standard Unicode
 * and removes the legacy symbol font declarations so glyphs render cleanly across all platforms.
 */
export function normalizeSymbolFontsInXml(xml: string): NormalizeSymbolFontsResult {
	if (!FAST_PATH_RE.test(xml)) return { xml, convertedCount: 0 };

	let current = xml;
	let convertedCount = 0;

	if (current.includes("<a:r")) {
		const runs = normalizeDrawingMlRuns(current);
		current = runs.xml;
		convertedCount += runs.convertedCount;
	}
	if (current.includes("buFont") && current.includes("buChar")) {
		const bullets = normalizeDrawingMlBullets(current);
		current = bullets.xml;
		convertedCount += bullets.convertedCount;
	}
	if (current.includes("<w:r") || current.includes("<w:sym") || current.includes("<w:lvl")) {
		const word = normalizeWordMl(current);
		current = word.xml;
		convertedCount += word.convertedCount;
	}

	return { xml: current, convertedCount };
}
