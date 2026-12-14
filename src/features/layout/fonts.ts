/*
 * Font fallback stacks for Word fonts that are usually missing on a Mac (and metric
 * compatible open fonts used by LibreOffice on Linux), and Word's "single" line height
 * of each font as a multiple of the font size (ascent + descent + line gap from the
 * Windows metrics Word uses), so auto line spacing matches Word's line pitch.
 */

const SANS = ["Helvetica Neue", "Helvetica", "Arial"];
const SERIF = ["Times New Roman", "Times"];

export const FONT_FALLBACKS: Record<string, string[]> = {
	"calibri": ["Carlito", ...SANS],
	"calibri light": ["Carlito", "Helvetica Neue", "Helvetica", "Arial"],
	"cambria": ["Caladea", "Georgia", ...SERIF],
	"cambria math": ["Cambria Math", "STIX Two Math", "Latin Modern Math"],
	"aptos": ["Aptos", "Helvetica Neue", "Helvetica", "Arial"],
	"aptos display": ["Aptos Display", "Helvetica Neue", "Helvetica", "Arial"],
	"aptos narrow": ["Aptos Narrow", "Arial Narrow", "Helvetica Neue", "Arial"],
	"arial": ["Liberation Sans", "Helvetica", "Arimo"],
	"helvetica": ["Helvetica Neue", "Arial", "Liberation Sans"],
	"segoe ui": ["Segoe UI", "Helvetica Neue", "Helvetica", "Arial"],
	"times new roman": ["Liberation Serif", "Times", "Tinos"],
	"times": ["Times New Roman", "Liberation Serif"],
	"georgia": ["Gelasio", ...SERIF],
	"garamond": ["EB Garamond", "Garamond", ...SERIF],
	"book antiqua": ["Palatino", "Palatino Linotype", ...SERIF],
	"palatino linotype": ["Palatino", "Book Antiqua", ...SERIF],
	"courier new": ["Liberation Mono", "Courier", "Cousine", "Menlo"],
	"consolas": ["Menlo", "Monaco", "Liberation Mono", "Courier New"],
	"verdana": ["Verdana", "DejaVu Sans", ...SANS],
	"tahoma": ["Tahoma", "Verdana", "DejaVu Sans", ...SANS],
	"symbol": ["Symbol"],
	// Chinese
	"宋体": ["SimSun", "Songti SC", "STSong", "Noto Serif CJK SC", "Source Han Serif SC"],
	"simsun": ["宋体", "Songti SC", "STSong", "Noto Serif CJK SC", "Source Han Serif SC"],
	"新宋体": ["NSimSun", "SimSun", "Songti SC", "STSong", "Noto Serif CJK SC"],
	"nsimsun": ["新宋体", "SimSun", "Songti SC", "STSong", "Noto Serif CJK SC"],
	"微软雅黑": ["Microsoft YaHei", "PingFang SC", "Hiragino Sans GB", "Noto Sans CJK SC", "Source Han Sans SC"],
	"microsoft yahei": ["微软雅黑", "PingFang SC", "Hiragino Sans GB", "Noto Sans CJK SC", "Source Han Sans SC"],
	"microsoft yahei ui": ["Microsoft YaHei", "PingFang SC", "Hiragino Sans GB", "Noto Sans CJK SC"],
	"等线": ["DengXian", "PingFang SC", "Hiragino Sans GB", "Noto Sans CJK SC"],
	"dengxian": ["等线", "PingFang SC", "Hiragino Sans GB", "Noto Sans CJK SC"],
	"等线 light": ["DengXian Light", "PingFang SC", "Noto Sans CJK SC"],
	"dengxian light": ["等线 Light", "PingFang SC", "Noto Sans CJK SC"],
	"楷体": ["KaiTi", "Kaiti SC", "STKaiti", "AR PL UKai CN"],
	"kaiti": ["楷体", "Kaiti SC", "STKaiti", "AR PL UKai CN"],
	"楷体_gb2312": ["KaiTi_GB2312", "KaiTi", "Kaiti SC", "STKaiti"],
	"仿宋": ["FangSong", "STFangsong", "FangSong_GB2312", "Songti SC"],
	"fangsong": ["仿宋", "STFangsong", "FangSong_GB2312", "Songti SC"],
	"仿宋_gb2312": ["FangSong_GB2312", "FangSong", "STFangsong", "Songti SC"],
	"黑体": ["SimHei", "Heiti SC", "STHeiti", "PingFang SC", "Noto Sans CJK SC"],
	"simhei": ["黑体", "Heiti SC", "STHeiti", "PingFang SC", "Noto Sans CJK SC"],
	"heiti sc": ["Heiti SC", "STHeiti", "PingFang SC", "SimHei", "Noto Sans CJK SC"],
	"songti sc": ["Songti SC", "STSong", "SimSun", "Noto Serif CJK SC"],
	"pingfang sc": ["PingFang SC", "Microsoft YaHei", "Noto Sans CJK SC"],
	"ms mincho": ["Hiragino Mincho ProN", "Noto Serif CJK JP"],
	"ms gothic": ["Hiragino Sans", "Noto Sans CJK JP"],
	"mingliu": ["PMingLiU", "LiSong Pro", "Songti TC", "Noto Serif CJK TC"],
	"pmingliu": ["MingLiU", "LiSong Pro", "Songti TC", "Noto Serif CJK TC"],
	"新細明體": ["PMingLiU", "Songti TC", "Noto Serif CJK TC"],
};

/** Word's single line height as a multiple of the font size (Windows ascent + descent). */
export const LINE_FACTOR: Record<string, number> = {
	"calibri": 1.2207, "calibri light": 1.2207, "carlito": 1.2207,
	"cambria": 1.1724, "caladea": 1.1724,
	"aptos": 1.2, "aptos display": 1.2, "aptos narrow": 1.2,
	"arial": 1.1499, "liberation sans": 1.1499, "helvetica": 1.1499, "helvetica neue": 1.193,
	"times new roman": 1.1499, "liberation serif": 1.1499, "times": 1.1499,
	"courier new": 1.1328, "liberation mono": 1.1328,
	"georgia": 1.1362, "verdana": 1.2153, "tahoma": 1.2072, "segoe ui": 1.3301,
	"garamond": 1.1255, "book antiqua": 1.1709, "palatino linotype": 1.3359, "consolas": 1.1709,
	"宋体": 1.0, "simsun": 1.0, "新宋体": 1.0, "nsimsun": 1.0,
	"黑体": 1.0, "simhei": 1.0, "楷体": 1.0, "kaiti": 1.0, "仿宋": 1.0, "fangsong": 1.0,
	"楷体_gb2312": 1.0, "仿宋_gb2312": 1.0,
	"微软雅黑": 1.3203, "microsoft yahei": 1.3203, "microsoft yahei ui": 1.3203,
	"等线": 1.3, "dengxian": 1.3, "等线 light": 1.3, "dengxian light": 1.3,
	"pingfang sc": 1.4, "heiti sc": 1.21, "songti sc": 1.3, "ms mincho": 1.0, "ms gothic": 1.0,
};
export const DEFAULT_LINE_FACTOR = 1.17;

export function lineFactor(font: string | undefined): number {
	if (!font) return DEFAULT_LINE_FACTOR;
	return LINE_FACTOR[font.toLowerCase()] ?? DEFAULT_LINE_FACTOR;
}

const q = (f: string) => /^[a-z-]+$/i.test(f) && !/\s/.test(f) && ["serif", "sans-serif", "monospace"].includes(f) ? f : `"${f.replace(/"/g, "")}"`;

/** CSS font-family list for a run: latin font and its fallbacks, then the East Asian font and its fallbacks. */
export function fontStack(latin: string | undefined, ea: string | undefined): string {
	const out: string[] = [];
	const add = (f: string | undefined) => {
		if (!f) return;
		if (!out.some((x) => x.toLowerCase() === f.toLowerCase())) out.push(f);
	};
	add(latin);
	for (const f of FONT_FALLBACKS[(latin ?? "").toLowerCase()] ?? []) add(f);
	add(ea);
	for (const f of FONT_FALLBACKS[(ea ?? "").toLowerCase()] ?? []) add(f);
	return out.length ? out.map(q).join(", ") + ", var(--docx-fallback-font)" : "";
}

export const CJK_RE = /[⺀-鿿豈-﫿＀-￯　-〿]/;
