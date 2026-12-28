// The fonts of the machine as a page's new words ask for them: a face by its family's names, the likest style of it
// first, that holds the letters. Which families stand in for one that is not there, by script and style, is said here;
// where a machine keeps its fonts is its host's to know.
import type { Sfnt } from "../face/sfnt.ts";
import { isWide, regionOf, type Region } from "./script.ts";

export interface Style {
  readonly bold: boolean;
  readonly italic: boolean;
  readonly serif: boolean;
  readonly fixed: boolean;
}
export interface FaceAsk {
  /** Family, full or PostScript names, the one wanted most first; none: any face like the style that holds the text. */
  readonly families: readonly string[];
  readonly style: Style;
  readonly text: string;
}
export interface MachineFonts {
  /** The first family of the ask that holds every letter of the text, in the face nearest the style. */
  face(ask: FaceAsk): Sfnt | null;
}
/** A machine with no fonts ao may use. */
export const NO_FONTS: MachineFonts = { face: () => null };

/** A font's name as it is compared: its family without its subset's mark, its style's words, its blanks and signs. */
export const nameKey = (name: string): string =>
  name
    .replace(/^[A-Z]{6}\+/u, "")
    .toLowerCase()
    .replace(/[\s_,.-]+/gu, "")
    .replace(/(?:regular|roman|bold|italic|oblique|medium|semibold|demibold|light|book|normal|psmt|mt|ps)+$/u, "");

/** The faces of Chinese, Japanese and Korean, by whose readers they are drawn for: without serifs and with. */
const EAST = {
  sc: {
    sans: ["Microsoft YaHei", "PingFang SC", "Hiragino Sans GB", "Heiti SC", "SimHei", "Noto Sans CJK SC", "Noto Sans SC", "Source Han Sans SC"],
    serif: ["SimSun", "NSimSun", "Songti SC", "STSong", "Noto Serif CJK SC", "Noto Serif SC", "Source Han Serif SC"],
  },
  tc: {
    sans: ["Microsoft JhengHei", "PingFang TC", "Heiti TC", "Noto Sans CJK TC", "Noto Sans TC"],
    serif: ["PMingLiU", "MingLiU", "Songti TC", "Noto Serif CJK TC", "Noto Serif TC"],
  },
  jp: {
    sans: ["MS Gothic", "MS PGothic", "Meiryo", "Yu Gothic", "Hiragino Sans", "Hiragino Kaku Gothic ProN", "Noto Sans CJK JP", "Noto Sans JP", "IPAGothic", "IPAexGothic"],
    serif: ["MS Mincho", "MS PMincho", "Yu Mincho", "Hiragino Mincho ProN", "Noto Serif CJK JP", "Noto Serif JP", "IPAMincho", "IPAexMincho"],
  },
  kr: {
    sans: ["Malgun Gothic", "Apple SD Gothic Neo", "NanumGothic", "Gulim", "Dotum", "Noto Sans CJK KR", "Noto Sans KR"],
    serif: ["Batang", "AppleMyungjo", "NanumMyeongjo", "Noto Serif CJK KR", "Noto Serif KR"],
  },
} as const satisfies Readonly<Record<Region, unknown>>;

/** Families of the same widths, or drawn for the same use: one stands in for another. */
const TWINS: readonly (readonly string[])[] = [
  ["Arial", "Helvetica", "Helvetica Neue", "Liberation Sans", "Arimo", "Nimbus Sans"],
  ["Times New Roman", "Times", "Liberation Serif", "Tinos", "Nimbus Roman", "Nimbus Roman No9 L", "NimbusRomNo9L-Regu"],
  ["Courier New", "Courier", "Liberation Mono", "Cousine", "Nimbus Mono PS"],
  ["Arial Narrow", "Liberation Sans Narrow"],
  ["Calibri", "Carlito"],
  ["Cambria", "Caladea"],
  ["Georgia", "Gelasio"],
  ...Object.values(EAST).flatMap(({ sans, serif }) => [sans, serif]),
];

const PLAIN = {
  sans: ["Arial", "Helvetica", "Helvetica Neue", "Liberation Sans", "Arimo", "Noto Sans", "DejaVu Sans", "Arial Unicode MS", "Calibri", "Carlito", "Arial Narrow", "Liberation Sans Narrow"],
  serif: ["Times New Roman", "Times", "Liberation Serif", "Tinos", "Noto Serif", "DejaVu Serif", "Cambria", "Caladea", "Georgia", "Gelasio"],
  fixed: ["Courier New", "Courier", "Liberation Mono", "Cousine", "Noto Sans Mono", "DejaVu Sans Mono"],
} as const;
const WIDE: Readonly<Record<Region, { readonly sans: readonly string[]; readonly serif: readonly string[] }>> = {
  sc: { sans: [...EAST.sc.sans, "STHeiti", "WenQuanYi Zen Hei", "WenQuanYi Micro Hei", "Droid Sans Fallback"], serif: [...EAST.sc.serif, "AR PL UMing CN"] },
  tc: { sans: [...EAST.tc.sans, "WenQuanYi Zen Hei", "Droid Sans Fallback"], serif: [...EAST.tc.serif, "AR PL UMing TW"] },
  jp: { sans: [...EAST.jp.sans, "TakaoGothic", "VL Gothic"], serif: [...EAST.jp.serif, "TakaoMincho"] },
  kr: EAST.kr,
};

/** The family itself, then those that stand in for it. */
export function withTwins(family: string): string[] {
  const key = nameKey(family);
  const twins = TWINS.find((t) => t.some((n) => nameKey(n) === key)) ?? [];
  return [family, ...twins.filter((n) => nameKey(n) !== key)];
}

/** The families to set letters in where nothing names one: by script and style, the other style's last. */
export function usual(region: Region | null, style: Style): readonly string[] {
  if (region !== null) {
    const { sans, serif } = WIDE[region];
    return style.serif ? [...serif, ...sans] : [...sans, ...serif];
  }
  if (style.fixed) return [...PLAIN.fixed, ...PLAIN.sans];
  return style.serif ? [...PLAIN.serif, ...PLAIN.sans] : [...PLAIN.sans, ...PLAIN.serif];
}

const SERIFS = /serif|roman|times|song|sung|ming|myeong|myung|batang|min(?![a-z])|mincho|明朝|宋|명조|바탕/iu;
/** What a font's name says of its style. */
const styleIn = (name: string): Style => ({
  bold: /bold|black|heavy|W[6-9]\b/iu.test(name),
  italic: /italic|oblique/iu.test(name),
  serif: SERIFS.test(name) && !/sans/iu.test(name),
  fixed: /mono|courier/iu.test(name),
});

/** The face to ask for where a font is known by its name alone: its own family, its twins, then the usual ones for the letters. */
export function inPlaceOf(name: string, text: string): FaceAsk {
  const style = styleIn(name);
  const region = [...text].some(isWide) ? regionOf(text, "", null) : null;
  return { families: [...withTwins(name), ...usual(region, style)], style, text };
}

/** A font whose name says nothing of its face: one a printer driver numbers. */
export const nameless = (name: string): boolean => /^(?:[A-Z]{6}\+)?(?:CIDFont\+)?F\d+$/u.test(name);

/** Letters that tell how wide a face is, at the least. */
const TELL = 5;

/** How far a face's letters are from as wide as `widths`, at a size of one; null where too few can be told. */
export function widthsApart(face: Sfnt, widths: readonly (readonly [ch: string, wide: number])[]): number | null {
  const both = widths.flatMap(([ch, w]) => {
    const glyph = /[\p{L}\p{N}]/u.test(ch) && w > 0 ? face.glyphOf(ch.codePointAt(0) ?? 0) : 0;
    return glyph === 0 ? [] : [Math.abs(face.advance(glyph).width / face.unitsPerEm - w)];
  });
  return both.length < TELL ? null : both.reduce((n, x) => n + x, 0) / both.length;
}
