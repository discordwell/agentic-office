// How a new line looks where nothing says so: as the page's nearest lines of its kind do, a text line's or a heading's,
// or on a page with none as the file's nearest pages set them. The fonts are the file's own, one for the wide letters
// of the East and one for the rest, as the line draws each.
import type { DrawFont } from "../fill/fonts.ts";
import { fontFrom } from "../fill/fonts.ts";
import { arrayOf, numOf, type ObjectDoc } from "../objects/index.ts";
import { at, resolve, type PageModel, type PdfModel, type TextBlock, type TextLine, type TextSpan } from "../read/index.ts";
import type { Page } from "../words/page.ts";
import { isWide, type Class } from "./script.ts";
import type { Style } from "./shelf.ts";

export interface Look {
  readonly size: number;
  /** "#rrggbb". */
  readonly colour: string;
  readonly style: Style;
  /** The file's font that draws each class of letters there; null where it cannot be told, or none does. */
  readonly fonts: Readonly<Record<Class, DrawFont | null>>;
  /** From one line of the text to the next, in sizes. */
  readonly leading: number;
}

const SERIF = /serif|times|roman|romno|song|sun|ming|mincho|batang|myungjo|myeongjo|georgia|garamond|cambria|century|palatino|book/iu;
/** TeX's own fonts: Computer Modern, serif but for its SS and TT; its bitmaps have a number for a name. */
const TEX = /^(?:(?:CM|SF|EC|TC)(?!SS|TT)[A-Z]{1,4}\d+|F\d+)$/u;
/** Its typewriter faces, upright, slanted and italic. */
const TEX_FIXED = /^(?:CM|SF|EC|TC)(?:V?TT|SLTT|ITT|ST|TCSC)\d+$/u;
const SANS = /sans|gothic|arial|helvet/iu;
const [FIXED_FLAG, SERIF_FLAG, ITALIC_FLAG] = [1, 2, 64];

/** A font's style, by its name and what its descriptor says. */
export function styleBy(doc: ObjectDoc, font: DrawFont, bold: boolean): Style {
  const own = resolve(doc, font.entry);
  const inner = font.twoByte ? resolve(doc, (arrayOf(at(doc, own, "DescendantFonts")) ?? [])[0]) : own;
  const flags = numOf(at(doc, at(doc, inner, "FontDescriptor"), "Flags")) ?? 0;
  const name = font.baseFont.replace(/^[A-Z]{6}\+/u, "");
  return {
    bold,
    italic: (flags & ITALIC_FLAG) !== 0 || /ital|obliq/iu.test(name) || /[a-z-]It$/u.test(name),
    serif: !SANS.test(name) && ((flags & SERIF_FLAG) !== 0 || SERIF.test(name) || TEX.test(name)),
    fixed: (flags & FIXED_FLAG) !== 0 || /courier|mono|consol|nimbusmon/iu.test(name) || TEX_FIXED.test(name),
  };
}

const lettersOf = (s: TextSpan): number => s.text.replace(/\s/gu, "").length;

/** The look most letters of some lines have. */
export function lookOf(doc: ObjectDoc, lines: readonly TextLine[], leading: number): Look | null {
  const spans = lines.flatMap((l) => l.spans.filter((s) => lettersOf(s) > 0));
  const most = <T>(of: (s: TextSpan) => T, among: readonly TextSpan[]): T | null => {
    const count = new Map<T, number>();
    for (const s of among) count.set(of(s), (count.get(of(s)) ?? 0) + lettersOf(s));
    return [...count].sort((a, b) => b[1] - a[1])[0]?.[0] ?? null;
  };
  const size = most((s) => Math.round(s.size * 10) / 10, spans);
  if (size === null) return null;
  const main = spans.filter((s) => Math.abs(s.size - size) < 0.1);
  const fontOf = (cls: Class): DrawFont | null => {
    const ref = most((s) => s.font, main.filter((s) => s.font !== null && [...s.text].some((ch) => ch.trim() !== "" && isWide(ch) === (cls === "wide"))));
    return ref === null ? null : fontFrom(doc, "AOFace", { t: "ref", v: ref });
  };
  const fonts = { wide: fontOf("wide"), plain: fontOf("plain") };
  const bold = most((s) => s.bold, main) ?? false;
  const one = fonts.plain ?? fonts.wide;
  return {
    size,
    colour: most((s) => s.color, main) ?? "#000000",
    style: one === null ? { bold, italic: false, serif: false, fixed: false } : styleBy(doc, one, bold),
    fonts,
    leading,
  };
}

/** The look some letters of the line `k` of page `p` have, by PDFium's index, their fonts as the page's content draws them. */
export function lookOfLetters(doc: ObjectDoc, p: Page, k: number, letters: readonly number[]): Look | null {
  const on = new Set(letters);
  const spans = p.page.lines[k]?.spans.flatMap((s) => {
    const n = [...on].filter((i) => i >= s.chars.first && i < s.chars.first + s.chars.count).length;
    return n === 0 ? [] : [{ s, n }];
  });
  const main = spans?.reduce((a, b) => (b.n > a.n ? b : a), spans[0] as (typeof spans)[number])?.s;
  if (main === undefined) return null;
  const fontOf = (cls: Class): DrawFont | null => {
    const count = new Map<DrawFont, number>();
    for (const i of on) {
      const [ch, font] = [p.chars[i]?.ch ?? "", p.glyphs[i]?.[0]?.show.state.font];
      if (font != null && ch.trim() !== "" && isWide(ch) === (cls === "wide")) count.set(font, (count.get(font) ?? 0) + 1);
    }
    return [...count].sort((a, b) => b[1] - a[1])[0]?.[0] ?? null;
  };
  const fonts = { wide: fontOf("wide"), plain: fontOf("plain") };
  const one = fonts.plain ?? fonts.wide;
  const style = one === null ? { bold: main.bold, italic: false, serif: false, fixed: false } : styleBy(doc, one, main.bold);
  return { size: main.size, colour: main.color, style, fonts, leading: 1.25 };
}

/** Letters too light to read on white paper: a button's, or a dark heading row's. */
const light = (l: TextLine): boolean =>
  l.spans.every((s) => [1, 3, 5].every((k) => Number.parseInt(s.color.slice(k, k + 2), 16) > 0xc8));

const HEADINGS: ReadonlySet<string> = new Set(["heading"]);
const TEXT: ReadonlySet<string> = new Set(["paragraph", "list_item", "other"]);

/** The level lines of a block that a reader sees on white paper. */
export const linesOf = (page: PageModel, b: TextBlock): TextLine[] =>
  b.lines.flatMap((k) => {
    const l = page.lines[k];
    return l === undefined || l.dir !== 0 || l.invisible || light(l) || l.text.trim() === "" ? [] : [l];
  });

/** From one baseline to the next in a paragraph, in sizes; null for one of a line, or of entries set well apart. */
function leadingOf(lines: readonly TextLine[]): number | null {
  const steps = lines.slice(1).map((l, k) => l.base - (lines[k]?.base ?? l.base));
  const size = Math.max(1, ...lines.flatMap((l) => l.spans.map((s) => s.size)));
  const least = Math.min(...steps.filter((d) => d > 0.9 * size));
  return Number.isFinite(least) && least < 1.7 * size ? least / size : null;
}

/** The look of the file's lines of a kind nearest a place: on its page before block `from` first, then after, then on other pages. */
export function nearestLook(
  doc: ObjectDoc,
  model: PdfModel,
  page: PageModel,
  from: number,
  kind: "heading" | "text",
): Look | null {
  const wanted = kind === "heading" ? HEADINGS : TEXT;
  const own = page.blocks.map((b, k) => ({ page, b, off: k < from ? from - 1 - k : 1000 + k }));
  const here = model.pages.indexOf(page);
  const others = [...model.pages.keys()]
    .filter((k) => k !== here)
    .sort((a, b) => Math.abs(a - here) - Math.abs(b - here))
    .slice(0, 12);
  for (const list of [own.sort((a, b) => a.off - b.off), ...others.map((k) => {
    const p = model.pages[k];
    return p === undefined ? [] : p.blocks.map((b) => ({ page: p, b, off: 0 }));
  })]) {
    const near = list.filter((x) => wanted.has(x.b.kind) && linesOf(x.page, x.b).length > 0);
    // On the page itself the nearest one tells; on another, what most of its text looks like.
    const some = list === own ? near.slice(0, 1) : near;
    const lines = some.flatMap((x) => linesOf(x.page, x.b));
    const step = some.map((x) => leadingOf(linesOf(x.page, x.b))).find((s) => s !== null) ?? null;
    const look = lines.length === 0 ? null : lookOf(doc, lines, step ?? 1.25);
    if (look !== null) return look;
  }
  return null;
}
