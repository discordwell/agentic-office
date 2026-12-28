// A heading style new to the document, given in one batch to paragraphs set apart by hand (bold, italic, a colour or a
// larger size than the body's), keeps their look: for each of colour, weight and slant, the value most of them share,
// a tie going to the first in the document's order, and the body's font. The batch's order does not count. That holds
// where the write adds Word's built-in or the file defines the style as Word draws it when a file brings none (WORD);
// a style a template gave a look of its own keeps it, and its lines take it. Its size stays the style's, which rises
// by level. Where the document already has headings of another level, the new level follows them (styles/builtins.ts).
import type { AnchorId } from "@agentic-office/types";
import type { Definition } from "../styles/define.ts";
import { builtinNamed, builtinStyle, type HandLook } from "../styles/builtins.ts";
import {
  effectiveProps,
  facesDrawn,
  findStyle,
  mergeProps,
  styleHeadingLevel,
  withFaces,
  type Faces,
  type RunProps,
  type StyleDef,
  type StyleSheet,
  type ThemeLink,
} from "../styles/index.ts";
import { attr, child, type Named, type WBlock, type WDoc, type WPara } from "../wml/index.ts";
import { locateTarget, textParagraph, type Context } from "./targets.ts";

/**
 * Word's look of Heading 1 to 9 and Title when a file brings none, by version: 2007 and 2010, 2013, 2016 to 2021,
 * and 365 since 2023, each in its theme's accent 1 and its shades, or a grey: as each version draws a blank
 * document, not taken from its files. The 2007 and 365 rows are inference. Each look is its size in half-points (0:
 * the body's), its colour (-: none), then b and i where it is bold or italic.
 */
const WORD: Readonly<Record<string, readonly string[]>> = {
  Heading1: ["28 365F91 b", "32 2E74B5", "32 2F5496", "40 0F4761"],
  Heading2: ["26 4F81BD b", "26 2E74B5", "26 2F5496", "32 0F4761"],
  Heading3: ["0 4F81BD b", "24 1F4D78", "24 1F3763", "28 0F4761"],
  Heading4: ["0 4F81BD bi", "0 2E74B5 i", "0 2F5496 i", "0 0F4761 i"],
  Heading5: ["0 243F60", "0 2E74B5", "0 2F5496", "0 0F4761"],
  Heading6: ["0 243F60 i", "0 1F4D78", "0 1F3763", "0 595959 i"],
  Heading7: ["0 404040 i", "0 1F4D78 i", "0 1F3763 i", "0 595959"],
  Heading8: ["20 404040", "21 272727", "21 272727", "0 272727 i"],
  Heading9: ["20 404040 i", "21 272727 i", "21 272727 i", "0 272727"],
  Title: ["52 17365D", "56 -", "56 -", "56 -"],
};
/** Word's heading faces, besides the theme's heading font and none (the body's). */
const WORD_FACES = new Set(["calibri light", "aptos display", "cambria"]);

/** Whether a style the file defines is drawn as Word draws built-in `id` when a file brings none, by its own w:rPr. */
function drawnAsWord(def: StyleDef, id: string): boolean {
  const own = def.rPr;
  const slot = own.fonts?.ascii ?? own.fonts?.hAnsi;
  const face = slot === undefined ? own.font : "face" in slot ? slot.face : undefined;
  const themed = slot !== undefined && "theme" in slot && slot.theme.startsWith("major");
  if (!themed && face !== undefined && !WORD_FACES.has(face.toLowerCase())) return false;
  const colour = own.color === undefined || own.color === "auto" ? "-" : own.color.toUpperCase();
  return (WORD[id] ?? []).some((look) => {
    const [half, hex, marks = ""] = look.split(" ");
    return (
      (own.sz ?? "0") === half &&
      colour === hex &&
      (own.b === true) === marks.includes("b") &&
      (own.i === true) === marks.includes("i")
    );
  });
}

/** Whether style `id` is a heading style or the Title that the rule may give a look: one Word or this write draws. */
function isHeading(sheet: StyleSheet, id: string): boolean {
  const def = sheet.byId.get(id);
  const builtin = builtinNamed(def?.name ?? id, "paragraph")?.id ?? "";
  return builtin in WORD && (def === undefined || drawnAsWord(def, builtin));
}

const black = (c: string | undefined): boolean => c === undefined || c === "auto" || c === "000000";
const half = (p: RunProps): number => Number(p.sz ?? "22");

/** A paragraph the batch gives a style: its anchor, the paragraph, and its story's elements. */
export interface StyleLine {
  readonly anchor: AnchorId;
  readonly p: WPara;
  readonly n: Named;
}

/** The paragraphs the batch gives style `id`, `self` among them, in the document's order. */
export function styleLines(c: Context, id: string, self: StyleLine): StyleLine[] {
  const sheet = c.wdoc.sheet;
  const idOf = (name: string): string | undefined => {
    const found = findStyle(sheet, name, "paragraph");
    return found.ok ? found.style.id : builtinStyle(sheet, name, "paragraph")?.id;
  };
  const others = (c.batch ?? []).flatMap((op): StyleLine[] => {
    if (op.op !== "set_style" || op.anchor === self.anchor || idOf(op.style) !== id) return [];
    const t = locateTarget(c, op.anchor);
    if (!t.ok) return [];
    const p = textParagraph(c, t.value);
    const n = c.wdoc.stories.find((s) => s.part === t.value.story.story.part)?.named;
    return p.ok && n !== undefined ? [{ anchor: op.anchor, p: p.value, n }] : [];
  });
  const at = (l: StyleLine) => c.bound.at.get(l.anchor) ?? { story: 0, block: 0 };
  return [self, ...others].sort((a, b) => at(a).story - at(b).story || at(a).block - at(b).block);
}

/** The theme link of the colour run `run` sets itself, where it names one. */
function themeOf(n: Named, run: number): ThemeLink | undefined {
  const rPr = child(n, run, "w:rPr");
  const el = rPr < 0 ? -1 : child(n, rPr, "w:color");
  const color = el < 0 ? undefined : attr(n, el, "w", "themeColor");
  if (color === undefined) return undefined;
  const shade = attr(n, el, "w", "themeShade");
  const tint = attr(n, el, "w", "themeTint");
  return {
    color,
    ...(shade === undefined ? {} : { shade }),
    ...(tint === undefined ? {} : { tint }),
  };
}

/** A line's look as the rule reads it, and whether it stands apart from the body by hand. */
function lineLook(
  sheet: StyleSheet,
  l: StyleLine,
): { readonly look: HandLook; readonly apart: boolean } {
  const found = l.p.pieces.find((x) => x.k === "text" && x.text.trim() !== "");
  const words = found?.k === "text" ? found : undefined;
  const body = effectiveProps(sheet, sheet.defaultParagraph, null, {});
  const own = words?.props ?? body;
  const color = black(own.color) ? null : (own.color ?? null);
  const theme = color === null || words === undefined ? undefined : themeOf(l.n, words.run);
  const look = {
    color,
    ...(theme === undefined ? {} : { theme }),
    bold: own.b === true,
    italic: own.i === true,
  };
  const coloured = color !== null && color !== body.color;
  return { look, apart: look.bold || look.italic || coloured || half(own) > half(body) };
}

/** The look most of `looks` share by `key`, a tie going to the first in their order: the document's. */
function most(looks: readonly HandLook[], key: (x: HandLook) => string): HandLook {
  const count = (x: HandLook): number => looks.filter((y) => key(y) === key(x)).length;
  return looks.reduce((best, x) => (count(x) > count(best) ? x : best));
}

function blocksOf(bs: readonly WBlock[]): WPara[] {
  return bs.flatMap((b) =>
    b.k === "p"
      ? [b]
      : b.k === "sdt"
        ? blocksOf(b.blocks)
        : b.rows.flatMap((r) => r.cells.flatMap((c) => blocksOf(c.blocks))),
  );
}

/** The document's paragraphs, every story's. */
export const parasOf = (wdoc: WDoc): WPara[] => wdoc.stories.flatMap((s) => blocksOf(s.blocks));

/**
 * The look heading style `id` takes as the batch first gives it to `lines`: for each of colour, weight and slant, the
 * value most of them share, and bold where that look and the style's size would draw it as the body, since a
 * heading stands apart. Where one stands apart by hand, no paragraph has the style yet and, for a heading level,
 * none has another level; null otherwise.
 */
export function headLook(c: Context, id: string, lines: readonly StyleLine[]): HandLook | null {
  const sheet = c.wdoc.sheet;
  if (!isHeading(sheet, id)) return null;
  const paras = parasOf(c.wdoc);
  if (paras.some((x) => x.styleId === id)) return null;
  const level = styleHeadingLevel(sheet, id);
  const kin = (x: WPara): boolean => {
    const own = x.styleId === null ? null : styleHeadingLevel(sheet, x.styleId);
    return own !== null && own !== level;
  };
  if (level !== null && paras.some(kin)) return null;
  const read = lines.map((l) => lineLook(sheet, l));
  if (!read.some((x) => x.apart)) return null;
  const looks = read.map((x) => x.look);
  const colour = most(looks, (x) => x.color ?? "");
  const look = {
    color: colour.color,
    ...(colour.theme === undefined ? {} : { theme: colour.theme }),
    bold: most(looks, (x) => String(x.bold)).bold,
    italic: most(looks, (x) => String(x.italic)).italic,
  };
  const body = effectiveProps(sheet, sheet.defaultParagraph, null, {});
  const builtin = builtinStyle(sheet, id, "paragraph");
  const own =
    builtin === null ? effectiveProps(sheet, id, null, {}).sz : SIZE.exec(builtin.rPr)?.[1];
  const plain =
    !look.bold &&
    !look.italic &&
    (look.color === null || look.color === body.color) &&
    Number(own ?? body.sz ?? "22") === half(body);
  return plain ? { ...look, bold: true, apart: true } : look;
}

const SIZE = /<w:sz w:val="(\d+)"/u;

/**
 * The body's typefaces, as its default paragraph style resolves them: the one of its Latin letters, for every letter,
 * and each other script's where the body has another.
 */
function bodyFonts(sheet: StyleSheet): { readonly font?: string; readonly fonts?: Faces } {
  const { latin: font, ...others } = facesDrawn(effectiveProps(sheet, sheet.defaultParagraph, null, {}));
  if (font === undefined) return {};
  const own = Object.entries(others).filter(([, face]) => face !== font);
  return { font, ...(own.length === 0 ? {} : { fonts: Object.fromEntries(own) }) };
}

/**
 * What a style the file defines changes to take `look`: its weight, its slant, its colour, the body's typeface; null
 * when it has them already. The run properties for the sheet a receipt reads, and the definition the write makes.
 */
export function restyleTo(
  sheet: StyleSheet,
  id: string,
  look: HandLook,
): { readonly run: RunProps; readonly define: Definition } | null {
  const now = effectiveProps(sheet, id, null, {});
  const body = bodyFonts(sheet);
  const bold = (now.b === true) !== look.bold ? look.bold : undefined;
  const italic = (now.i === true) !== look.italic ? look.italic : undefined;
  const colour =
    (black(now.color) ? null : (now.color ?? null)) !== look.color
      ? (look.color ?? "auto")
      : undefined;
  const faces = body.font !== undefined && now.font !== body.font ? body : undefined;
  if ([bold, italic, colour, faces].every((x) => x === undefined)) return null;
  const run: RunProps = {
    ...(bold === undefined ? {} : { b: bold }),
    ...(italic === undefined ? {} : { i: italic }),
    ...(colour === undefined ? {} : { color: colour }),
    ...(faces === undefined ? {} : withFaces({}, faces)),
  };
  return {
    run,
    define: {
      k: "restyle",
      id,
      set: {},
      inherited: { keep: false, border: false, shade: false },
      first: true,
      run: {
        ...(bold === undefined ? {} : { bold }),
        ...(italic === undefined ? {} : { italic }),
        ...(colour === undefined ? {} : { color: colour }),
        ...(colour === undefined || look.theme === undefined ? {} : { theme: look.theme }),
        ...faces,
      },
    },
  };
}

/** The sheet with style `id`'s own run properties as `run` sets them. */
export function sheetWith(sheet: StyleSheet, id: string, run: RunProps): StyleSheet {
  const def = sheet.byId.get(id);
  if (def === undefined) return sheet;
  const byId = new Map(sheet.byId);
  byId.set(id, { ...def, rPr: mergeProps(def.rPr, run) });
  return { ...sheet, byId };
}
