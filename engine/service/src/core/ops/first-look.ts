// A heading style new to the document, given to a paragraph set apart by hand (bold, a colour or a larger size than
// the body's), keeps that paragraph's look: the style takes its colour and its weight, and the body's font, where the
// write adds Word's built-in or the file defines the style as Word draws it when a file brings none (WORD). A style a
// template gave a look of its own keeps it, and its lines take it. Its size stays the style's, which rises by level.
// Where the document already has headings of another level, the new level follows them (styles/builtins.ts).
import type { Definition } from "../styles/define.ts";
import { builtinNamed, type HandLook } from "../styles/builtins.ts";
import {
  effectiveProps,
  mergeProps,
  styleHeadingLevel,
  type RunProps,
  type StyleDef,
  type StyleSheet,
} from "../styles/index.ts";
import type { WBlock, WDoc, WPara } from "../wml/index.ts";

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

/** The look of the paragraph's words, where they stand apart from the body's; null where they do not. */
function standsApart(sheet: StyleSheet, p: WPara): HandLook | null {
  const words = p.pieces.find((x) => x.k === "text" && x.text.trim() !== "");
  if (words === undefined || words.k !== "text") return null;
  const body = effectiveProps(sheet, sheet.defaultParagraph, null, {});
  const own = words.props;
  const colour = black(own.color) ? null : (own.color ?? null);
  const apart =
    own.b === true || (colour !== null && colour !== body.color) || half(own) > half(body);
  return apart ? { color: colour, bold: own.b === true } : null;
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
const parasOf = (wdoc: WDoc): WPara[] => wdoc.stories.flatMap((s) => blocksOf(s.blocks));

/**
 * The look a heading style `id` takes as it is first given to paragraph `p`: the paragraph's, where it stands apart
 * by hand, no paragraph has the style yet and, for a heading level, none has another level; null otherwise.
 */
export function firstLook(wdoc: WDoc, sheet: StyleSheet, id: string, p: WPara): HandLook | null {
  if (!isHeading(sheet, id)) return null;
  const paras = parasOf(wdoc);
  if (paras.some((x) => x.styleId === id)) return null;
  const level = styleHeadingLevel(sheet, id);
  const kin = (x: WPara): boolean => {
    const own = x.styleId === null ? null : styleHeadingLevel(wdoc.sheet, x.styleId);
    return own !== null && own !== level;
  };
  if (level !== null && paras.some(kin)) return null;
  return standsApart(wdoc.sheet, p);
}

/** The body's typeface, as its default paragraph style resolves it. */
const bodyFont = (sheet: StyleSheet): string | undefined =>
  effectiveProps(sheet, sheet.defaultParagraph, null, {}).font;

/**
 * What a style the file defines changes to take `look`: its weight, its colour, the body's typeface; null when it
 * has them already. The run properties for the sheet a receipt reads, and the definition the write makes.
 */
export function restyleTo(
  sheet: StyleSheet,
  id: string,
  look: HandLook,
): { readonly run: RunProps; readonly define: Definition } | null {
  const now = effectiveProps(sheet, id, null, {});
  const face = bodyFont(sheet);
  const bold = (now.b === true) !== look.bold ? look.bold : undefined;
  const colour =
    (black(now.color) ? null : (now.color ?? null)) !== look.color
      ? (look.color ?? "auto")
      : undefined;
  const font = face !== undefined && now.font !== face ? face : undefined;
  if (bold === undefined && colour === undefined && font === undefined) return null;
  const run: RunProps = {
    ...(bold === undefined ? {} : { b: bold }),
    ...(colour === undefined ? {} : { color: colour }),
    ...(font === undefined
      ? {}
      : {
          font,
          fonts: {
            ascii: { face: font },
            hAnsi: { face: font },
            eastAsia: { face: font },
            cs: { face: font },
          },
        }),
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
        ...(colour === undefined ? {} : { color: colour }),
        ...(font === undefined ? {} : { font }),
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
