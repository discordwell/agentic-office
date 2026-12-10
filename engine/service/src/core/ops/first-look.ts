// A heading style new to the document, given to a paragraph set apart by hand (bold, a colour or a larger size than
// the body's), keeps that paragraph's look: the style takes its colour and its weight, and the body's font, whether the
// file defines the style or the write adds Word's built-in. Its size stays the style's, which rises by level. Where
// the document already has headings of another level, the new level follows them instead (styles/builtins.ts).
import type { Definition } from "../styles/define.ts";
import { builtinNamed, type HandLook } from "../styles/builtins.ts";
import {
  effectiveProps,
  mergeProps,
  styleHeadingLevel,
  type RunProps,
  type StyleSheet,
} from "../styles/index.ts";
import type { WBlock, WDoc, WPara } from "../wml/index.ts";

/** The built-in heading styles the rule covers, by id: Heading 1 to 9 and Title. */
const HEADINGS = new Set(["Title", ...[1, 2, 3, 4, 5, 6, 7, 8, 9].map((n) => `Heading${n}`)]);

/** Whether style `id` is one of Word's heading styles or its Title, by its name. */
function isHeading(sheet: StyleSheet, id: string): boolean {
  const name = sheet.byId.get(id)?.name ?? id;
  return HEADINGS.has(builtinNamed(name, "paragraph")?.id ?? "");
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
