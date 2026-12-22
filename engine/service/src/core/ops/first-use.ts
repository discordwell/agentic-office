// The receipt note for a style's first use in the document: the look the style brings, in words.
import type { ReceiptNote } from "@agentic-office/contracts";
import {
  edgeOf,
  effectiveProps,
  mergePara,
  readStyles,
  styleParaProps,
  type ParaProps,
  type RunProps,
  type StyleSheet,
} from "../styles/index.ts";
import { builtinXml, type BuiltinStyle, type HandLook } from "../styles/builtins.ts";
import { nameElements, type WBlock, type WDoc, type WPara } from "../wml/index.ts";
import { tokenizeXml } from "../xml/index.ts";
import type { StyleLine } from "./first-look.ts";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

/** Whether a paragraph has style `id`: one that names no style has the sheet's default, `plain`. */
function used(blocks: readonly WBlock[], id: string, plain: string | null): boolean {
  return blocks.some((b) =>
    b.k === "p"
      ? (b.styleId ?? plain) === id
      : b.k === "sdt"
        ? used(b.blocks, id, plain)
        : b.rows.some((r) => r.cells.some((c) => used(c.blocks, id, plain))),
  );
}

/** A look in words: "Calibri Light 16 pt colour 2F5496", "Calibri 12 pt bold italic black". */
function words(p: RunProps): string {
  const color =
    p.color === undefined || p.color === "auto" || p.color === "000000"
      ? "black"
      : `colour ${p.color}`;
  return [
    p.font,
    p.sz === undefined ? null : `${Number(p.sz) / 2} pt`,
    p.b === true ? "bold" : null,
    p.i === true ? "italic" : null,
    color,
  ]
    .filter((x): x is string => x !== null && x !== undefined)
    .join(" ");
}

/** A paragraph's alignment as a note names it: w:jc's start and end read as left and right. */
function alignOf(p: ParaProps): "left" | "center" | "right" | "justify" {
  const align = edgeOf(p.align ?? "left", p.bidi);
  if (align === "center") return "center";
  if (align === "right" || align === "end") return "right";
  return align === "both" || align === "distribute" ? "justify" : "left";
}

/** The sheet with the style `id` defined as `xml` writes it. */
export function withStyle(sheet: StyleSheet, id: string, xml: string): StyleSheet {
  const parsed = tokenizeXml(`<w:styles xmlns:w="${W}">${xml}</w:styles>`);
  if (!parsed.ok) return sheet;
  const def = readStyles(nameElements(parsed.tokens)).byId.get(id);
  return def === undefined ? sheet : { ...sheet, byId: new Map([...sheet.byId, [id, def]]) };
}

/** The sheet with built-in style `s` defined as the write will add it, in `hand`'s look when given. */
export const withBuiltin = (
  sheet: StyleSheet,
  s: BuiltinStyle,
  hand: HandLook | null = null,
): StyleSheet => withStyle(sheet, s.id, builtinXml(sheet, s, hand));

const colourOf = (p: RunProps): string | null =>
  p.color === undefined || p.color === "auto" || p.color === "000000" ? null : p.color;
/** Whether a paragraph drawn as `was` changes colour, weight or slant drawn as `now`. */
const recoloured = (was: RunProps, now: RunProps): boolean =>
  colourOf(was) !== colourOf(now) ||
  (was.b === true) !== (now.b === true) ||
  (was.i === true) !== (now.i === true);

/**
 * The note for the paragraphs `lines` given style `id` (shown as `shown`), in the document's order, or null when a
 * paragraph of the document has it already: the first one's look before, and each other's whose colour, weight or
 * slant the style changes. `sheet`: the styles as the write leaves them, a style it adds or changes included; `apart`:
 * the style was made bold only to stand apart from the body.
 */
export function firstUse(
  wdoc: WDoc,
  id: string,
  shown: string,
  lines: readonly StyleLine[],
  sheet: StyleSheet = wdoc.sheet,
  apart = false,
): ReceiptNote | null {
  const head = lines[0];
  const plain = wdoc.sheet.defaultParagraph;
  if (head === undefined || wdoc.stories.some((s) => used(s.blocks, id, plain))) return null;
  const was = (p: WPara): RunProps => {
    const text = p.pieces.find((x) => x.k === "text");
    return text !== undefined && "props" in text
      ? text.props
      : effectiveProps(sheet, p.styleId, null, {});
  };
  const draws = effectiveProps(sheet, id, null, {});
  const others = lines
    .slice(1)
    .filter((l) => recoloured(was(l.p), draws))
    .map((l) => ({ anchor: l.anchor, was: words(was(l.p)) }));
  const before = lines.map((l) =>
    alignOf(mergePara(styleParaProps(wdoc.sheet, l.p.styleId), l.p.para)),
  );
  const agreed = before.every((a) => a === before[0]) ? before[0] : undefined;
  const after = alignOf(styleParaProps(sheet, id));
  const defined = wdoc.sheet.byId.has(id) ? words(effectiveProps(wdoc.sheet, id, null, {})) : null;
  return {
    note: "style_first_use",
    style: shown,
    anchor: head.anchor,
    draws: words(draws),
    was: words(was(head.p)),
    ...(agreed === undefined || agreed === after ? {} : { align: agreed }),
    ...(others.length === 0 ? {} : { others }),
    ...(defined === null ? {} : { defined }),
    ...(apart ? { apart: true as const } : {}),
  };
}
