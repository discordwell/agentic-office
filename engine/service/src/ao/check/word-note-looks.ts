// Footnotes and endnotes that a script put in as plain paragraphs: they print as large as the text above them, though
// the file has a style for notes, which Word gives each one it puts in.
import type { OpenDocument } from "@agentic-office/contracts";
import { NOTE_PARTS, noteStyles, viewOf, type Piece, type StyleSheet, type WBlock, type WPara } from "../../core/index.ts";

export interface PlainNotes {
  readonly kind: "footnote" | "endnote";
  /** What they show in and what the file's style for them would show, in points. */
  readonly size: number;
  readonly would: number;
  /** The id and the name of the style for a note's words. */
  readonly style: { readonly id: string; readonly name: string };
}

/** The size of a run no style gives one, in half points. */
const PLAIN = "20";

const parasIn = (blocks: readonly WBlock[]): WPara[] => blocks.flatMap((b) => (b.k === "p" ? [b] : []));
const texts = (pieces: readonly Piece[]): Extract<Piece, { k: "text" }>[] => pieces.flatMap((p) => (p.k === "text" && /\p{L}/u.test(p.text) ? [p] : []));

/** The size most of these paragraphs' words are in, in half points. */
function sizeOf(paras: readonly WPara[]): number {
  const sizes = paras.flatMap((p) => texts(p.pieces).map((t) => Number(t.props.sz ?? PLAIN)));
  return [...Map.groupBy(sizes, (s) => s)].toSorted(([, a], [, b]) => b.length - a.length)[0]?.[0] ?? 0;
}

function sizeBy(sheet: StyleSheet, id: string | null, seen: readonly string[] = []): number {
  const style = id === null || seen.includes(id) ? undefined : sheet.byId.get(id);
  if (style === undefined) return Number(sheet.defaults.sz ?? PLAIN);
  return style.rPr.sz === undefined ? sizeBy(sheet, style.basedOn, [...seen, style.id]) : Number(style.rPr.sz);
}

/** The notes of a file that have no style of their own, all of a kind, and so stand as large as its text. */
export function plainNotes(doc: OpenDocument): PlainNotes[] {
  const { sheet, stories } = viewOf(doc).wdoc;
  const parasOf = (scope: string): WPara[] => parasIn(stories.find((s) => s.scope === scope)?.blocks ?? []);
  const body = sizeOf(parasOf("body"));
  return (["fn", "en"] as const).flatMap((scope): PlainNotes[] => {
    const id = noteStyles(sheet, NOTE_PARTS[scope]).text;
    const paras = parasOf(scope).filter((p) => texts(p.pieces).length > 0);
    if (id === null || paras.length === 0 || paras.some((p) => p.styleId !== null && p.styleId !== sheet.defaultParagraph)) return [];
    const [size, would] = [sizeOf(paras), sizeBy(sheet, id)];
    if (size < body || would >= body) return [];
    return [{ kind: scope === "fn" ? "footnote" : "endnote", size: size / 2, would: would / 2, style: { id, name: sheet.byId.get(id)?.name ?? id } }];
  });
}
