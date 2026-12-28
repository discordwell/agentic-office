// What one version of a deck put in, by what it says: a comparison of the other version with the deck both come from knows
// it there, as when the two were joined before, and does not take it for something of the old deck written anew.
import type { SlideKey } from "@agentic-office/types";
import type { DeckModel, SlideModel, TextBody } from "../pml/index.ts";
import { plainText } from "../pieces/text.ts";
import type { DeckDiff } from "./deck.ts";
import { piecesIn, wordsIn, type PieceAt } from "./pair-pieces.ts";
import type { SideCtx } from "./ctx.ts";
import type { BodyDiff } from "./text.ts";

/** Things of one kind, each by what it says: the new ones, and what those of the old deck became. */
export interface Said {
  readonly added: ReadonlySet<string>;
  /** What one of the old deck says in it, by what it says in the version. */
  readonly was: ReadonlyMap<string, string>;
  /** Of lines: those that the version cut, each with its pieces. */
  readonly cuts?: readonly { readonly whole: string; readonly pieces: readonly string[] }[];
  /** Of lines that read alike in one body, which ones the version took out, by `whichOf`. */
  readonly gone?: ReadonlySet<string>;
  /** Whether it put in an empty line. */
  readonly spaced?: boolean;
}
/** A line by its words and which one it is among those of its body that read so. */
export const whichOf = (lines: readonly string[], n: number): string => `${lines.slice(0, n).filter((x) => x === lines[n]).length} ${lines[n] ?? ""}`;
export interface News {
  /** The words of each new slide, by its id. */
  readonly slides: ReadonlyMap<SlideKey, string>;
  /** The slides of the old deck that the version has no more. */
  readonly gone: ReadonlySet<SlideKey>;
  /** By the slides of the old deck, what the version put in on each and made of what stood there. */
  readonly on: ReadonlyMap<SlideKey, NewsOnSlide>;
}
export interface NewsOnSlide {
  /** Boxes as they are written, but for their ids. */
  readonly boxes: Said;
  readonly lines: Said;
  /** The words of rows and of columns, a cell after the other. */
  readonly cells: Said;
}

/** What stands between the cells of a row's or a column's words. */
export const BETWEEN = " ⇥ ";
export const wordsOfSlide = (s: SlideModel): string => piecesIn(s.pieces).map((p) => wordsIn(p.piece)).join("\n");
export const bareBox = (side: SideCtx, { piece }: PieceAt): string => side.tokens(piece.src.part).source.slice(piece.src.from, piece.src.to).replace(/<p:cNvPr id="\d+"| r:\w+="[^"]*"/gu, "");

/** `d`: from the deck both come from to the version. */
export function newsOf(d: DeckDiff): News {
  const deck: DeckModel = d.ctx.b.s.deck;
  const made = (): { readonly added: Set<string>; readonly was: Map<string, string>; readonly cuts: { readonly whole: string; readonly pieces: readonly string[] }[]; readonly gone: Set<string>; spaced: boolean } => ({ added: new Set(), was: new Map(), cuts: [], gone: new Set(), spaced: false });
  const on = new Map<SlideKey, NewsOnSlide>();
  const body = (lines: ReturnType<typeof made>, diff: BodyDiff | null, from: TextBody | null, to: TextBody | null): void => {
    if (diff === null) return;
    const said = (text: TextBody | null, n: number): string => (text?.paragraphs[n] === undefined ? "" : plainText(text.paragraphs[n]));
    const all = (from?.paragraphs ?? []).map(plainText);
    for (const n of diff.gone) lines.gone.add(whichOf(all, n));
    for (const { a, b } of diff.cuts) if (a.length === 1) lines.cuts.push({ whole: said(from, a[0] ?? 0), pieces: b.map((n) => said(to, n)) });
    for (const n of diff.added)
      if (said(to, n).trim() === "") lines.spaced = true;
      else lines.added.add(said(to, n));
    for (const k of diff.pairs) if (k.regions.length > 0 && said(from, k.a).trim() !== "" && said(to, k.b).trim() !== "") lines.was.set(said(to, k.b), said(from, k.a));
  };
  for (const s of d.slides) {
    const [boxes, lines, cells] = [made(), made(), made()];
    const key = d.ctx.a.s.deck.slides[s.a]?.key;
    if (key !== undefined) on.set(key, { boxes, lines, cells });
    for (const p of s.sheet.added) boxes.added.add(bareBox(d.ctx.b, p));
    if (typeof s.notes !== "string") body(lines, s.notes, d.ctx.a.s.deck.slides[s.a]?.notes?.body ?? null, deck.slides[s.b]?.notes?.body ?? null);
    for (const p of s.sheet.pieces) {
      const [from, to] = [p.a.piece, p.b.piece];
      boxes.was.set(bareBox(d.ctx.b, p.b), bareBox(d.ctx.a, p.a));
      body(lines, p.body, from.text, to.text);
      if (p.table === null || from.table === null || to.table === null) continue;
      const { rows, cols, cells: changed } = p.table;
      const words = (table: typeof from.table, axis: "row" | "col", n: number): string =>
        (axis === "row" ? table.cols.map((_, c) => table.rows[n]?.cells[c]) : table.rows.map((r) => r.cells[n])).map((cell) => (cell?.text.paragraphs ?? []).map(plainText).join("↵")).join(BETWEEN);
      for (const r of rows.added) cells.added.add(words(to.table, "row", r));
      for (const c of cols.added) cells.added.add(words(to.table, "col", c));
      for (const c of changed) body(lines, c.body, from.table.rows[c.row]?.cells[c.col]?.text ?? null, to.table.rows[c.rowB]?.cells[c.colB]?.text ?? null);
      for (const c of changed) cells.was.set(words(to.table, "row", c.rowB), words(from.table, "row", c.row)).set(words(to.table, "col", c.colB), words(from.table, "col", c.col));
    }
  }
  return { slides: new Map(d.added.flatMap((k) => (deck.slides[k] === undefined ? [] : [[deck.slides[k].key, wordsOfSlide(deck.slides[k])] as const]))), gone: new Set(d.gone.flatMap((k) => d.ctx.a.s.deck.slides[k]?.key ?? [])), on };
}
