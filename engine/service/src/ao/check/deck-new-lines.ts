// Lines put into a list of a slide, and rows put into a table, by a script that writes their words alone: they show in
// the size, colour and face of the layout, where every line beside them has one look of its own. Nothing is said of a
// line that was given any look, which somebody chose.
import { boldRows, type RowCell } from "./bold-rows.ts";
import type { DeckModel, PieceModel, SlideModel, TextBody } from "../../core/pml/index.ts";
import { paraLook, SAME_PT, type Both, type Look } from "./deck-lost-looks.ts";
import { bodyWords, slideName } from "./deck-things.ts";
import { cut, some, type Finding } from "./things.ts";

type Shown = Omit<Look, "heavy">;
const isLike = (a: Shown, b: Shown): boolean => Math.abs(a.sizePt - b.sizePt) < SAME_PT && a.rest === b.rest;

/** So many lines of one look of their own, that of the line next to a new one, make it the look of the list. */
const BESIDE = 2;

interface Bare {
  readonly words: string;
  readonly is: string;
  readonly theirs: string;
}

interface Text {
  readonly words: string;
  readonly look: Shown | null;
  readonly isNew: boolean;
}

/** Of texts that stand under each other, the new ones with no look of their own, where each of the others has one. */
function bareIn(texts: readonly Text[]): Bare[] {
  const shown = texts.flatMap(({ look, ...t }) => (look === null ? [] : [{ ...t, look }]));
  const isBare = (t: (typeof shown)[number]): boolean => t.isNew && !t.look.own;
  const others = shown.filter((t) => !isBare(t));
  if (others.some((o) => !o.look.own)) return [];
  return shown.flatMap((t, k) => {
    const next = isBare(t) ? (shown.slice(0, k).findLast((o) => !isBare(o)) ?? shown.slice(k).find((o) => !isBare(o))) : undefined;
    if (next === undefined || isLike(t.look, next.look) || others.filter((o) => isLike(o.look, next.look)).length < BESIDE) return [];
    return [{ words: t.words, is: t.look.said, theirs: next.look.said }];
  });
}

const parasOf = (b: TextBody): string[] => b.paragraphs.map((p) => bodyWords({ ...b, paragraphs: [p] }));

/** The new lines of a text that stands in both decks. */
function newLines(deck: DeckModel, { slide, was, now }: Both): Bare[] {
  const had = new Set(parasOf(was.body));
  return bareIn(parasOf(now.body).map((words, k) => ({ words, look: paraLook(deck, slide, now, k), isNew: !had.has(words) })));
}

const rowWords = (p: PieceModel, row: number): string[] => (p.table?.rows[row]?.cells ?? []).map((c) => bodyWords(c.text));
/** The rows of a table with more of them than it had, under its heading, whose cells have no look of their own while those of the rows beside them do. */
function newRows(deck: DeckModel, slide: SlideModel, was: PieceModel, now: PieceModel, path: readonly number[]): Bare[] {
  const [old, rows] = [was.table?.rows ?? [], now.table?.rows ?? []];
  if (rows.length <= old.length || was.table?.cols.length !== now.table?.cols.length) return [];
  const had = new Set(old.map((_, r) => rowWords(was, r).join("|")));
  const cells = (now.table?.cols ?? []).map((_, col) =>
    bareIn(rows.flatMap((row, r) => {
      const body = row.cells[col]?.text ?? null;
      return r === 0 || body === null ? [] : [{ words: String(r), look: paraLook(deck, slide, { at: { piece: [...path], cell: [r, col] }, body }, 0), isNew: !had.has(rowWords(now, r).join("|")) }];
    })),
  );
  return [...Map.groupBy(cells.flat(), (b) => b.words)].flatMap(([row, [b]]) => (b === undefined ? [] : [{ ...b, words: rowWords(now, Number(row)).filter((w) => w !== "").join(" | ") }]));
}

/** A table's rows with whether each cell shows bold. */
const shownRows = (deck: DeckModel, slide: SlideModel, p: PieceModel, path: readonly number[]): RowCell[][] =>
  (p.table?.rows ?? []).map((r, row) => r.cells.map(({ text: body }, col) => ({ text: body === null ? "" : bodyWords(body), bold: body !== null && paraLook(deck, slide, { at: { piece: [...path], cell: [row, col] }, body }, 0)?.rest.includes(" bold ") === true })));

const tablesIn = (ps: readonly PieceModel[], path: readonly number[] = []): { readonly piece: PieceModel; readonly path: readonly number[] }[] =>
  ps.flatMap((piece, i) => [...(piece.table === null ? [] : [{ piece, path: [...path, i] }]), ...tablesIn(piece.children, [...path, i])]);

function saidOf(at: string, what: "line" | "row", of: readonly Bare[]): Finding[] {
  return [...Map.groupBy(of, (b) => `${b.is}|${b.theirs}`).values()].flatMap((bs): Finding[] => {
    const [b] = bs;
    if (b === undefined) return [];
    const one = bs.length === 1;
    return [{
      key: `look lost ${at} new ${bs.map((x) => x.words.slice(0, 40)).join("|")}`,
      at,
      seen: `the new ${what}${one ? "" : "s"} ${some(bs.map((x) => `"${cut(x.words, 32)}"`))} ${one ? "shows" : "show"} in ${b.is}, where the ${what}s beside ${one ? "it" : "them"} show in ${b.theirs}`,
      fix: `Give ${one ? "it" : "them"} that look: write the words into the runs of a copied ${what}, not over its whole text`,
      rank: 2,
    }];
  });
}

/** `before`: the old deck's slide each of the new one's is; undefined for a new slide. */
export const newLooks = (had: DeckModel, now: DeckModel, texts: readonly Both[], before: (s: SlideModel) => SlideModel | undefined): Finding[] =>
  now.slides.flatMap((slide) => {
    const at = slideName(now, slide);
    const from = before(slide);
    const stood = tablesIn(from?.pieces ?? []);
    const old = new Map(stood.map(({ piece }) => [piece.fileId, piece] as const));
    const rows = tablesIn(slide.pieces).flatMap(({ piece, path }) => {
      const was = old.get(piece.fileId);
      return was === undefined ? [] : newRows(now, slide, was, piece, path);
    });
    const rowsOf = (deck: DeckModel, on: SlideModel, all: typeof stood): RowCell[][][] => all.map(({ piece, path }) => shownRows(deck, on, piece, path));
    const bold = from === undefined || stood.length === 0 ? [] : boldRows(at, rowsOf(had, from, stood), rowsOf(now, slide, tablesIn(slide.pieces)));
    return [...bold, ...saidOf(at, "line", texts.filter((t) => t.slide === slide).flatMap((t) => newLines(now, t))), ...saidOf(at, "row", rows)];
  });
