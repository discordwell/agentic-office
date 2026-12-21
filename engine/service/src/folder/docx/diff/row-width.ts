// A row line typed with more or fewer cells than its row, as when a cell to empty is taken out with its |. The line to
// write instead is the agent's own: each cell at the place of the cell it was, and an empty one where one is missing.
// It never shows the row's old words, which a line pasted as told would bring back.
import { tokensMatchText } from "@agentic-office/contracts/marks";
import { pairParts } from "./cells.ts";
import { lineText, type RowLine } from "./line.ts";
import type { Place } from "./new-cells.ts";
import { tableShape, type Refusal } from "./problems.ts";

const wordsOf = (p: Place): string => p.map(tokensMatchText).join(" ¶ ");
/** A place the cell before it spans, or one merged into the cell above. */
const merged = (l: RowLine, k: number): boolean =>
  (l.cells[k] ?? []).length === 0 || l.above?.[k] === true;
const openCells = (l: RowLine): number[] => l.cells.flatMap((_, k) => (merged(l, k) ? [] : [k]));

/** `now`, a line of the row `was`, at that row's width, and the words typed in cells it has no place for. */
function atItsWidth(
  was: RowLine,
  now: RowLine,
): { readonly line: RowLine; readonly left: readonly string[] } {
  const [open, typed] = [openCells(was), openCells(now)];
  const words = (l: RowLine, ks: readonly number[]): string[] =>
    ks.map((k) => wordsOf(l.cells[k] ?? []));
  const at = new Map<number, number>();
  const left: string[] = [];
  for (const { b, n } of pairParts(words(was, open), words(now, typed)))
    if (n !== null && b !== null) at.set(open[b] ?? -1, typed[n] ?? -1);
    else if (n !== null) left.push(wordsOf(now.cells[typed[n] ?? -1] ?? []));
  /** Each place as the agent's cell has it, a merged place as the row has it, and `none` for an emptied cell. */
  const each = <T>(pick: (l: RowLine, k: number) => T, none: (k: number) => T): T[] =>
    was.cells.map((_, k) => {
      const own = at.get(k);
      return own !== undefined ? pick(now, own) : merged(was, k) ? pick(was, k) : none(k);
    });
  const line: RowLine = {
    ...now,
    anchor: was.anchor,
    cells: each<Place>((l, k) => l.cells[k] ?? [], () => [[]]),
    ids: each((l, k) => l.ids?.[k] ?? [], () => []),
    looks: each((l, k) => l.looks?.[k] ?? [], () => []),
    forms: each((l, k) => l.forms?.[k] ?? [], () => []),
    above: each((l, k) => l.above?.[k] === true, () => false),
    fills: was.cells.map((_, k) => {
      const own = at.get(k);
      const typed = own === undefined ? null : (now.fills?.[own] ?? null);
      // An emptied cell keeps its fill, which a line without its [ ] would take off.
      const kept = own === undefined || wordsOf(now.cells[own] ?? []) === "";
      return typed ?? (kept ? (was.fills?.[k] ?? null) : null);
    }),
  };
  return { line, left: left.filter((x) => x !== "") };
}

const cellsSaid = (n: number): string => `${n} ${n === 1 ? "cell" : "cells"}`;

/** Why a paired row line of another width is refused, and the line to write instead. */
export function widthRefusal(
  was: RowLine,
  now: RowLine,
): { readonly refusal: Refusal; readonly instead: string } {
  const { line, left } = atItsWidth(was, now);
  const [had, has] = [was.cells.length, now.cells.length];
  const why =
    has < had
      ? "A cell you empty keeps its place, as |  |. "
      : left.length > 0
        ? `No column holds "${left.join('" and "')}". `
        : "";
  return {
    refusal: tableShape(
      `This row has ${cellsSaid(has)} and had ${had}. ${why}A column is added or deleted at one place in every row, with no other change to the table.`,
    ),
    instead: lineText(line),
  };
}
