// New cells from row lines: a new row's, a new table's, a new column's, and a cell's new paragraph. A new row's or
// table's cell holds its paragraphs as the row line gives them, each with its form (cell-form.ts); a new column's cell
// holds one. Each paragraph's words keep their marks; a ⟦field …⟧ token the body lets copy is a copy of that field,
// and a ⟦equation …⟧ a new equation, as on a body line (copies.ts); a link goes on once the cell is made
// (faces.ts facesOn); any other atom, or a new column's link or second paragraph, is refused with the line to write.
import type { InlineToken } from "@agentic-office/contracts";
import type { CellForm } from "@agentic-office/contracts/folder";
import type { AnchorId, MarkSpan, RowHeight } from "@agentic-office/types";
import { tokensMatchText } from "@agentic-office/contracts/marks";
import type { BaseView } from "./base.ts";
import { numberedParts, rowByHand } from "./cell-numbers.ts";
import type { Collect } from "./collect.ts";
import type { Makes } from "./copies.ts";
import { lineText, rowText, type RowLine } from "./line.ts";
import { above, mergeAt, mergeProblem, mergesOf, rowMergeProblem, type Merge } from "./new-merges.ts";
import { atomRefusal, formatRefusal, problem, tableShape, type Refusal } from "./problems.ts";
import { starts } from "./row-spans.ts";
import type { Entry } from "./seq.ts";
import { markSpans } from "./marks.ts";
import type { NewCell } from "./cells.ts";

export type Place = readonly (readonly InlineToken[])[];
type Made = NewCell | { readonly refused: Refusal; readonly instead: Place };
/** What a new paragraph is in the words of a refusal. */
type NewWhat = "A new row's cell" | "A new column's cell" | "A cell's new paragraph" | "A merged cell's part";

/**
 * A new cell paragraph: its words, its form, the paragraph its {anchor} names, a number typed before its words, its
 * words as written, whose [words]{…} faces it takes once made, and its own look words, its alignment, indent and tab
 * stops (cell-made.ts).
 */
export interface MadePart extends NewCell {
  readonly form: CellForm | null;
  readonly id: AnchorId | null;
  readonly typed: string | null;
  readonly tokens: readonly InlineToken[];
  readonly look: readonly string[];
}

const COLUMN_LINK: Refusal = {
  code: "not_expressible",
  capability: null,
  said: "A new column's cell and one parted from a merged cell go in without links: write this cell's words plain, save, and give them their link in the next save.",
};

const rowLine = (e: Entry): RowLine => e.line as RowLine;
const SPACE: InlineToken = { t: "text", text: " ", marks: [] };

/** Words as a new cell can hold them: a link as its words, and each atom no field of the body lets copy left out. */
const plainOf = (tokens: readonly InlineToken[], copies: Makes): InlineToken[] =>
  tokens.flatMap((t): InlineToken[] =>
    t.t === "link"
      ? plainOf(t.children, copies)
      : t.t === "atom" && !copies.has(t.token)
        ? []
        : [t],
  );

/** One paragraph's words as a new cell paragraph takes them, or why not and the words to write instead. */
function onePart(tokens: readonly InlineToken[], copies: Makes, what: NewWhat): Made {
  const instead = [plainOf(tokens, copies)];
  const atoms = tokens.flatMap((t) => (t.t === "atom" ? [t.token] : []));
  const atom = atomRefusal(
    [],
    atoms.filter((a) => !copies.has(a)),
  );
  if (atom !== null) return { refused: atom, instead };
  if (tokens.some((t) => t.t === "link")) {
    if (!copies.links)
      return { refused: formatRefusal(`${what} cannot carry a link yet.`), instead };
    // A column's insert names its cells' paragraphs to no later operation (plan/pending.ts).
    if (what === "A new column's cell" || what === "A merged cell's part")
      return { refused: COLUMN_LINK, instead };
  }
  const fields = [...new Set(atoms)];
  return {
    text: tokensMatchText(tokens),
    marks: markSpans(tokens),
    ...(fields.length === 0 ? {} : { fields }),
  };
}

/**
 * One place of a new column, or a cell's new paragraph, as the one paragraph it holds, or why it cannot be one and the
 * place to write instead: its parts joined, links as their words, and no atom it cannot copy. `down`: it is merged into
 * the cell above it, not covered by the one before.
 */
export function newPlace(p: Place, copies: Makes, what: NewWhat, down = false): Made {
  if (p.length === 0 && down) return { text: "", marks: [] };
  if (p.length === 0) return { text: "", marks: [], covered: true };
  if (p.length > 1) {
    const plain = p.map((t) => plainOf(t, copies));
    const instead = [plain.flatMap((t, i): InlineToken[] => (i === 0 ? t : [SPACE, ...t]))];
    return {
      refused: tableShape(`${what} holds one paragraph: join its parts without ¶.`),
      instead,
    };
  }
  return onePart(p[0] ?? [], copies, what);
}

/**
 * A new row's or table's cell's paragraphs, or the first refusal and the place to write instead. `hand`: a number typed
 * before their words is words (cell-numbers.ts rowByHand); `under`: it goes on from a numbered item above the cell.
 */
function newParts(
  p: Place,
  heads: { readonly forms: readonly (CellForm | null)[]; readonly ids: readonly (AnchorId | null)[] },
  looks: readonly (readonly string[])[],
  copies: Makes,
  { hand, under, down }: { readonly hand: boolean; readonly under: boolean; readonly down: boolean },
): MadePart[] | { readonly refused: Refusal; readonly instead: Place } {
  const parts = p.length === 0 ? [[]] : p;
  const read = numberedParts(
    parts.map((tokens, i) => ({ tokens, form: heads.forms[i] ?? null })),
    hand,
    under,
  );
  const made = read.map(({ tokens, typed }, i) => {
    const one = onePart(tokens, copies, "A new row's cell");
    if ("refused" in one) return one;
    const own = { form: heads.forms[i] ?? null, id: heads.ids[i] ?? null, typed, tokens, look: looks[i] ?? [] };
    return { ...one, ...own };
  });
  const refused = made.find((m) => "refused" in m);
  if (refused === undefined || !("refused" in refused))
    return p.length === 0 && !down ? made.map((m) => ({ ...(m as MadePart), covered: true as const })) : (made as MadePart[]);
  return { refused: refused.refused, instead: parts.map((t) => plainOf(t, copies)) };
}

/**
 * A new row line's cells, each its paragraphs, or its problems. `width`: how many places it takes; `beside`: as many as
 * the row beside it, where the table's rows differ in that. `under`: whether each stands under a numbered item.
 */
export function newCells(
  view: BaseView,
  e: Entry,
  { width, beside = false }: { readonly width: number; readonly beside?: boolean },
  out: Collect,
  copies: Makes,
  under: (k: number) => boolean = () => false,
): MadePart[][] | null {
  const line = rowLine(e);
  const wrote = lineText(line);
  if (line.cells.length !== width) {
    const has = line.cells.length;
    const cells = (n: number): string => `${n} ${n === 1 ? "cell" : "cells"}`;
    const wants = beside ? `the row beside it ${width}: write ${cells(width)}` : `the table ${width} columns: write one cell per column`;
    const said = `This row has ${cells(has)} and ${wants}, | | for an empty one and ⟨merged⟩ for one the cell before it covers.`;
    // A row of one cell is a title over the table's columns.
    const over: Place[] = [...line.cells, ...Array.from({ length: Math.max(0, width - has) }, (): Place => [])];
    const instead = has === 1 && width > 1 ? lineText({ ...line, cells: over }) : null;
    out.problems.push(problem(tableShape(said), line.at, wrote, instead));
    return null;
  }
  const hand = rowByHand(view, e);
  const made = line.cells.map((p, k) =>
    newParts(p, { forms: line.forms?.[k] ?? [], ids: line.ids?.[k] ?? [] }, line.looks?.[k] ?? [], copies, {
      hand,
      under: under(k),
      down: above(line, k),
    }),
  );
  const cells = made.flatMap((c) => ("refused" in c ? [] : [c]));
  if (cells.length === made.length) return cells;
  const instead = rowText(
    null,
    made.map((c, k) => ("refused" in c ? c.instead : (line.cells[k] ?? []))),
  );
  for (const c of made)
    if ("refused" in c) out.problems.push(problem(c.refused, line.at, wrote, instead));
  return null;
}

/** New cells as a row's texts, each cell's spans when any is marked (NewBlock.cellMarks), and the fields they copy. */
export function cellsOf(cells: readonly NewCell[]): {
  readonly cells: string[];
  readonly marks?: (readonly MarkSpan[])[];
  readonly fields?: string[];
  readonly covered?: boolean[];
} {
  const fields = [...new Set(cells.flatMap((c) => c.fields ?? []))];
  return {
    cells: cells.map((c) => c.text),
    ...(cells.some((c) => c.marks.length > 0) ? { marks: cells.map((c) => c.marks) } : {}),
    ...(fields.length === 0 ? {} : { fields }),
    ...(cells.some((c) => c.covered === true) ? { covered: cells.map((c) => c.covered === true) } : {}),
  };
}

/** A new row's or table's cells' first paragraphs, which the row's or table's insert writes. */
export const firstsOf = (row: readonly (readonly MadePart[])[]): MadePart[] =>
  row.map((c) => c[0] as MadePart);

/**
 * A new column's cells at grid place `at` of each row line, or null when one cannot be a cell: each row it refuses is
 * named with why, and each other row with the column it goes in with, as the column goes in whole. `rows`: the table's
 * row lines, new ones among them.
 */
export function newColumn(
  paired: readonly Entry[],
  at: number,
  copies: Makes,
  out: Collect,
  rows: readonly RowLine[],
): NewCell[] | null {
  // Inside a cell merged across columns no cell goes in: the merged one widens over the new column.
  const inside = tableShape(
    `The new column goes through a merged cell of this row, which widens over it: write ⟨merged⟩ as cell ${at + 1} here.`,
  );
  const noted = tableShape(
    "A new column's cell takes a new note once the column is saved: save it first, then type the note's mark after its words.",
  );
  const made = paired.map((e): Made => {
    const line = rowLine(e);
    if (e.cellNotes?.some((n) => n.cell === at)) return { refused: noted, instead: line.cells[at] ?? [] };
    const down = above(line, at);
    const no = down ? mergeProblem(rows, rows.indexOf(line), at) : null;
    if (no !== null) return { refused: no, instead: [[]] };
    return starts(line, at) && at + 1 < line.cells.length && !starts(line, at + 1)
      ? { refused: inside, instead: [] }
      : newPlace(line.cells[at] ?? [], copies.written ?? copies, "A new column's cell", down);
  });
  const cells = made.flatMap((m) => ("refused" in m ? [] : [m]));
  if (cells.length === made.length) return cells;
  const held = tableShape(
    "This row's new cell goes in with its column, which a row named here holds back: fix that row and save again.",
  );
  paired.forEach((e, k) => {
    const m = made[k];
    const line = rowLine(e);
    if (m === undefined || !("refused" in m)) {
      out.problems.push(problem(held, line.at, lineText(line), null));
      return;
    }
    const cells = line.cells.map((c, j) => (j === at ? m.instead : c));
    out.problems.push(problem(m.refused, line.at, lineText(line), lineText({ ...line, cells })));
  });
  return null;
}

/** The rows of a new table, each cell its paragraphs, or null when one cannot be built. */
export function newTable(
  view: BaseView,
  lines: readonly Entry[],
  out: Collect,
  copies: Makes,
): MadePart[][][] | null {
  const width = rowLine(lines[0] as Entry).cells.length;
  const all = lines.map(rowLine);
  const rows = lines.map((e, i) => {
    const no = rowMergeProblem(all, i);
    if (no === null) return newCells(view, e, { width }, out, copies);
    out.problems.push(problem(no, e.line.at, lineText(rowLine(e)), null));
    return null;
  });
  if (rows.every((r) => r !== null)) return rows;
  // A new table goes in whole, so each row it holds back with a refused one is named too.
  const said =
    "This row goes in with its new table, which a row named here holds back: fix that row and save again.";
  lines.forEach((e, k) => {
    const line = rowLine(e);
    if (rows[k] === null) return;
    out.problems.push(problem(tableShape(said), line.at, lineText(line), null));
  });
  return null;
}

/** A new table's block fields from its rows' first paragraphs and its row lines' fills and heights. */
export function tableFields(
  lines: readonly Entry[],
  rows: readonly (readonly (readonly MadePart[])[])[],
): {
  readonly rows: string[][];
  readonly cellMarks?: (readonly MarkSpan[])[];
  readonly fills?: (string | null)[];
  readonly fields?: string[];
  readonly heights?: (RowHeight | null)[];
  readonly covered?: boolean[];
  readonly merges?: (Merge | null)[];
} {
  const all = cellsOf(rows.flatMap(firstsOf));
  const typed = lines.map(rowLine);
  const fills = lines.flatMap((e) => rowLine(e).cells.map((_, k) => rowLine(e).fills?.[k] ?? null));
  const heights = lines.map((e) => rowLine(e).height ?? null);
  return {
    rows: rows.map((r) => firstsOf(r).map((c) => c.text)),
    ...(all.marks === undefined ? {} : { cellMarks: all.marks }),
    ...(all.covered === undefined ? {} : { covered: all.covered }),
    ...mergesOf(typed.flatMap((r, i) => r.cells.map((_, k) => mergeAt(typed, i, k)))),
    ...(fills.some((f) => f !== null) ? { fills } : {}),
    ...(all.fields === undefined ? {} : { fields: all.fields }),
    ...(heights.some((h) => h !== null) ? { heights } : {}),
  };
}
