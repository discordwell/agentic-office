// What ao look says of the cells a session wrote into a Word file's tables, read from the file as the session first
// laid it out (its seed) and as it is now: a column of figures it wrote that are not set right while their widths
// differ, so their digits do not line up; a total row whose bold label sets it apart and whose figures it wrote are not
// bold; and a cell whose paragraphs it wrote run on with no space between them. A cell's text the seed's table holds in
// the same column is the document's, and a table the seed lacks is the save's own finish (core/ops/table-finish.ts):
// neither is named, so a table's look as the document has it is never noted.
import {
  DEFAULT_LIMITS,
  figureColumns,
  mergePara,
  openPackage,
  present,
  readDocument,
  styleChain,
  type ParaProps,
  type StyleSheet,
  type WDoc,
  type WPara,
  type WTable,
} from "@agentic-office/service/core";
import type { InlineToken } from "@agentic-office/contracts";
import { rowsIn, type BodyLine } from "./page-lines.ts";

interface Para {
  readonly text: string;
  readonly align: "right" | "center" | "left";
  readonly bold: boolean;
  /** Its space before and after, in points: its own, else its style's. */
  readonly before: number;
  readonly after: number;
  readonly list: boolean;
}
interface Cell {
  /** Its first grid column, from 0. */
  readonly column: number;
  readonly paras: readonly Para[];
  readonly text: string;
}
type Row = readonly Cell[];
type Table = readonly Row[];

/** The words of a paragraph's text pieces, links' too, that hold more than spaces. */
const wordsOf = (tokens: readonly InlineToken[]): Extract<InlineToken, { t: "text" }>[] =>
  tokens.flatMap((t) =>
    t.t === "link" ? wordsOf(t.children) : t.t === "text" && t.text.trim() !== "" ? [t] : [],
  );

const ALIGN: Readonly<Record<string, Para["align"]>> = {
  right: "right",
  end: "right",
  center: "center",
};

/** A style's paragraph look, its chain's, with no default under it. */
const chainOf = (sheet: StyleSheet, id: string | null): ParaProps =>
  styleChain(sheet, id).reduce<ParaProps>((acc, s) => mergePara(acc, s.para), {});

/**
 * A cell paragraph and its look as Word sets it (ECMA-376 17.7.2): the document's defaults, then its table's style, its
 * paragraph style and its own, each over the one before.
 */
function paraOf(p: WPara, table: string | null, wdoc: WDoc): Para {
  const sheet = wdoc.sheet;
  const look = [
    chainOf(sheet, table ?? sheet.defaultTable),
    chainOf(sheet, p.styleId ?? sheet.defaultParagraph),
    p.para,
  ].reduce(mergePara, sheet.paraDefaults);
  const shown = present(p.pieces, wdoc);
  const words = wordsOf(shown.inline);
  return {
    text: shown.text.trim(),
    align: Object.hasOwn(ALIGN, look.align ?? "") ? (ALIGN[look.align ?? ""] ?? "left") : "left",
    bold: words.length > 0 && words.every((t) => t.marks.includes("b")),
    before: (look.before ?? 0) / 20,
    after: (look.after ?? 0) / 20,
    list: p.numPr !== null,
  };
}

/** A table's rows as the file reads with its changes accepted: a row it deletes and a merge's lower cells left out. */
function tableOf(t: WTable, wdoc: WDoc): Table {
  return t.rows
    .filter((r) => r.mark?.kind !== "del" && r.mark?.kind !== "moveFrom")
    .map((r) => {
      let column = 0;
      return r.cells.flatMap((c) => {
        const at = column;
        column += c.span;
        if (c.vmerge === "continue") return [];
        const paras = c.blocks.flatMap((b) => (b.k === "p" ? [paraOf(b, t.styleId, wdoc)] : []));
        return [
          {
            column: at,
            paras,
            text: paras
              .map((p) => p.text)
              .join(" ")
              .trim(),
          },
        ];
      });
    });
}

/** The body's tables, those a ⟦table⟧ line of the folder shows, in order; null for a file the core cannot open. */
function tablesOf(bytes: Uint8Array): Table[] | null {
  const opened = openPackage(bytes, DEFAULT_LIMITS);
  if (!opened.ok) return null;
  const wdoc = readDocument(opened.doc);
  const body = wdoc.stories.find((s) => s.scope === "body")?.blocks ?? [];
  return body.flatMap((b) => (b.k === "tbl" ? [tableOf(b, wdoc)] : []));
}

const keyOf = (c: Cell): string => `${c.column}:${c.text}`;

/** How many of each column's texts a table holds. */
function bagOf(t: Table): Map<string, number> {
  const bag = new Map<string, number>();
  for (const c of t.flat()) if (c.text !== "") bag.set(keyOf(c), (bag.get(keyOf(c)) ?? 0) + 1);
  return bag;
}

/** The cells of `now` whose text `was` does not hold in the same column, each of its texts matched once. */
function writtenCells(now: Table, was: Table): Set<Cell> {
  const bag = bagOf(was);
  const out = new Set<Cell>();
  for (const c of now.flat()) {
    if (c.text === "") continue;
    const left = bag.get(keyOf(c)) ?? 0;
    if (left > 0) bag.set(keyOf(c), left - 1);
    else out.add(c);
  }
  return out;
}

/** The seed's table each table of now was, by the most texts they share in a column; null for one the seed lacks. */
function seedTables(now: readonly Table[], was: readonly Table[]): (Table | null)[] {
  const used = new Set<number>();
  return now.map((t) => {
    const keys = t.flat().map(keyOf);
    let best = -1;
    let most = 0;
    was.forEach((w, k) => {
      if (used.has(k)) return;
      const bag = bagOf(w);
      const shared = keys.filter((x) => (bag.get(x) ?? 0) > 0).length;
      if (shared > most) [best, most] = [k, shared];
    });
    if (best < 0) return null;
    used.add(best);
    return was[best] ?? null;
  });
}

/** A column of figures is noted when the session wrote at least this many of them not set right. */
const FIGURES = 3;
/** A paragraph of at least this many words is prose; shorter ones run on as an address's lines or a list's. */
const PROSE = 8;

const cellAt = (row: Row | undefined, k: number): Cell | undefined =>
  row?.find((c) => c.column === k);
const boldCell = (c: Cell): boolean =>
  c.paras.some((p) => p.text !== "") && c.paras.every((p) => p.text === "" || p.bold);
/** A figure, not a nil cell's dash. */
const isFigure = (c: Cell): boolean => /\p{N}/u.test(c.text);

/** Each grid column that holds figures the session wrote, under a header that names no code (figureColumns). */
function figureKinds(t: Table, written: ReadonlySet<Cell>): boolean[] {
  const width = Math.max(0, ...t.flat().map((c) => c.column + 1));
  const grid = t.map((row, i) =>
    Array.from({ length: width }, (_, k) => {
      const c = cellAt(row, k);
      return c === undefined || (i > 0 && !written.has(c)) ? "" : c.text;
    }),
  );
  return figureColumns(grid, true).map((a) => a === "right");
}

/** The figures the session wrote in column k, below the header, that are not set right. */
const unsetIn = (t: Table, k: number, written: ReadonlySet<Cell>): Cell[] =>
  t.slice(1).flatMap((row) => {
    const c = cellAt(row, k);
    return c !== undefined &&
      written.has(c) &&
      isFigure(c) &&
      !c.paras.every((p) => p.align === "right")
      ? [c]
      : [];
  });

/** The last row and its figures the session wrote not bold, where its bold label sets it apart from those above. */
function plainTotal(
  t: Table,
  kinds: readonly boolean[],
  written: ReadonlySet<Cell>,
): { row: number; figures: Cell[] } | null {
  const body = t
    .map((r, i) => ({ r, i }))
    .slice(1)
    .filter(({ r }) => r.some((c) => c.text !== ""));
  const last = body.at(-1);
  const label = (r: Row): Cell | undefined => r.find((c) => c.text !== "");
  const own = last === undefined ? undefined : label(last.r);
  const above = body.slice(0, -1).flatMap(({ r }) => label(r) ?? []);
  if (last === undefined || own === undefined || !boldCell(own) || above.every(boldCell))
    return null;
  const figures = last.r.filter(
    (c) => c !== own && kinds[c.column] === true && written.has(c) && isFigure(c) && !boldCell(c),
  );
  return figures.length === 0 ? null : { row: last.i, figures };
}

const quoted = (t: Table, k: number): string => {
  const head = cellAt(t[0], k)?.text ?? "";
  return head === "" ? `column ${k + 1}` : `"${head}"`;
};
const SET: Readonly<Record<string, string>> = { left: "are set left", center: "are centred" };

/** The note on a table's figures the session wrote, or null. `named`: the table, and a row of it by its index. */
function figuresNote(t: Table, written: ReadonlySet<Cell>, named: Named): string | null {
  const kinds = figureKinds(t, written);
  const columns = kinds.flatMap((f, k) => {
    const cells = f ? unsetIn(t, k, written) : [];
    return cells.length >= FIGURES && new Set(cells.map((c) => c.text.length)).size > 1
      ? [{ k, cells }]
      : [];
  });
  const total = plainTotal(t, kinds, written);
  const first = columns[0]?.cells[0];
  const aligns = new Set(
    columns.flatMap((x) => x.cells.flatMap((c) => c.paras.map((p) => p.align))),
  );
  const set = aligns.size === 1 ? (SET[[...aligns][0] ?? ""] ?? "") : "are set left or centred";
  const parts = [
    ...(first === undefined
      ? []
      : [
          `the figures this session wrote under ${columns.map((x) => quoted(t, x.k)).join(" and ")} ${set}, their widths differing, so their digits do not line up: write [right-aligned] before each one's words in its row line, in one [ ] with any words there, as [right-aligned] ${first.text}`,
        ]),
    ...(total === null
      ? []
      : [
          `its total row${named.row(total.row)} has a bold label and figures that are not: write them bold, as **${total.figures[0]?.text ?? ""}**`,
        ]),
  ];
  return parts.length === 0 ? null : `${named.table}: ${parts.join("; ")}.`;
}

/** Whether a cell holds two paragraphs of prose the session wrote with no space between them. */
function runsOn(c: Cell, fresh: (text: string) => boolean): boolean {
  const prose = (p: Para | undefined): p is Para =>
    p !== undefined && !p.list && p.text.split(/\s+/u).length >= PROSE && fresh(p.text);
  return c.paras.some((a, i) => {
    const b = c.paras[i + 1];
    return prose(a) && prose(b) && a.after + b.before === 0;
  });
}

/** The note on a table's cells whose paragraphs the session wrote run on, or null. */
function runOnNote(now: Table, was: Table, named: Named): string | null {
  const old = new Set(was.flat().flatMap((c) => c.paras.map((p) => p.text)));
  const row = now.findIndex((r) => r.some((c) => runsOn(c, (text) => !old.has(text))));
  if (row < 0) return null;
  return `${named.table}: cells this session wrote hold paragraphs with no space between them, as in its row${named.row(row)}: [cells 6 pt after] in its ⟦table⟧ line's [ ] spaces every cell's paragraphs.`;
}

interface Named {
  /** "table {abc123}", or "table 2" where the folder does not show it. */
  readonly table: string;
  /** " {def456}" for a row by its index, or "" where the folder does not show it. */
  readonly row: (i: number) => string;
}

/** The table at index k as the folder's lines name it: its ⟦table⟧ line's anchor and its rows'. */
function namedBy(lines: readonly BodyLine[], k: number, rows: number): Named {
  const anchor = lines.filter((l) => l.table !== undefined)[k]?.anchor;
  const shown = anchor === undefined ? [] : rowsIn(lines, anchor);
  return {
    table: anchor === undefined ? `table ${k + 1}` : `table {${anchor}}`,
    row: (i) => (shown.length === rows && shown[i] !== undefined ? ` {${shown[i]}}` : ""),
  };
}

/**
 * The look's notes on the tables of `now` the session wrote into since `seed`, one a table for its figures and one for
 * its run-on paragraphs; none without a seed. `lines`: the folder's body lines, which name each table by its anchor.
 */
export function writtenTableNotes(
  seed: Uint8Array | null,
  now: Uint8Array,
  lines: readonly BodyLine[],
): string[] {
  const was = seed === null ? null : tablesOf(seed);
  const tables = was === null ? null : tablesOf(now);
  if (was === null || tables === null) return [];
  const pairs = seedTables(tables, was);
  return tables.flatMap((t, k) => {
    const old = pairs[k];
    if (old === null || old === undefined) return [];
    const named = namedBy(lines, k, t.length);
    const written = writtenCells(t, old);
    return [figuresNote(t, written, named), runOnNote(t, old, named)].filter((n) => n !== null);
  });
}
