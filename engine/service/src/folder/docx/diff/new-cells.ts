// New cells from row lines: a new row's, a new column's, a new table's, and a cell's new paragraph. Each holds one
// paragraph of words, with its marks; a ⟦field …⟧ token the body lets copy is a copy of that field, as on a body line
// (core/ops/field-copy.ts); any other atom, a link or a second paragraph is refused with the line to write instead.
import type { InlineToken } from "@agentic-office/contracts";
import type { MarkSpan } from "@agentic-office/types";
import { tokensMatchText } from "@agentic-office/contracts/marks";
import type { Collect } from "./collect.ts";
import { lineText, rowText, type RowLine } from "./line.ts";
import { atomRefusal, formatRefusal, problem, tableShape, type Refusal } from "./problems.ts";
import type { Entry } from "./seq.ts";
import { markSpans } from "./marks.ts";
import type { NewCell } from "./cells.ts";

export type Place = readonly (readonly InlineToken[])[];
type Made = NewCell | { readonly refused: Refusal; readonly instead: Place };
/** What a new paragraph is in the words of a refusal. */
type NewWhat = "A new row's cell" | "A new column's cell" | "A cell's new paragraph";

const rowLine = (e: Entry): RowLine => e.line as RowLine;
const SPACE: InlineToken = { t: "text", text: " ", marks: [] };

/** Words as a new cell can hold them: a link as its words, and each atom no field of the body lets copy left out. */
const plainOf = (tokens: readonly InlineToken[], copies: ReadonlySet<string>): InlineToken[] =>
  tokens.flatMap((t): InlineToken[] =>
    t.t === "link"
      ? plainOf(t.children, copies)
      : t.t === "atom" && !copies.has(t.token)
        ? []
        : [t],
  );

/**
 * One place of a new row or column as the text a cell takes, with its marks and the fields it copies, or why it
 * cannot be one and the place to write instead: its parts joined into the one paragraph a new cell holds, links as
 * their words, and no atom it cannot copy.
 */
export function newPlace(p: Place, copies: ReadonlySet<string>, what: NewWhat): Made {
  if (p.length === 0) return { text: "", marks: [] };
  const plain = p.map((t) => plainOf(t, copies));
  const instead = [plain.flatMap((t, i): InlineToken[] => (i === 0 ? t : [SPACE, ...t]))];
  if (p.length > 1)
    return {
      refused: tableShape(`${what} holds one paragraph: join its parts without ¶.`),
      instead,
    };
  const tokens = p[0] ?? [];
  const atoms = tokens.flatMap((t) => (t.t === "atom" ? [t.token] : []));
  const atom = atomRefusal(
    [],
    atoms.filter((a) => !copies.has(a)),
  );
  if (atom !== null) return { refused: atom, instead };
  if (tokens.some((t) => t.t === "link"))
    return { refused: formatRefusal(`${what} cannot carry a link yet.`), instead };
  const fields = [...new Set(atoms)];
  return {
    text: tokensMatchText(tokens),
    marks: markSpans(tokens),
    ...(fields.length === 0 ? {} : { fields }),
  };
}

/** A new row line's cells, or its problems. */
export function newCells(
  line: RowLine,
  width: number,
  out: Collect,
  copies: ReadonlySet<string>,
): NewCell[] | null {
  const wrote = rowText(null, line.cells);
  if (line.cells.length !== width) {
    const said = `This row has ${line.cells.length} cells and the table ${width} columns: write one cell per column, | | for an empty one.`;
    out.problems.push(problem(tableShape(said), line.at, wrote, null));
    return null;
  }
  const made = line.cells.map((p) => newPlace(p, copies, "A new row's cell"));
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
} {
  const fields = [...new Set(cells.flatMap((c) => c.fields ?? []))];
  return {
    cells: cells.map((c) => c.text),
    ...(cells.some((c) => c.marks.length > 0) ? { marks: cells.map((c) => c.marks) } : {}),
    ...(fields.length === 0 ? {} : { fields }),
  };
}

/**
 * A new column's cells at grid place `at` of each row line, or null when one cannot be a cell: each row it refuses is
 * named with why, and each other row with the column it goes in with, as the column goes in whole.
 */
export function newColumn(
  paired: readonly Entry[],
  at: number,
  copies: ReadonlySet<string>,
  out: Collect,
): NewCell[] | null {
  const made = paired.map((e) =>
    newPlace(rowLine(e).cells[at] ?? [], copies, "A new column's cell"),
  );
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

/** The rows of a new table, their cells' marks and fills and the fields they copy, or null when one cannot be built. */
export function newTable(
  lines: readonly Entry[],
  out: Collect,
  copies: ReadonlySet<string>,
): {
  readonly rows: string[][];
  readonly cellMarks?: (readonly MarkSpan[])[];
  readonly fills?: (string | null)[];
  readonly fields?: string[];
} | null {
  const width = rowLine(lines[0] as Entry).cells.length;
  const rows = lines.map((e) => newCells(rowLine(e), width, out, copies));
  if (!rows.every((r) => r !== null)) {
    // A new table goes in whole, so each row it holds back with a refused one is named too.
    const said =
      "This row goes in with its new table, which a row named here holds back: fix that row and save again.";
    lines.forEach((e, k) => {
      const line = rowLine(e);
      if (rows[k] === null) return;
      out.problems.push(problem(tableShape(said), line.at, rowText(null, line.cells), null));
    });
    return null;
  }
  const all = cellsOf(rows.flat());
  const fills = lines.flatMap((e) => rowLine(e).cells.map((_, k) => rowLine(e).fills?.[k] ?? null));
  return {
    rows: rows.map((r) => r.map((c) => c.text)),
    ...(all.marks === undefined ? {} : { cellMarks: all.marks }),
    ...(fills.some((f) => f !== null) ? { fills } : {}),
    ...(all.fields === undefined ? {} : { fields: all.fields }),
  };
}
