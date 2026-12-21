// New cells from row lines: a new row's, a new table's, a new column's, and a cell's new paragraph. A new row's or
// table's cell holds its paragraphs as the row line gives them, each with its form (cell-form.ts); a new column's cell
// holds one. Each paragraph's words keep their marks; a ⟦field …⟧ token the body lets copy is a copy of that field,
// and a ⟦equation …⟧ a new equation, as on a body line (copies.ts); any other atom, a link or a new column's second
// paragraph is refused with the line to write instead.
import type { InlineToken } from "@agentic-office/contracts";
import type { CellForm } from "@agentic-office/contracts/folder";
import type { AnchorId, MarkSpan, RowHeight } from "@agentic-office/types";
import { tokensMatchText } from "@agentic-office/contracts/marks";
import type { Collect } from "./collect.ts";
import type { Makes } from "./copies.ts";
import { lineText, rowText, type RowLine } from "./line.ts";
import { headingTagged, withoutTypedLabel } from "./lists.ts";
import { atomRefusal, formatRefusal, problem, tableShape, type Refusal } from "./problems.ts";
import type { Entry } from "./seq.ts";
import { markSpans } from "./marks.ts";
import type { NewCell } from "./cells.ts";

export type Place = readonly (readonly InlineToken[])[];
type Made = NewCell | { readonly refused: Refusal; readonly instead: Place };
/** What a new paragraph is in the words of a refusal. */
type NewWhat = "A new row's cell" | "A new column's cell" | "A cell's new paragraph";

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
  if (tokens.some((t) => t.t === "link"))
    return { refused: formatRefusal(`${what} cannot carry a link yet.`), instead };
  const fields = [...new Set(atoms)];
  return {
    text: tokensMatchText(tokens),
    marks: markSpans(tokens),
    ...(fields.length === 0 ? {} : { fields }),
  };
}

/**
 * One place of a new column, or a cell's new paragraph, as the one paragraph it holds, or why it cannot be one and the
 * place to write instead: its parts joined, links as their words, and no atom it cannot copy.
 */
export function newPlace(p: Place, copies: Makes, what: NewWhat): Made {
  if (p.length === 0) return { text: "", marks: [] };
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
 * "1. " before a plain paragraph's words: a numbered item, the number taken off, as on a body line (lists.ts), where a
 * paragraph tagged with a heading style keeps it.
 */
export function typedOf(
  tokens: readonly InlineToken[],
  form: CellForm | null,
): {
  readonly typed: string | null;
  readonly tokens: readonly InlineToken[];
} {
  const first = tokens[0];
  if (form?.marker !== undefined || headingTagged({ meta: form?.tag === undefined ? [] : [form.tag] }))
    return { typed: null, tokens };
  if (first?.t !== "text" || !/^[0-9]{1,3}[.)] /u.test(first.text)) return { typed: null, tokens };
  const t = withoutTypedLabel(tokens);
  return t === null ? { typed: null, tokens } : { typed: t.label, tokens: t.text };
}

/** A new row's or table's cell's paragraphs, or the first refusal and the place to write instead. */
function newParts(
  p: Place,
  heads: { readonly forms: readonly (CellForm | null)[]; readonly ids: readonly (AnchorId | null)[] },
  looks: readonly (readonly string[])[],
  copies: Makes,
): MadePart[] | { readonly refused: Refusal; readonly instead: Place } {
  const parts = p.length === 0 ? [[]] : p;
  const made = parts.map((tokens, i) => {
    const form = heads.forms[i] ?? null;
    const typed = typedOf(tokens, form);
    const one = onePart(typed.tokens, copies, "A new row's cell");
    if ("refused" in one) return one;
    const own = { form, id: heads.ids[i] ?? null, typed: typed.typed, tokens: typed.tokens, look: looks[i] ?? [] };
    return { ...one, ...own };
  });
  const refused = made.find((m) => "refused" in m);
  if (refused === undefined || !("refused" in refused)) return made as MadePart[];
  return { refused: refused.refused, instead: parts.map((t) => plainOf(t, copies)) };
}

/** A new row line's cells, each its paragraphs, or its problems. */
export function newCells(
  line: RowLine,
  width: number,
  out: Collect,
  copies: Makes,
): MadePart[][] | null {
  const wrote = lineText(line);
  if (line.cells.length !== width) {
    const said = `This row has ${line.cells.length} cells and the table ${width} columns: write one cell per column, | | for an empty one.`;
    out.problems.push(problem(tableShape(said), line.at, wrote, null));
    return null;
  }
  const made = line.cells.map((p, k) =>
    newParts(p, { forms: line.forms?.[k] ?? [], ids: line.ids?.[k] ?? [] }, line.looks?.[k] ?? [], copies),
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
} {
  const fields = [...new Set(cells.flatMap((c) => c.fields ?? []))];
  return {
    cells: cells.map((c) => c.text),
    ...(cells.some((c) => c.marks.length > 0) ? { marks: cells.map((c) => c.marks) } : {}),
    ...(fields.length === 0 ? {} : { fields }),
  };
}

/** A new row's or table's cells' first paragraphs, which the row's or table's insert writes. */
export const firstsOf = (row: readonly (readonly MadePart[])[]): MadePart[] =>
  row.map((c) => c[0] as MadePart);

/**
 * A new column's cells at grid place `at` of each row line, or null when one cannot be a cell: each row it refuses is
 * named with why, and each other row with the column it goes in with, as the column goes in whole.
 */
export function newColumn(
  paired: readonly Entry[],
  at: number,
  copies: Makes,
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

/** The rows of a new table, each cell its paragraphs, or null when one cannot be built. */
export function newTable(
  lines: readonly Entry[],
  out: Collect,
  copies: Makes,
): MadePart[][][] | null {
  const width = rowLine(lines[0] as Entry).cells.length;
  const rows = lines.map((e) => newCells(rowLine(e), width, out, copies));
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
} {
  const all = cellsOf(rows.flatMap(firstsOf));
  const fills = lines.flatMap((e) => rowLine(e).cells.map((_, k) => rowLine(e).fills?.[k] ?? null));
  const heights = lines.map((e) => rowLine(e).height ?? null);
  return {
    rows: rows.map((r) => firstsOf(r).map((c) => c.text)),
    ...(all.marks === undefined ? {} : { cellMarks: all.marks }),
    ...(fills.some((f) => f !== null) ? { fills } : {}),
    ...(all.fields === undefined ? {} : { fields: all.fields }),
    ...(heights.some((h) => h !== null) ? { heights } : {}),
  };
}
