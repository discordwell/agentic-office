// A table typed as Markdown has it, with a rule of dashes under its first row (`|---|:-:|`): the rule is no row. Its
// lines read as the folder's own rows, `| a | b |`, also where they were typed with no space beside a bar or with no
// bar at their ends, and its colons set their columns' alignment. The rule's line is left empty, so every line keeps
// its number, and the row under it is told of it: this empty line parts no table (diff/apart.ts).
import { headRule, type RuleAlign } from "@agentic-office/contracts/marks";
import { splitOutside } from "./cell.ts";
import { type Content } from "./line.ts";
import { ROW_LEAD } from "./table-words.ts";

type Columns = readonly (RuleAlign | null)[];

/** A line with what stands before its words: its {anchor} or {+}, and its indent. */
interface Lined {
  readonly lead: string;
  readonly indent: string;
  readonly words: string;
  readonly anchored: boolean;
}

const LEAD = /^(\{(?:[0-9a-z]{6}|\+)\} ?)?( *)(.*?) *$/su;
/** A line of the one above it: a comment or change of its, or more of a long line's words. */
const OF_ABOVE = /^(?:\s*↳|\{[0-9a-z]{6}\}\+ )/u;
/** A heading, an item, a table's line or a look before the words: a line that is no row without its bars. */
const OTHER = /^(?:#{1,9} |- |\[|⟦)/u;

function lined(raw: string): Lined {
  const [, lead = "", indent = "", words = ""] = LEAD.exec(raw) ?? [];
  return { lead, indent, words, anchored: lead !== "" && !lead.startsWith("{+") };
}

/** The cells of a line as Markdown parts them, at each bar that is not escaped; null for a line with no bar. */
function cellsOf(words: string): readonly string[] | null {
  const parts = splitOutside(words, "|");
  if (parts.length === 1) return null;
  const from = parts[0]?.trim() === "" ? 1 : 0;
  const to = parts.at(-1)?.trim() === "" ? parts.length - 1 : parts.length;
  return parts.slice(from, Math.max(from, to)).map((c) => c.trim());
}

const barred = (words: string): boolean => words.startsWith("|") || ROW_LEAD.test(words);
const asRow = (l: Lined): string =>
  l.anchored || !l.words.startsWith("|") || /^\| .* \|$/su.test(l.words)
    ? `${l.lead}${l.indent}${l.words}`
    : `${l.lead}${l.indent}| ${(cellsOf(l.words) ?? []).join(" | ")} |`;

/** The nearest line above `k` that is a line of its own, by index; -1 where the text starts or an empty line stands there. */
function over(lines: readonly string[], k: number): number {
  let i = k - 1;
  while (i >= 0 && OF_ABOVE.test(lines[i] ?? "")) i--;
  return (lines[i] ?? "").trim() === "" ? -1 : i;
}

/** Whether the row at `k` is its table's first: none of the same indent stands above it, a table in a cell aside. */
function isFirst(lines: readonly string[], k: number): boolean {
  const own = lined(lines[k] ?? "").indent.length;
  for (let i = over(lines, k); i >= 0; i = over(lines, i)) {
    const { words, indent } = lined(lines[i] ?? "");
    if (!barred(words) || indent.length < own) return true;
    if (indent.length === own) return false;
  }
  return true;
}

/** The row a rule of `count` cells stands under, as the folder writes rows, with whether it lacks its bars. */
function headOf(raw: string, count: number): { readonly row: string; readonly bare: boolean } | null {
  const l = lined(raw);
  if (barred(l.words)) return { row: asRow(l), bare: false };
  const cells = l.anchored || OTHER.test(l.words) ? null : cellsOf(l.words);
  if (cells === null || count < 2 || cells.length !== count) return null;
  return { row: `${l.lead}${l.indent}| ${cells.join(" | ")} |`, bare: true };
}

/** A line under the rule as a row, or null where the table has ended. */
function rowOf(raw: string, bare: boolean): string | null {
  const l = lined(raw);
  if (barred(l.words)) return asRow(l);
  const cells = bare && !l.anchored && !OTHER.test(l.words) ? cellsOf(l.words) : null;
  return cells === null ? null : `${l.lead}${l.indent}| ${cells.join(" | ")} |`;
}

/** Writes the table's lines under its rule at `k` as rows, those of a table in a cell aside; gives their indexes. */
function rowsUnder(lines: string[], k: number, indent: number, bare: boolean): number[] {
  const rows: number[] = [];
  for (let i = k + 1; i < lines.length; i++) {
    const raw = lines[i] ?? "";
    const inner = lined(raw).indent.length > indent && barred(lined(raw).words);
    if (inner || OF_ABOVE.test(raw)) continue;
    const row = lined(raw).indent.length < indent ? null : rowOf(raw, bare);
    if (row === null) break;
    lines[i] = row;
    rows.push(i);
  }
  return rows;
}

/** The columns as the rows need them told: "left" where a figure stands, which a new table sets to the right. */
function told(columns: Columns, rows: readonly string[]): Columns {
  const figure = (k: number): boolean =>
    rows.some((r) => /^[^\p{L}]*\d/u.test(cellsOf(lined(r).words)?.[k] ?? ""));
  return columns.map((a, k) => (a === "left" && !figure(k) ? null : a));
}

export interface RuledTables {
  /** The text with each such table's lines as rows. */
  readonly text: string;
  /** By line number: the alignments of a row's columns. */
  readonly columns: ReadonlyMap<number, Columns>;
  /** The numbers of the rows right under a rule. */
  readonly under: ReadonlySet<number>;
}

export function ruledTables(text: string): RuledTables {
  const columns = new Map<number, Columns>();
  const under = new Set<number>();
  if (!/-[-:| ]*$/mu.test(text)) return { text, columns, under };
  const lines = text.split("\n");
  for (let k = 1; k < lines.length; k++) {
    const rule = lined(lines[k] ?? "");
    const cells = rule.anchored ? null : cellsOf(rule.words);
    const aligns = cells === null ? null : headRule(cells);
    const at = aligns === null ? -1 : over(lines, k);
    const head = at < 0 ? null : headOf(lines[at] ?? "", aligns?.length ?? 0);
    if (aligns === null || head === null || !isFirst(lines, at)) continue;
    lines[at] = head.row;
    lines[k] = "";
    const rows = [at, ...rowsUnder(lines, k, lined(head.row).indent.length, head.bare)];
    if (rows[1] !== undefined) under.add(rows[1] + 1);
    const said = told(aligns, rows.slice(1).map((i) => lines[i] ?? ""));
    if (said.some((a) => a !== null)) for (const i of rows) columns.set(i + 1, said);
  }
  return { text: lines.join("\n"), columns, under };
}

const WORDS: Readonly<Record<RuleAlign, string>> = {
  left: "left-aligned",
  center: "centered",
  right: "right-aligned",
};
const ALIGNED: ReadonlySet<string> = new Set([...Object.values(WORDS), "justified"]);

/**
 * A row with its columns' alignments on each paragraph that writes none of its own. A row of the document's
 * (`standing`) is on the left already where nothing on its line says otherwise.
 */
export function alignedRow(row: Content, columns: Columns | undefined, standing: boolean): Content {
  if (row.k !== "row" || columns === undefined) return row;
  const looks = row.cells.map((cell, k) =>
    cell.map((_, p) => {
      const own = row.looks?.[k]?.[p] ?? [];
      const align = columns[k] ?? null;
      if (align === null || (align === "left" && standing) || own.some((w) => ALIGNED.has(w))) return own;
      return [...own, WORDS[align]];
    }),
  );
  return { ...row, looks };
}
