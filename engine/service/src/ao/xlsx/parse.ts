// A sheet's folder file as the agent left it, a line at a time: each line's form, its key and what it says. Addresses
// are read in any case and written in upper case. A line of no form is named, not guessed at.
import { columnLetters, columnNumber, parseA1, type Area } from "@agentic-office/types";
import { formulaTyped } from "./braced.ts";

export interface Insert {
  readonly verb: "insert";
  readonly axis: "rows" | "cols";
  /** The line the new ones go after; 0 for the first. */
  readonly after: number;
  readonly count: number;
  readonly header: string | null;
  readonly formula: string | null;
  readonly numberFormat: string | null;
}
export interface Delete {
  readonly verb: "delete";
  readonly axis: "rows" | "cols";
  readonly first: number;
  readonly last: number;
}

/** `sort by Boat, then Day descending`, `sort rows 5 to 12 by Boat`, `sort A5:D12 by Boat`: what it names, `by` as written. */
export interface SortAsked {
  readonly rows: readonly [number, number] | null;
  readonly cols: readonly [number, number] | null;
  readonly by: string;
}

export type Parsed =
  | { readonly kind: "fact"; readonly line: number; readonly text: string }
  | { readonly kind: "blank"; readonly line: number }
  | {
      readonly kind: "cell";
      readonly line: number;
      readonly key: string;
      readonly row: number;
      readonly col: number;
      readonly text: string;
      /** The heading of the row line the cell stands on, in a list typed beside another's rows (lists-beside.ts). */
      readonly of?: Headed;
    }
  | {
      readonly kind: "range";
      readonly line: number;
      readonly key: string;
      readonly area: Area;
      readonly text: string;
    }
  | { readonly kind: "row"; readonly line: number; readonly row: number; readonly cells: string[] }
  | { readonly kind: "new_row"; readonly line: number; readonly cells: string[] }
  | {
      readonly kind: "note";
      readonly line: number;
      readonly row: number;
      readonly col: number;
      /** The name after ` by `, or null when the line names none. */
      readonly author: string | null;
      readonly text: string;
      /** A `link on C12: https://…` line, its text where the link goes. */
      readonly link?: true;
    }
  | { readonly kind: "structure"; readonly line: number; readonly op: Insert | Delete }
  | { readonly kind: "sort"; readonly line: number; readonly ask: SortAsked }
  | {
      readonly kind: "unknown";
      readonly line: number;
      readonly text: string;
      readonly why: string;
    };

/** A cell's text, trimmed; text kept as text with ' keeps its end spaces, all but the space before a bar after it. */
export function keptEnds(raw: string, barAfter: boolean): string {
  const t = raw.trimStart();
  if (!t.startsWith("'")) return formulaTyped(t.trim());
  return barAfter ? t.replace(/ $/u, "") : t;
}

/** A row line's cells: split on each bar no backslash escapes, each trimmed, trailing empties left off. */
export function rowCells(rest: string): string[] {
  const out: string[] = [];
  let [cell, k] = ["", 0];
  while (k < rest.length) {
    const ch = rest[k] ?? "";
    if (ch === "\\" && k + 1 < rest.length) {
      cell += ch + (rest[k + 1] ?? "");
      k += 2;
      continue;
    }
    if (ch === "|") {
      out.push(keptEnds(cell, true));
      cell = "";
    } else cell += ch;
    k++;
  }
  out.push(keptEnds(cell, false));
  while (out.at(-1) === "") out.pop();
  return out;
}

const CELL = /^([A-Za-z]{1,3})(\d{1,7}):(?: (.*))?$/u;
const RANGE = /^([A-Za-z]{1,3}\d{1,7}:[A-Za-z]{1,3}\d{1,7}):(?: (.*))?$/u;
const ROW = /^(\d{1,7}) ?\|(.*)$/u;
const NEW_ROW = /^\+ ?\|(.*)$/u;
// A name that holds ": " stands in quotes, as the words after a name's first ": " are the note's.
const LINK = /^\s*(?:hyper)?link on \$?([A-Za-z]{1,3})\$?(\d{1,7}):(.*)$/iu;
const NOTE = /^\s*note on ([A-Za-z]{1,3})(\d{1,7})(?: by (?:"(.*?)"|(.*?)))?: (.*)$/u;
const INSERT_ROWS = /^insert (?:(\d+|an?) )?rows? (after|below|before|above) (?:row )?(\d+)$/iu;
const INSERT_COLS =
  /^insert (?:(\d+|an?) )?columns? (after|before) (?:column )?([A-Za-z]{1,3})((?: · .*)?)$/iu;
/** How many lines an insert line adds: its number, or one. */
const countOf = (word: string | undefined): number => (/^\d+$/u.test(word ?? "") ? Number(word) : 1);
const goesAfter = (word: string | undefined): boolean => /^(?:after|below)$/iu.test(word ?? "");
const DELETE_ROWS = /^delete rows? (\d+)(?: to (\d+))?$/iu;
const DELETE_COLS = /^delete columns? ([A-Za-z]{1,3})(?: to ([A-Za-z]{1,3}))?$/iu;

const SORT = /^sort(?: (?:rows? (\d+) ?(?:to|-|–) ?(\d+)|([A-Z]{1,3}\d+:[A-Z]{1,3}\d+)))? by (.+)$/iu;

function sortOf(t: string, line: number): Parsed | null {
  const m = SORT.exec(t);
  if (m === null) return null;
  const at = m[3] === undefined ? null : parseA1(m[3].toUpperCase());
  const area = at?.ok === true ? at.range : null;
  const [a, b] = [Number(m[1]), Number(m[2])];
  const rows = m[1] === undefined ? null : ([Math.min(a, b), Math.max(a, b)] as const);
  return {
    kind: "sort",
    line,
    ask: {
      rows: area === null ? rows : [area.top, area.bottom],
      cols: area === null ? null : [area.left, area.right],
      by: (m[4] ?? "").trim(),
    },
  };
}

/** An inserted column's ` · header "Total" · formula =C5+D5 · number $#,##0`. */
function columnParts(text: string): Pick<Insert, "header" | "formula" | "numberFormat"> | string {
  const out = {
    header: null as string | null,
    formula: null as string | null,
    numberFormat: null as string | null,
  };
  const seen = new Set<string>();
  for (const seg of text.split(" · ").slice(1)) {
    const [word = "", ...rest] = seg.trim().split(" ");
    const value = rest.join(" ").trim();
    if (seen.has(word)) return `it gives the new column's ${word} twice: write one`;
    seen.add(word);
    if (word === "header") out.header = value.replace(/^"(.*)"$/u, "$1");
    else if (word === "formula" && /^=?$/u.test(value)) return "a formula needs more than =";
    else if (word === "formula") out.formula = formulaTyped(value);
    else if (word === "number") out.numberFormat = value;
    else return `"${seg.trim()}" is no part of an inserted column: header, formula, number`;
  }
  return out;
}

function structureOf(t: string, line: number): Parsed | null {
  const ir = INSERT_ROWS.exec(t);
  if (ir !== null) {
    const at = Number(ir[3]);
    const after = goesAfter(ir[2]) ? at : at - 1;
    const op: Insert = {
      verb: "insert",
      axis: "rows",
      after,
      count: countOf(ir[1]),
      header: null,
      formula: null,
      numberFormat: null,
    };
    return { kind: "structure", line, op };
  }
  const ic = INSERT_COLS.exec(t);
  if (ic !== null) {
    const at = columnNumber((ic[3] ?? "A").toUpperCase());
    const parts = columnParts(ic[4] ?? "");
    if (typeof parts === "string") return { kind: "unknown", line, text: t, why: parts };
    const after = goesAfter(ic[2]) ? at : at - 1;
    return {
      kind: "structure",
      line,
      op: { verb: "insert", axis: "cols", after, count: countOf(ic[1]), ...parts },
    };
  }
  const dr = DELETE_ROWS.exec(t);
  if (dr !== null) {
    const [first, last] = [Number(dr[1]), Number(dr[2] ?? dr[1])];
    return {
      kind: "structure",
      line,
      op: {
        verb: "delete",
        axis: "rows",
        first: Math.min(first, last),
        last: Math.max(first, last),
      },
    };
  }
  const dc = DELETE_COLS.exec(t);
  if (dc === null) return null;
  const [a, z] = [
    columnNumber((dc[1] ?? "A").toUpperCase()),
    columnNumber((dc[2] ?? dc[1] ?? "A").toUpperCase()),
  ];
  return {
    kind: "structure",
    line,
    op: { verb: "delete", axis: "cols", first: Math.min(a, z), last: Math.max(a, z) },
  };
}

function addressed(t: string, line: number): Parsed | null {
  const range = RANGE.exec(t);
  if (range !== null) {
    const p = parseA1(range[1] ?? "");
    if (!p.ok) return { kind: "unknown", line, text: t, why: `${range[1]} is no range` };
    const key = (range[1] ?? "").toUpperCase();
    return { kind: "range", line, key, area: p.range, text: formulaTyped((range[2] ?? "").trim()) };
  }
  const cell = CELL.exec(t);
  if (cell === null) return null;
  const [col, row] = [columnNumber((cell[1] ?? "A").toUpperCase()), Number(cell[2])];
  return {
    kind: "cell",
    line,
    key: `${columnLetters(col)}${row}`,
    row,
    col,
    text: keptEnds(cell[3] ?? "", false),
  };
}

/** The forms of a line that starts with a verb, for one that is none of them. */
const VERB_FORMS: readonly (readonly [RegExp, string])[] = [
  [
    /^insert (?:\d+|an?|rows?|col(?:umn)?s?)\b/iu,
    'no save reads this insert line: write `insert 2 rows after 14`, or `insert 1 column after C · header "Total" · formula =C5+D5`, and what new rows hold on lines of their own under it',
  ],
  [
    /^delete (?:\d+|rows?|col(?:umn)?s?)\b/iu,
    "no save reads this delete line: write `delete rows 15 to 16` or `delete column D`",
  ],
];

/** Why a line is of no form: one of cells between bars lacks the sheet row a row line starts with. */
const noForm = (t: string): string =>
  VERB_FORMS.find(([verb]) => verb.test(t))?.[1] ??
  (/^\|?[^|]*[\p{L}\p{N}][^|]* \| /u.test(t)
    ? "a row line starts with its sheet row, as in `12 | …`, and this one has none: write its row and ` | ` before it"
    : "it is none of this folder's line forms (a cell, a range, a row, a note, a link, an insert, a delete or a sort)");

/** A note's line as the folder has it, from the ways its first words are typed: `B2 note: …`, `comment on B2: …`. */
const noteTyped = (t: string): string =>
  t
    .replace(/^\s*(?:notes?|comments?)(?: (?:on|for|at|in|to))?(?: cell)? ([A-Z]{1,3}\d{1,7})(?= by .*: |: )/iu, "note on $1")
    .replace(/^\s*(?:cell )?([A-Z]{1,3}\d{1,7}) (?:note|comment): /iu, "note on $1: ");

function parseLine(text: string, line: number): Parsed {
  const t = noteTyped(text.trimEnd());
  if (t.trim() === "") return { kind: "blank", line };
  if (t.startsWith("#")) return { kind: "fact", line, text: t };
  const note = NOTE.exec(t);
  if (note !== null)
    return {
      kind: "note",
      line,
      row: Number(note[2]),
      col: columnNumber((note[1] ?? "A").toUpperCase()),
      author: note[3] ?? note[4] ?? null,
      text: (note[5] ?? "").trim(),
    };
  const link = LINK.exec(t);
  if (link !== null)
    return {
      kind: "note",
      line,
      row: Number(link[2]),
      col: columnNumber((link[1] ?? "A").toUpperCase()),
      author: null,
      text: (link[3] ?? "").trim(),
      link: true,
    };
  const trimmed = t.trim();
  // A line's last cell may end in text kept as text with ', whose end spaces are its own.
  const ends = text.replace(/\r$/u, "").trimStart();
  const row = ROW.exec(ends);
  if (row !== null)
    return { kind: "row", line, row: Number(row[1]), cells: rowCells(row[2] ?? "") };
  const added = NEW_ROW.exec(ends);
  if (added !== null) return { kind: "new_row", line, cells: rowCells(added[1] ?? "") };
  return (
    addressed(ends, line) ??
    structureOf(trimmed, line) ??
    sortOf(trimmed, line) ?? {
      kind: "unknown",
      line,
      text: t,
      why: noForm(t.trim()),
    }
  );
}

export const parseSheet = (text: string): Parsed[] =>
  text
    .replace(/\n$/u, "")
    .split("\n")
    .map((l, k) => parseLine(l, k + 1));

/** A block's heading, `## A9:C13: a row a line …`, its area first; typed, the area may stand alone. */
export const HEADING: RegExp = /^## ([A-Z]+\d+:[A-Z]+\d+)(?:: a row a line\b.*| · header row \d+|:)?$/u;

/** The header row a block's heading line names, `· header row 9`, or null. */
export const headerRowIn = (heading: string): number | null => {
  const row = /\bheader row (\d+)/u.exec(heading)?.[1];
  return row === undefined ? null : Number(row);
};

/** The area a block's heading names, with the header row it names in it. */
export interface Headed extends Area {
  readonly header: number | null;
}

/** The area a line names when it is a block's heading. */
export function headingArea(p: Parsed): Headed | null {
  const span = p.kind === "fact" ? HEADING.exec(p.text)?.[1] : undefined;
  const area = span === undefined ? null : parseA1(span);
  return area?.ok === true && p.kind === "fact" ? { ...area.range, header: headerRowIn(p.text) } : null;
}

/** A heading's line, as the folder writes one. */
export function headingLine(h: Headed): string {
  const [a, z] = [columnLetters(h.left), columnLetters(h.right)];
  const header = h.header === null ? "" : ` · header row ${h.header}`;
  return `## ${a}${h.top}:${z}${h.bottom}: a row a line, its cells in columns ${a} to ${z}${header}`;
}

/** The areas of the block headings among the lines. */
export const headings = (parsed: readonly Parsed[]): Headed[] =>
  parsed.flatMap((p) => headingArea(p) ?? []);

/** Each row line's row, with the area of the nearest block heading above its line; a row's first line counts. */
export function headedRows(parsed: readonly Parsed[]): Map<number, Headed> {
  const [out, seen] = [new Map<number, Headed>(), new Set<number>()];
  let area: Headed | null = null;
  for (const p of parsed) {
    area = headingArea(p) ?? area;
    if (p.kind !== "row" || seen.has(p.row)) continue;
    seen.add(p.row);
    if (area !== null) out.set(p.row, area);
  }
  return out;
}

/** Each row line's row, with the left column of that area. */
export const headedLefts = (parsed: readonly Parsed[]): Map<number, number> =>
  new Map([...headedRows(parsed)].map(([row, a]) => [row, a.left] as const));
