// An old table's ⟦table · 4 rows × 2 columns · header row · Table Grid⟧, read as the words ao prints in it. Its counts
// and "merged cells" say what its row lines give, so typed as they give them, or left as they were, they ask for
// nothing, and another count is noted with theirs. "header row" typed or taken off asks what [header row] or [no header
// row] in the line's [ ] asks, which wins over it. Its style, and any word ao prints elsewhere, is no change it takes.
import type { FolderNote } from "@agentic-office/contracts/folder";
import { TABLE_LOOK } from "../parse/table-words.ts";
import { keptWith } from "../../../core/kept.ts";
import type { Anchored, BaseEntry, BaseView } from "./base.ts";
import { lineText } from "./line.ts";
import { rowsOf } from "./rows.ts";
import type { Entry } from "./seq.ts";

const { header: HEADER, noHeader: NO_HEADER } = TABLE_LOOK;
export const MERGED_CELLS = "merged cells";
/** A count a table's line shows, as "2 columns", "3 rows" or "3 rows × 2 columns", an x typed for the × too. */
export const COUNT: RegExp = /^(?:(\d+) rows?(?: [×x] (\d+) columns?)?|(\d+) columns?)$/u;

export interface TableTag {
  readonly rows: number | null;
  readonly columns: number | null;
  readonly header: boolean;
  readonly merged: boolean;
  /** Its other words: the table's style, and any word that is none of the tag's. */
  readonly rest: readonly string[];
}
type Counts = Pick<TableTag, "rows" | "columns">;

/** A table's tag, or null for another object's line. */
export function tableTag(raw: string): TableTag | null {
  const inner = /^⟦table(?: · (.*))?⟧$/u.exec(raw);
  if (inner === null) return null;
  const words = (inner[1] ?? "").split(" · ").map((w) => w.trim());
  const m = words.map((w) => COUNT.exec(w)).find((x) => x !== null);
  const number = (s: string | undefined): number | null => (s === undefined ? null : Number(s));
  return {
    rows: number(m?.[1]),
    columns: number(m?.[2] ?? m?.[3]),
    header: words.includes(HEADER),
    merged: words.includes(MERGED_CELLS),
    rest: words.filter(
      (w) => w !== "" && !COUNT.test(w) && ![HEADER, NO_HEADER, MERGED_CELLS].includes(w),
    ),
  };
}

const sameWords = (a: readonly string[], b: readonly string[]): boolean =>
  a.join(" · ") === b.join(" · ");
const metaOf = (l: Anchored): readonly string[] => (l.kind === "fixed" ? (l.meta ?? []) : []);

/** The [ ] word a tag's "header row", typed or taken off, asks for; null where it asks none or the [ ] says one. */
export function headerAsked(was: TableTag, now: TableTag, meta: readonly string[]): string | null {
  if (was.header === now.header || meta.includes(HEADER) || meta.includes(NO_HEADER)) return null;
  return now.header ? HEADER : NO_HEADER;
}

/** What the row lines under a table's line give: its counts, and whether one shows a merge. */
export interface Given {
  readonly rows: number;
  readonly columns: number;
  readonly merged: boolean;
  /** The base's first row still has its line: a "header row" taken off with that row's line asks for nothing. */
  readonly first: boolean;
}

/** A table's line with the word its tag asks for in its [ ], where the save reads a table's look (looks.ts). */
export function withHeader(was: Anchored, line: Anchored, given: Given | null): Anchored {
  const a = was.kind === "fixed" ? tableTag(was.raw) : null;
  const b = line.kind === "fixed" ? tableTag(line.raw) : null;
  const word = a === null || b === null ? null : headerAsked(a, b, metaOf(line));
  if (line.kind !== "fixed" || word === null) return line;
  if (word === NO_HEADER && given?.first === false) return line;
  return { ...line, meta: [...metaOf(line), word] };
}

const mergedBy = keptWith<boolean>();
/** Whether a row's line, as the folder writes it, shows a merged cell. */
function mergedIn(l: Anchored): boolean {
  const made = (): boolean => /(?<!\\)⟨merged/u.test(lineText(l));
  return l.kind === "row" ? mergedBy(l.cells, [l.ids, l.looks, l.forms, l.fills, l.above], made) : made();
}

/**
 * The rows and columns the lines under a table's line give, by what they added to or took from the base's lines, as a
 * table's own count holds a row or column no line shows.
 */
export function givenBy(view: BaseView, entries: readonly Entry[], table: Entry): Given | null {
  const b = table.base;
  if (b === null || b.block.kind !== "table") return null;
  const nested = table.line.kind === "fixed" && table.line.nested === true;
  const rows: Anchored[] = [];
  for (let k = entries.indexOf(table) + 1; k < entries.length; k++) {
    const l = entries[k]?.line;
    if (l === undefined) break;
    // The lines of a table in a cell stand under the row that holds it.
    if (!nested && (l.kind === "row" || l.kind === "fixed") && l.nested === true) continue;
    if (l.kind !== "row" || (l.nested === true) !== nested) break;
    rows.push(l);
  }
  const was = rowsOf(view, b.group, b.anchor);
  const width = (l: Anchored | undefined): number => (l?.kind === "row" ? l.cells.length : 0);
  const added = rows.length === 0 ? 0 : width(rows[0]) - width(was[0]?.line);
  return {
    rows: b.block.rows + rows.length - was.length,
    columns: b.block.columns + added,
    merged: rows.some(mergedIn),
    first: rows.some((l) => l.anchor === was[0]?.anchor),
  };
}

/** The counts in words, as the tag prints them. */
const countsOf = (g: Given): string =>
  `${g.rows} row${g.rows === 1 ? "" : "s"} × ${g.columns} column${g.columns === 1 ? "" : "s"}`;

/** A table's tag with the counts its row lines give. */
const recounted = (raw: string, given: Given | null): string =>
  given === null
    ? raw
    : raw.replace(/^⟦table · \d+ rows? × \d+ columns?/u, `⟦table · ${countsOf(given)}`);

/** Whether a table's line, its tag edited, is one a save takes: only words ao prints there changed, and each is so. */
export function takesTag(was: TableTag, now: TableTag, given: Given | null): boolean {
  return (
    sameWords(was.rest, now.rest) &&
    (now.merged === was.merged || now.merged === (given?.merged ?? false))
  );
}

/** A count typed that neither the row lines give nor the base showed, noted with the count they give; else null. */
export function countNote(e: Entry, given: Given | null): FolderNote | null {
  if (given === null || e.line.kind !== "fixed" || e.base?.line.kind !== "fixed") return null;
  const now = tableTag(e.line.raw);
  const was = tableTag(e.base.line.raw);
  if (now === null || was === null) return null;
  const wrong = (k: keyof Counts): boolean =>
    now[k] !== null && now[k] !== given[k] && now[k] !== was[k];
  return wrong("rows") || wrong("columns")
    ? { note: "table_counted", at: e.line.at, words: countsOf(given) }
    : null;
}

/**
 * The line to write in place of a refused table's line: what the agent wrote in its [ ], then the look words it wrote
 * into ⟦table · …⟧ (a style named, a header row taken off), and the tag with the counts the row lines give.
 */
export function tableInstead(b: BaseEntry, line: Anchored, given: Given | null): string {
  const raw = b.line.kind === "fixed" ? b.line.raw : "";
  const was = tableTag(raw);
  const now = line.kind === "fixed" ? tableTag(line.raw) : null;
  const meta = line.kind === "fixed" ? (line.meta ?? metaOf(b.line)) : metaOf(b.line);
  const header = was === null || now === null ? null : headerAsked(was, now, meta);
  const typed = now?.rest.filter((w) => was?.rest.includes(w) !== true && !meta.includes(w)) ?? [];
  const words = [...meta, ...(header === null ? [] : [header]), ...typed];
  return `{${b.anchor}} ${words.length === 0 ? "" : `[${words.join(" · ")}] `}${recounted(raw, given)}`;
}
