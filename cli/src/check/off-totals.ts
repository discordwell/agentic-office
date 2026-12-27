// The typed total of a table that a change put into a Word file, onto a slide or on a PDF's page, where its rows do not come to it. Of a
// table that stood there the change itself is told: a total that was right and no longer is.
import { bodyWords, cut, every, offTotals, printedTables, tableRows, type DeckRead, type Finding, type OffTotal } from "@agentic-office/service/ao/check";
import type { DeckLook, PdfLook, WordLook } from "./parts.ts";

type Rows = readonly (readonly string[])[];
/** A table, and where a reader finds it. */
interface Table {
  readonly at: string;
  readonly rows: Rows;
}

const headOf = ({ rows }: Table): string => (rows[0] ?? []).join(" | ");

const lineOf = (at: string, { row, says, comes, without }: OffTotal): Finding => ({
  key: `sum of a new table ${row} ${says}`,
  at: `${at} ("${cut(row)}")`,
  seen: `"${says}" is not the sum of the rows above it, which come to ${comes}${without === null ? "" : `, and to ${says} without "${cut(without)}"`}`,
  fix: "Put right the one that is wrong, or say in your reply what else the total counts or leaves out",
  rank: 1,
});

function newTotals(was: readonly Table[], now: readonly Table[]): Finding[] {
  const had = new Set(was.map(headOf));
  return now.filter((t) => !had.has(headOf(t))).flatMap((t) => offTotals(t.rows).map((x) => lineOf(t.at, x)));
}

/** Whether no line on a new table names the total already: a table under other headings is another one there, and the same one here. */
export const notSummed = (told: readonly Finding[]) => ({ key, at, seen }: Finding): boolean => {
  const shows = key.startsWith("untrue sum ") ? /^"([^"]*)" was the sum/u.exec(seen)?.[1] : undefined;
  return shows === undefined || !told.some((t) => t.at === at && t.seen.startsWith(`"${shows}" is not the sum`));
};

const inWord = (doc: WordLook["now"]): Table[] => tableRows(doc).map((rows) => ({ at: "a table's row", rows }));
export const offTotalsInWord = ({ was, now }: Pick<WordLook, "was" | "now">): Finding[] => newTotals(was === null ? [] : inWord(was), inWord(now));

const inDeck = ({ deck }: DeckRead): Table[] =>
  deck.slides.flatMap((s, i) => every(s.pieces).flatMap((p) => (p.table === null || p.hidden ? [] : [{ at: `slide ${i + 1}`, rows: p.table.rows.map((r) => r.cells.map((c) => bodyWords(c.text))) }])));
export const offTotalsInDeck = ({ was, now }: Pick<DeckLook, "was" | "now">): Finding[] => newTotals(was === null ? [] : inDeck(was), inDeck(now));

export const offTotalsInPdf = ({ was, now }: PdfLook): Finding[] => newTotals(was === null ? [] : printedTables(was), printedTables(now));
