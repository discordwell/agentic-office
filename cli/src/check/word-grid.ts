// The tables of a Word file that have other column widths in Word than in LibreOffice (ao/check/word-grid.ts), in one line.
import type { OpenDocument } from "@agentic-office/contracts";
import { cellsPastPage, cut, evenGrids, some, tableNames, type Finding } from "@agentic-office/service/ao/check";
import { fresh, type WordLook } from "./parts.ts";

const nameOf = (words: string | undefined, at: number): string => (words === undefined || words === "" ? `table ${at + 1}` : `the table "${cut(words, 48)}"`);

function named(doc: OpenDocument): { readonly name: string; readonly cells: readonly number[] }[] {
  const [names, past] = [tableNames(doc), new Set(cellsPastPage(doc).map((t) => t.at))];
  return evenGrids(doc).filter((t) => !past.has(t.at)).map(({ at, cells }) => ({ name: nameOf(names[at], at), cells }));
}

/** Those that run off the page in Word alone, which draws a table of fixed widths by its cells. */
export const pastInWord = (at: WordLook): Finding[] =>
  fresh(at, (doc) => {
    const names = tableNames(doc);
    return cellsPastPage(doc).map((t): Finding => {
      const [name, columns] = [nameOf(names[t.at], t.at), t.columns.map((w) => Math.round(w))];
      return {
        key: `cells past the page ${name}`,
        at: name,
        seen: `its cells ask for ${Math.round(t.cells)} pt side by side, its columns (w:gridCol) for ${Math.round(t.columns.reduce((a, w) => a + w, 0))} pt. Word goes by the cells, so it runs off the page there, and LibreOffice by the columns, which shows it whole`,
        fix: `Set the cells' widths (w:tcW) to those of the columns, ${columns.join(", ")} pt`,
        rank: 1,
      };
    });
  });

export function gridFindings({ was, now }: WordLook): Finding[] {
  // A form's table that was filled in has other words in its first row, and the widths it came with.
  const had = new Set(was === null ? [] : named(was).flatMap((t) => [t.name, t.cells.join()]));
  const tables = named(now).filter((t) => !had.has(t.name) && !had.has(t.cells.join()));
  const [first, ...more] = tables;
  if (first === undefined) return [];
  const one = more.length === 0;
  const widths = one ? `, ${first.cells.map((w) => Math.round(w)).join(", ")} pt` : "";
  return [
    {
      key: "even grid",
      at: some(tables.map((t) => t.name)),
      seen: `${one ? "its columns are" : "the columns of each are"} all as wide as one another, as LibreOffice shows them, but the cells ask for other widths, as Word shows them`,
      fix: `Set the columns (w:gridCol) to the cells' widths too${widths}`,
      rank: 2,
    },
  ];
}
