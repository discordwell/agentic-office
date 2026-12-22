// The tables of a Word file that have other column widths in Word than in LibreOffice (ao/check/word-grid.ts), in one line.
import type { OpenDocument } from "@agentic-office/contracts";
import { cut, evenGrids, some, tableNames, type Finding } from "@agentic-office/service/ao/check";
import type { WordLook } from "./parts.ts";

function named(doc: OpenDocument): { readonly name: string; readonly cells: readonly number[] }[] {
  const names = tableNames(doc);
  return evenGrids(doc).map(({ at, cells }) => {
    const words = names[at] ?? "";
    return { name: words === "" ? `table ${at + 1}` : `the table "${cut(words, 48)}"`, cells };
  });
}

export function gridFindings({ was, now }: WordLook): Finding[] {
  const had = new Set(was === null ? [] : named(was).map((t) => t.name));
  const tables = named(now).filter((t) => !had.has(t.name));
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
