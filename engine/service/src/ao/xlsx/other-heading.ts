// The rows of a table that print on later pages under the heading of another, which their sheet repeats atop each page,
// in a receipt's and a look's words: the table, the pages and the first of its rows there, and the words on the sheet's line in book.md that
// print each table under its own heading.
import { formatA1 } from "@agentic-office/types";
import { headingMend, misheaded, type Mend } from "../../core/printing/index.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { bookLine } from "./small-print.ts";

const listed = (xs: readonly string[]): string =>
  xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;

const span = (what: string, first: number, last: number): string =>
  first === last ? `${what} ${first}` : `${what}s ${first} to ${last}`;

/** What to write, after the rows under a heading of `under`, "row 3". */
function mendText(s: SheetModel, m: Mend, many: boolean, under: string): string {
  if (m.kind === "none")
    return many
      ? "each on a sheet of its own, whose line in book.md repeats its heading, they print under theirs"
      : "on a sheet of its own, whose line in book.md repeats its heading, it prints under that";
  const words = bookLine(s, m.sheet).join("");
  if (m.kind === "own") return `${words} prints their own heading over them`;
  if (!m.kept) return `${words} prints each table under its own heading`;
  return many
    ? `${words} starts each on a page of its own, with its own heading over its rows below ${under}; on sheets of their own they print without ${under}`
    : `${words} starts that table on a page of its own, with its own heading over its rows below ${under}; on a sheet of its own it prints without ${under}`;
}

/** The line for a sheet's tables whose rows print under the heading of another; null for none. */
export function otherHeading(model: WorkbookModel, s: SheetModel): string | null {
  const found = misheaded(model, s);
  const titles = s.print.titleRows;
  if (titles === null || found.length === 0) return null;
  const under = span("row", titles.first, titles.last);
  const what = found.map(({ table, from, pages }) => {
    const at = formatA1({ top: table.first, bottom: table.last, left: table.left, right: table.right }, null);
    return `${at} (${pages.length === 1 ? "page" : "pages"} ${listed(pages.map(String))}, from about row ${from})`;
  });
  const many = found.length > 1;
  const prints = found.some((m) => m.sure) ? "prints" : "may print";
  const mend = mendText(s, headingMend(model, s, found), many, under);
  return `${s.name} ${prints} rows of the table${many ? "s" : ""} in ${listed(what)} under ${under}, the heading of another table: ${mend}`;
}
