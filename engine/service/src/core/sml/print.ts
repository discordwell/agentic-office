// A sheet's print set-up (ECMA-376 Part 1, and the _xlnm.Print_Titles name of 18.2.5): the rows printed again at
// the top of every page and the columns at the left of every page, whether it prints one page wide, and whether it
// prints landscape.
import { columnNumber, type PageSettings, type SheetKey } from "@agentic-office/types";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { DefinedName, PaperFacts, PrintFacts } from "./model.ts";
import { fitOf, NO_PAGE, NORMAL_MARGINS, pageSettingsOf } from "./page-settings.ts";
import { attr, kid } from "./xml.ts";

export const NO_PRINT: PrintFacts = {
  titleRows: null,
  titleCols: null,
  fitWidth: false,
  landscape: false,
  page: NO_PAGE,
};
/** Whether a sheet is fitted to a number of pages, across or down. */
export const fitsPages = (p: PrintFacts): boolean =>
  p.fitWidth || p.page.wide !== null || p.page.tall !== null;

/** Paper 1 is Letter. */
const LETTER = 1;

/** The paper, margins in inches and scale a sheet's settings give its pages. */
export const paperOf = (page: PageSettings): PaperFacts => ({
  size: page.paper ?? LETTER,
  fixed: page.paper !== null,
  margins: page.margins ?? NORMAL_MARGINS,
  scale: page.scale,
});

/** One page wide, landscape and the page settings, from the worksheet part. */
export function pageOf(t: XmlTokens): Omit<PrintFacts, "titleRows" | "titleCols"> {
  const setup = kid(t, t.root, "pageSetup");
  return {
    fitWidth: fitOf(t)?.wide === 1,
    landscape: setup !== undefined && attr(t, setup, "orientation") === "landscape",
    page: pageSettingsOf(t),
  };
}

/** The rows a sheet's Print_Titles name repeats, "Weekly!$1:$1" as 1 to 1; null when it repeats none. */
export function titleRowsOf(
  names: readonly DefinedName[],
  sheet: SheetKey,
): PrintFacts["titleRows"] {
  const name = names.find((n) => n.builtin === "print_titles" && n.scope === sheet);
  const m = name === undefined ? null : /!\$?(\d+):\$?(\d+)(?:,|$)/u.exec(name.formula);
  if (m === null) return null;
  const [first, last] = [Number(m[1]), Number(m[2])];
  return first >= 1 && last >= first ? { first, last } : null;
}

/** The columns a sheet's Print_Titles name repeats, "Weekly!$A:$B" as 1 to 2; null when it repeats none. */
export function titleColsOf(
  names: readonly DefinedName[],
  sheet: SheetKey,
): PrintFacts["titleCols"] {
  const name = names.find((n) => n.builtin === "print_titles" && n.scope === sheet);
  const m =
    name === undefined ? null : /!\$?([A-Z]{1,3}):\$?([A-Z]{1,3})(?:,|$)/iu.exec(name.formula);
  if (m === null) return null;
  const [first, last] = [columnNumber(m[1] ?? ""), columnNumber(m[2] ?? "")];
  return first >= 1 && last >= first ? { first, last } : null;
}
