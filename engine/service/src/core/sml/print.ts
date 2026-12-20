// A sheet's print set-up (ECMA-376 Part 1, and the _xlnm.Print_Titles name of 18.2.5): the rows printed again at
// the top of every page and the columns at the left of every page, whether it prints one page wide, and whether it
// prints landscape.
import { columnNumber, type SheetKey } from "@agentic-office/types";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { DefinedName, PaperFacts, PrintFacts } from "./model.ts";
import { attr, bool, int, kid, num } from "./xml.ts";

export const NO_PRINT: PrintFacts = {
  titleRows: null,
  titleCols: null,
  fitWidth: false,
  landscape: false,
};
/** Excel's Normal margins, for a part with no <pageMargins>; paper 1 is Letter. */
export const NO_PAPER: PaperFacts = {
  size: 1,
  fixed: false,
  margins: { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75 },
  scale: null,
};

/** The paper, margins in inches and scale a sheet names. */
export function paperOf(t: XmlTokens): PaperFacts {
  const setup = kid(t, t.root, "pageSetup");
  const named = setup === undefined ? null : int(attr(t, setup, "paperSize"));
  const m = kid(t, t.root, "pageMargins");
  const inch = (name: keyof PaperFacts["margins"]): number =>
    (m === undefined ? null : num(attr(t, m, name))) ?? NO_PAPER.margins[name];
  return {
    size: named ?? NO_PAPER.size,
    fixed: named !== null,
    margins: { left: inch("left"), right: inch("right"), top: inch("top"), bottom: inch("bottom") },
    scale: setup === undefined ? null : int(attr(t, setup, "scale")),
  };
}

/** One page wide and landscape, from the worksheet part. */
export function pageOf(t: XmlTokens): Omit<PrintFacts, "titleRows" | "titleCols"> {
  const pr = kid(t, t.root, "sheetPr");
  const fit = pr === undefined ? undefined : kid(t, pr, "pageSetUpPr");
  const setup = kid(t, t.root, "pageSetup");
  const fitToPage = fit !== undefined && bool(attr(t, fit, "fitToPage"), false);
  const wide = setup === undefined ? 1 : (int(attr(t, setup, "fitToWidth")) ?? 1);
  return {
    fitWidth: fitToPage && wide === 1,
    landscape: setup !== undefined && attr(t, setup, "orientation") === "landscape",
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
