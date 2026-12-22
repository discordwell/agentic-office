// A sheet's page settings (types/page-settings.ts) read from its worksheet part, and its print area from the
// _xlnm.Print_Area name of its scope (ECMA-376 Part 1, 18.2.5, 18.3.1.46, 18.3.1.62, 18.3.1.63, 18.3.1.70).
import {
  columnLetters,
  formatA1,
  type PageMargins,
  type PageSettings,
  type SheetKey,
} from "@agentic-office/types";
import { textContent } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { DefinedName } from "./model.ts";
import { decodedLines } from "./strings.ts";
import { attr, bool, int, kid, num } from "./xml.ts";

/** Excel's Normal margins, for a part with no <pageMargins>. */
export const NORMAL_MARGINS: PageMargins = { top: 0.75, right: 0.7, bottom: 0.75, left: 0.7 };
export const NORMAL_EDGE = { header: 0.3, footer: 0.3 } as const;

export const NO_PAGE: PageSettings = {
  paper: null,
  wide: null,
  tall: null,
  scale: null,
  margins: null,
  edge: null,
  area: null,
  header: null,
  footer: null,
  firstHeader: null,
  firstFooter: null,
  evenHeader: null,
  evenFooter: null,
  centred: null,
  gridlines: null,
  headings: null,
  acrossFirst: null,
  blackWhite: null,
  draft: null,
  notes: null,
  errors: null,
  numberFrom: null,
};

/** The pages across and down a sheet is fitted to, 0 for as many as it takes; null: it prints at a scale. */
export function fitOf(t: XmlTokens): { readonly wide: number; readonly tall: number } | null {
  const pr = kid(t, t.root, "sheetPr");
  const fit = pr === undefined ? undefined : kid(t, pr, "pageSetUpPr");
  if (fit === undefined || !bool(attr(t, fit, "fitToPage"), false)) return null;
  const setup = kid(t, t.root, "pageSetup");
  const pages = (name: string): number =>
    Math.max(0, (setup === undefined ? null : int(attr(t, setup, name))) ?? 1);
  return { wide: pages("fitToWidth"), tall: pages("fitToHeight") };
}

type Setup = Pick<
  PageSettings,
  | "paper"
  | "wide"
  | "tall"
  | "scale"
  | "acrossFirst"
  | "blackWhite"
  | "draft"
  | "notes"
  | "errors"
  | "numberFrom"
>;

function setupOf(t: XmlTokens): Setup {
  const el = kid(t, t.root, "pageSetup");
  const at = (name: string): string | undefined => (el === undefined ? undefined : attr(t, el, name));
  const on = (name: string): true | null => (bool(at(name), false) ? true : null);
  const fit = fitOf(t);
  const [paper, scale] = [int(at("paperSize")), int(at("scale"))];
  const notes = at("cellComments");
  const errors = at("errors");
  return {
    paper: paper !== null && paper > 0 ? paper : null,
    wide: fit !== null && fit.wide > 1 ? fit.wide : null,
    tall: fit !== null && fit.tall > 0 ? fit.tall : null,
    scale: fit === null && scale !== null && scale !== 100 && scale >= 10 && scale <= 400 ? scale : null,
    acrossFirst: at("pageOrder") === "overThenDown" ? true : null,
    blackWhite: on("blackAndWhite"),
    draft: on("draft"),
    notes: notes === "asDisplayed" || notes === "atEnd" ? notes : null,
    errors: errors === "blank" || errors === "dash" || errors === "NA" ? errors : null,
    numberFrom: bool(at("useFirstPageNumber"), false) ? (int(at("firstPageNumber")) ?? 1) : null,
  };
}

function marginsOf(t: XmlTokens): Pick<PageSettings, "margins" | "edge"> {
  const el = kid(t, t.root, "pageMargins");
  if (el === undefined) return { margins: null, edge: null };
  const inches = <K extends string>(normal: Readonly<Record<K, number>>): Record<K, number> | null => {
    const names = Object.keys(normal) as K[];
    const all = names.map((n) => [n, Math.max(0, num(attr(t, el, n)) ?? normal[n])] as const);
    return all.every(([n, v]) => v === normal[n]) ? null : (Object.fromEntries(all) as Record<K, number>);
  };
  return { margins: inches<keyof PageMargins>(NORMAL_MARGINS), edge: inches(NORMAL_EDGE) };
}

type Texts = Pick<
  PageSettings,
  "header" | "footer" | "firstHeader" | "firstFooter" | "evenHeader" | "evenFooter"
>;

function textsOf(t: XmlTokens): Texts {
  const el = kid(t, t.root, "headerFooter");
  const text = (name: string): string => {
    const k = el === undefined ? undefined : kid(t, el, name);
    return k === undefined ? "" : decodedLines(textContent(t, k));
  };
  const own = (flag: string): boolean => el !== undefined && bool(attr(t, el, flag), false);
  const some = (s: string): string | null => (s === "" ? null : s);
  const [first, even] = [own("differentFirst"), own("differentOddEven")];
  return {
    header: some(text("oddHeader")),
    footer: some(text("oddFooter")),
    firstHeader: first ? text("firstHeader") : null,
    firstFooter: first ? text("firstFooter") : null,
    evenHeader: even ? text("evenHeader") : null,
    evenFooter: even ? text("evenFooter") : null,
  };
}

function optionsOf(t: XmlTokens): Pick<PageSettings, "centred" | "gridlines" | "headings"> {
  const el = kid(t, t.root, "printOptions");
  const on = (name: string): boolean => el !== undefined && bool(attr(t, el, name), false);
  const [across, down] = [on("horizontalCentered"), on("verticalCentered")];
  return {
    centred: across && down ? "both" : across ? "across" : down ? "down" : null,
    gridlines: on("gridLines") ? true : null,
    headings: on("headings") ? true : null,
  };
}

/** The page settings the worksheet part holds; the print area is a name of the workbook's (areaOf). */
export const pageSettingsOf = (t: XmlTokens): PageSettings => ({
  ...NO_PAGE,
  ...setupOf(t),
  ...marginsOf(t),
  ...textsOf(t),
  ...optionsOf(t),
});

/** The cells a sheet's Print_Area name gives, "A1:F40, H1:K9"; "=" and its formula where it is no list of ranges. */
export function areaOf(names: readonly DefinedName[], sheet: SheetKey): string | null {
  const name = names.find((n) => n.builtin === "print_area" && n.scope === sheet);
  if (name === undefined) return null;
  let between = name.formula;
  const cells = name.refs.toReversed().flatMap((r) => {
    if (!("span" in r) || !("sheet" in r) || r.sheet !== sheet) return [];
    between = between.slice(0, r.span[0]) + between.slice(r.span[1]);
    if (r.kind === "whole_rows") return [`${r.first}:${r.last}`];
    if (r.kind === "whole_cols") return [`${columnLetters(r.first)}:${columnLetters(r.last)}`];
    return r.kind === "cell" || r.kind === "range" ? [formatA1(r.range, null)] : [];
  });
  return cells.length > 0 && /^[\s,]*$/u.test(between)
    ? cells.toReversed().join(", ")
    : `=${name.formula}`;
}
