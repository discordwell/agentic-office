// A link of a workbook to a place in itself that a click does not reach: to a sheet that the workbook does not have, to
// one whose name has a space and stands without quotation marks, or without the "#" that says it is a place and no file.
// The cell shows its words in blue as every other link does, and only who clicks it reads "Reference isn't valid".
// What an old file had so already is its own, and a sheet that was renamed or taken out is told of by its name.
import { quoteSheet, type CellAt } from "@agentic-office/types";
import type { WorkbookModel } from "../../core/sml/index.ts";
import { placesInWords, sheetAt } from "./book-sheet-words.ts";
import { sheetsNow } from "./book-things.ts";
import type { Finding } from "./things.ts";

/** What a name holds that ends it, or makes a sum of it, where no quotation marks stand around it. */
const ENDS = /[\s+\-&(),;=]/u;
/** An address of a cell or of an area after a sheet's name. */
const CELL = /!\$?[A-Z]{1,3}\$?\d{1,7}(?::\$?[A-Z]{1,3}\$?\d{1,7})?$/iu;

type Fault = "none" | "bare" | "file";
interface Dead {
  readonly fault: Fault;
  readonly cell: CellAt;
  /** The sheet as the link names it, and the place as the link gives it. */
  readonly sheet: string;
  readonly place: string;
  /** Whether a formula makes the link. */
  readonly made: boolean;
}

/** The links whose place is in a file of a sheet's kind: `#Rents!A1`, and `Rents!A1` that a program took for a file. */
function deadIn(model: WorkbookModel): Dead[] {
  const names = new Set(model.sheets.map((s) => s.name.toLowerCase()));
  const typed = model.sheets.flatMap((s) => s.hyperlinks.map((l) => ({ cell: { sheet: s.key, row: l.at.top, col: l.at.left }, text: l.external || l.target.startsWith("#") ? l.target : `#${l.target}`, made: false })));
  const worked = placesInWords(model).flatMap((w) => (w.fn === "HYPERLINK" ? [{ cell: w.cell.at, text: w.text, made: true }] : []));
  return [...typed, ...worked].flatMap(({ cell, text, made }): Dead[] => {
    const isPlace = text.startsWith("#");
    const place = isPlace ? text.slice(1) : text;
    const at = sheetAt(place);
    if (at === null || !CELL.test(place)) return [];
    const is = (fault: Fault): Dead[] => [{ fault, cell, sheet: at.name, place, made }];
    if (!isPlace) return names.has(at.name.toLowerCase()) ? is("file") : [];
    if (!names.has(at.name.toLowerCase())) return is("none");
    return !at.quoted && ENDS.test(at.name) ? is("bare") : [];
  });
}

const keyOf = (d: Dead): string => `link nowhere ${d.fault} ${d.sheet.toLowerCase()}`;
const addressOf = (d: Dead): string => `${quoteSheet(d.sheet)}!${d.place.slice(d.place.lastIndexOf("!") + 1)}`;
/** `now`: what the sheet is called that a change gave another name. */
function saidOf(first: Dead, one: boolean, now: string | undefined): Pick<Finding, "seen" | "fix"> {
  const [link, leads] = one ? ["its link", "leads"] : ["their links", "lead"];
  const it = one ? "it" : "them";
  if (now !== undefined) return { seen: `${link} ${leads} to the sheet "${first.sheet}", which is called "${now}" now: a click finds nothing`, fix: `Lead ${it} to "#${addressOf({ ...first, sheet: now })}"` };
  if (first.fault === "none") return { seen: `${link} ${leads} to the sheet "${first.sheet}", which this workbook does not have: a click finds nothing`, fix: `Lead ${it} to the sheet that is meant, or take ${it} out` };
  if (first.fault === "bare") return { seen: `${link} ${one ? "names" : "name"} the sheet "${first.sheet}" without the quotation marks that such a name needs: Excel answers a click with "Reference isn't valid"`, fix: `Write "#${addressOf(first)}"${one ? "" : ", and the others so"}` };
  return { seen: `${link} ${one ? "has" : "have"} no # before "${first.place}", so Excel looks for a file of that name`, fix: `Write "#${addressOf(first)}"${one ? "" : ", and the others so"}` };
}

export function linksNowhere(was: WorkbookModel | null, now: WorkbookModel, cellsOn: (sheet: string, cells: readonly CellAt[]) => string): Finding[] {
  const old = new Set(was === null ? [] : deadIn(was).map(keyOf));
  const had = new Set(was?.sheets.map((s) => s.name.toLowerCase()));
  const to = new Map(was === null ? [] : [...sheetsNow(was, now)].map(([a, b]) => [a.name.toLowerCase(), b.name] as const));
  // Of the sheets that are gone a formula's words are told of beside those of INDIRECT.
  const dead = deadIn(now).filter((d) => !old.has(keyOf(d)) && !(d.fault === "none" && d.made && had.has(d.sheet.toLowerCase())));
  return [...Map.groupBy(dead, (d) => `${keyOf(d)} ${d.cell.sheet}`)].flatMap(([key, all]): Finding[] => {
    const [first] = all;
    if (first === undefined) return [];
    return [{ key, at: cellsOn(now.sheets.find((s) => s.key === first.cell.sheet)?.name ?? "", all.map((d) => d.cell)), ...saidOf(first, all.length === 1, first.fault === "none" ? to.get(first.sheet.toLowerCase()) : undefined), rank: 1 }];
  });
}
