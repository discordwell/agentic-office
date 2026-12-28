// The names holder: each <definedName>'s text in the workbook part, through the formula shifter and rule 6. A name
// scoped to a sheet reads a bare reference on that sheet; a workbook-wide one reads none, so its bare references never
// move. A name that would become #REF! is a broken reference; the print area and the repeated rows go with their
// cells instead, area by area, as no formula reads them. A print area from the first row or column on takes in lines
// put in before it, where Excel moves it on and a title put over a list stays off the paper. A sheet rename prints each name that names the sheet with its
// new name. A sheet delete removes the names scoped to the sheet, print areas and titles among them, and names each
// other name that reads it as a broken reference; the sheet operation renumbers the localSheetId of the rest after
// this holder's edit is written. The name of the query table that fills a table reads that table's range, and Excel
// refuses the file when they part, so it takes the table's range through every line change, rule 6's growth included.
import type { RefusalReason } from "@agentic-office/contracts";
import {
  columnLetters,
  parseA1,
  quoteSheet,
  type Area,
  type SheetKey,
} from "@agentic-office/types";
import { shownFormula } from "../formula/index.ts";
import type { XmlTokens } from "../xml/index.ts";
import { shiftNamed, siteOf, type FormulaShift } from "./formulas.ts";
import { changedName, namesSheet, readsUnnamed, tableSheets, tabFormula } from "./parts/sheet-change.ts";
import { moved } from "./parts/tables.ts";
import { formulaUnparsed, threeD } from "./refusals.ts";
import { forFilter, sameArea } from "./span.ts";
import {
  attrAt,
  childNamed,
  childrenNamed,
  removal,
  textOf,
  textSplice,
  tokensOf,
} from "./sheet-xml.ts";
import {
  EditsBuilder,
  type AnyChange,
  type HolderBook,
  type HolderResult,
  type ReferenceHolder,
} from "./types.ts";

interface NamesPass {
  readonly book: HolderBook;
  readonly t: XmlTokens;
  readonly c: AnyChange;
  readonly out: EditsBuilder;
  readonly tables: (name: string) => SheetKey | null;
}

const absolute = (a: Area): string =>
  `$${columnLetters(a.left)}$${a.top}:$${columnLetters(a.right)}$${a.bottom}`;

/** A query table's name through a line change of its table's sheet: the table's new range, where rule 6 grew the
 * table past the shifter's text. Null for any other name, or one that did not read exactly its table's range. */
function fedText(
  p: NamesPass,
  name: string,
  scope: SheetKey | null,
  before: string,
  after: string,
): string | null {
  const c = p.c;
  if ("kind" in c) return null;
  const sheet = p.book.model.sheets.find((s) => s.key === c.sheet);
  const table = sheet?.tables.find((t) => t.query?.toLowerCase() === name.toLowerCase());
  if (sheet === undefined || table === undefined || (scope !== null && scope !== sheet.key))
    return null;
  const read = parseA1(before);
  if (!read.ok || read.sheet?.toLowerCase() !== sheet.name.toLowerCase()) return null;
  const m = sameArea(read.range, table.range) ? moved(table, c) : null;
  if (m === null || "broken" in m) return null;
  const now = parseA1(after);
  return now.ok && sameArea(now.range, m.range)
    ? null
    : `${quoteSheet(sheet.name)}!${absolute(m.range)}`;
}

/** Excel's own names for a sheet's print, and what a receipt calls their cells. */
const PRINTS: Readonly<Record<string, string>> = {
  "_xlnm.print_area": "print area",
  "_xlnm.print_titles": "repeated in print",
};

/** One area of a print name written as cells, rows or columns of a sheet, no function in it. */
const AREA = /^(?:'(?:[^']|'')*'|[^'!(),\s]+)!\$?[A-Z]*\$?\d*(?::\$?[A-Z]*\$?\d*)?$/iu;

const areasOf = (text: string): string[] => text.match(/(?:'(?:[^']|'')*'|[^,'])+/gu) ?? [];

/** A print area that starts at the sheet's first row or column still does with lines put in before it, a title over a list; null for any other name. */
function printedOver(name: string, before: string, now: string): string | null {
  const [had, areas] = [areasOf(before), areasOf(now)];
  if (name.toLowerCase() !== "_xlnm.print_area" || had.length !== areas.length) return null;
  const over = areas.map((text, k) => {
    const [was, is] = [parseA1((had[k] ?? "").trim()), parseA1(text.trim())];
    if (!was.ok || !is.ok || !/\d/u.test(text.slice(text.lastIndexOf("!")))) return text;
    const first = { top: was.range.top === 1 ? 1 : is.range.top, left: was.range.left === 1 ? 1 : is.range.left };
    return first.top === is.range.top && first.left === is.range.left ? text : `${text.slice(0, text.lastIndexOf("!") + 1)}${absolute({ ...is.range, ...first })}`;
  });
  return over.join(",") === now ? null : over.join(",");
}

/** The areas a print name keeps where a delete takes the cells of some or all; null for a name some formula works out, and for any other name. */
function printLeft(p: NamesPass, name: string, before: string, now: string): string | null {
  const what = PRINTS[name.toLowerCase()];
  if (what === undefined || "kind" in p.c) return null;
  const [had, left] = [areasOf(before), areasOf(now)];
  if (had.length !== left.length || !had.every((area) => AREA.test(area.trim()))) return null;
  const lost = had.filter((_, k) => left[k]?.includes("#REF!") === true);
  p.out.removed.push(...lost.map((area) => `${what} ${area.replaceAll("$", "")}`));
  return left.filter((area) => !area.includes("#REF!")).join(",");
}

/** One name's text through the change, its broken references, or the refusal of one the shifter cannot move; "gone" for a print name left with no cells. */
function nameEdit(p: NamesPass, el: number, scope: SheetKey | null): RefusalReason | "gone" | null {
  const name = attrAt(p.t, el, "name")?.value ?? "";
  const body = textOf(p.t, el);
  if (body === null || body.text === "") return null;
  const c = "kind" in p.c || name.toLowerCase() !== "_xlnm._filterdatabase" ? p.c : forFilter(p.c);
  const site = siteOf(p.book.model, scope);
  const r: FormulaShift =
    "kind" in c ? tabFormula(body.text, site, c, p.tables) : shiftNamed(body.text, site, c);
  if (!r.ok) {
    if (r.why === "three_d_reference")
      return threeD(c, [`name ${name}: =${shownFormula(body.text)}`]);
    const unread = readsUnnamed(c, scope) || namesSheet(body.text, changedName(p.book.model, c));
    return unread ? formulaUnparsed(c, [`name ${name}`]) : null;
  }
  // The hidden name of a filter goes with the cells the filter was on.
  if (r.broken.length > 0 && name.toLowerCase() === "_xlnm._filterdatabase") return "gone";
  const print = r.broken.length === 0 ? null : printLeft(p, name, body.text, r.text);
  if (print === "") return "gone";
  if (print !== null) {
    p.out.splice(p.book.model.part, textSplice(body, print));
    p.out.rewrites.push({ at: `name ${name}`, holder: "names", now: `=${print}`, where: null });
    return null;
  }
  for (const ref of r.broken)
    p.out.broken.push({ at: `name ${name}`, formula: `=${body.text}`, reads: ref, label: null });
  const fed = fedText(p, name, scope, body.text, r.text) ?? printedOver(name, body.text, r.text);
  if (!r.changed && fed === null) return null;
  const text = fed ?? r.text;
  p.out.splice(p.book.model.part, textSplice(body, text));
  p.out.rewrites.push({ at: `name ${name}`, holder: "names", now: `=${text}`, where: null });
  if (r.grown || fed !== null)
    p.out.widened.push({ at: `name ${name}`, from: `=${body.text}`, to: `=${text}` });
  return null;
}

function rewrite(book: HolderBook, c: AnyChange): HolderResult {
  const t = tokensOf(book.doc, book.model.part);
  const list = childNamed(t, t.root, "definedNames");
  const out = new EditsBuilder();
  if (list === undefined) return out.done();
  const p: NamesPass = { book, t, c, out, tables: tableSheets(book.model) };
  const items = childrenNamed(t, list, "definedName");
  const gone: number[] = [];
  for (const el of items) {
    const local = Number(attrAt(t, el, "localSheetId")?.value ?? Number.NaN);
    const scope: SheetKey | null = book.model.sheets[local]?.key ?? null;
    if ("kind" in c && c.kind === "delete_sheet" && scope === c.sheet) {
      gone.push(el);
      out.removed.push(`name ${attrAt(t, el, "name")?.value ?? ""}, scoped to ${c.name}`);
      continue;
    }
    const refused = nameEdit(p, el, scope);
    if (refused === "gone") gone.push(el);
    else if (refused !== null) return { refused };
  }
  if (gone.length > 0)
    out.splice(
      book.model.part,
      ...(gone.length === items.length ? [removal(t, list)] : gone.map((el) => removal(t, el))),
    );
  return out.done();
}

export const namesHolder: ReferenceHolder = {
  kind: "names",
  ops: ["shift", "rename", "rename_columns", "delete_sheet"],
  rewrite,
};
