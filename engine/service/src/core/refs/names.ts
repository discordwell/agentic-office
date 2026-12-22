// The names holder: each <definedName>'s text in the workbook part, through the formula shifter and rule 6. A name
// scoped to a sheet reads a bare reference on that sheet; a workbook-wide one reads none, so its bare references never
// move. A name that would become #REF! is a broken reference, a print area among them. A sheet rename prints each name
// that names the sheet with its new name. A sheet delete removes the names scoped to the sheet, print areas and titles
// among them, and names each other name that reads it as a broken reference; the sheet operation renumbers the
// localSheetId of the rest after this holder's edit is written. The name of the query table that fills a table reads
// that table's range, and Excel refuses the file when they part, so it takes the table's range through every line
// change, rule 6's growth included.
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
import { shiftStored, siteOf, type FormulaShift } from "./formulas.ts";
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

/** One name's text through the change, its broken references, or the refusal of one the shifter cannot move. */
function nameEdit(p: NamesPass, el: number, scope: SheetKey | null): RefusalReason | null {
  const name = attrAt(p.t, el, "name")?.value ?? "";
  const body = textOf(p.t, el);
  if (body === null || body.text === "") return null;
  const c = "kind" in p.c || name.toLowerCase() !== "_xlnm._filterdatabase" ? p.c : forFilter(p.c);
  const site = siteOf(p.book.model, scope);
  const r: FormulaShift =
    "kind" in c ? tabFormula(body.text, site, c, p.tables) : shiftStored(body.text, site, c);
  if (!r.ok) {
    if (r.why === "three_d_reference")
      return threeD(c, [`name ${name}: =${shownFormula(body.text)}`]);
    const unread = readsUnnamed(c, scope) || namesSheet(body.text, changedName(p.book.model, c));
    return unread ? formulaUnparsed(c, [`name ${name}`]) : null;
  }
  for (const ref of r.broken)
    p.out.broken.push({ at: `name ${name}`, formula: `=${body.text}`, reads: ref, label: null });
  const fed = fedText(p, name, scope, body.text, r.text);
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
    if (refused !== null) return { refused };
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
