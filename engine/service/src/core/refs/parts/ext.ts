// The ext_x14 holder: in each worksheet's extLst, the x14 conditional formats and validation move as the main ones
// do, their xm:sqref with its cells and their xm:f formulas by the anchored rule (rules.ts's ruleOf, given the
// xm:sqref element); a sparkline's xm:sqref, the cell it is drawn in, moves with its cell and goes with it, and its
// xm:f, the cells it reads, moves by the formula shifter. A sheet rename and a sheet delete reach every xm:f. An
// extLst block of another URI that holds a reference refuses an op on its sheet, or one whose text names the sheet
// changed: no holder rewrites it.
import type { RefusalReason } from "@agentic-office/contracts";
import { quoteSheet, type PartName } from "@agentic-office/types";
import type { ExtBlock, SheetModel } from "../../sml/index.ts";
import { decodeAttribute, elementRange, type XmlTokens } from "../../xml/index.ts";
import { shiftStored, siteOf, type FormulaShift } from "../formulas.ts";
import { formulaUnparsed, keptRefers } from "../refusals.ts";
import {
  elementFormula,
  ruleOf,
  ruleSheets,
  type RuleFormula,
  type RulePass,
  type RuleSqref,
} from "../rules.ts";
import {
  areaOfText,
  areaText,
  attrAt,
  attrSplice,
  childrenNamed,
  removal,
  textOf,
  textSplice,
  roundTokens,
} from "../sheet-xml.ts";
import { shiftArea } from "../span.ts";
import {
  EditsBuilder,
  type AnyChange,
  type HolderBook,
  type HolderResult,
  type ReferenceHolder,
} from "../types.ts";
import { changedName, namesSheet, tableSheets, tabFormula } from "./sheet-change.ts";
import { descendantsNamed } from "./xml.ts";

/** An x14 item's <xm:sqref> as a rule's sqref. */
function sqrefEl(t: XmlTokens, item: number): RuleSqref | null {
  const el = descendantsNamed(t, "sqref", item).find((k) => k !== item);
  const body = el === undefined ? null : textOf(t, el);
  return body === null
    ? null
    : { value: body.text.trim(), write: (next) => textSplice(body, next) };
}

/** Every <xm:f> of an item, its rules' and thresholds' among them. */
const formulasOf = (t: XmlTokens, item: number): RuleFormula[] =>
  descendantsNamed(t, "f", item).flatMap((el) => elementFormula(t, el));

/** The items of one known block, and the element whose count moves when some go. */
function itemsOf(
  t: XmlTokens,
  ext: number,
  known: ExtBlock["known"],
): { list: number | undefined; items: number[] } {
  const listName = known === "x14_cf" ? "conditionalFormattings" : "dataValidations";
  const list = descendantsNamed(t, listName, ext)[0];
  const item = known === "x14_cf" ? "conditionalFormatting" : "dataValidation";
  return { list, items: list === undefined ? [] : childrenNamed(t, list, item) };
}

/** x14 conditional formats or validation: ruleOf on each item, the gone ones removed with the count moved. */
function rules(p: RulePass, ext: number, known: ExtBlock["known"]): RefusalReason | null {
  const { list, items } = itemsOf(p.t, ext, known);
  const gone: number[] = [];
  for (const item of items) {
    const r = ruleOf(p, sqrefEl(p.t, item), formulasOf(p.t, item));
    if (r.refused !== null) return r.refused;
    if (!r.kept) gone.push(item);
  }
  if (gone.length === 0 || list === undefined) return null;
  if (gone.length === items.length) {
    p.out.splice(p.part, removal(p.t, ext));
    return null;
  }
  p.out.spliceAll(p.part, gone.map((el) => removal(p.t, el)));
  if (attrAt(p.t, list, "count") !== null)
    p.out.splice(p.part, attrSplice(p.t, list, "count", String(items.length - gone.length)));
  return null;
}

function shifted(p: RulePass, text: string): FormulaShift {
  const site = siteOf(p.book.model, p.sheet.key);
  return "kind" in p.c
    ? tabFormula(text, site, p.c, tableSheets(p.book.model))
    : shiftStored(text, site, p.c);
}

/** One sparkline: its location cell moves or goes, and the cells it reads move. */
function sparkline(p: RulePass, el: number): RefusalReason | null {
  const c = p.c;
  const where = sqrefEl(p.t, el);
  const at = `sparkline ${quoteSheet(p.sheet.name)}!${where?.value ?? ""}`;
  if (where !== null && !("kind" in c) && p.sheet.key === c.sheet) {
    const a = areaOfText(where.value);
    if (a === null) return formulaUnparsed(c, [at]);
    const next = shiftArea(a, { ...c, grow: null });
    if (next === null) {
      p.out.splice(p.part, removal(p.t, el));
      p.out.removed.push(at);
      return null;
    }
    if (areaText(next) !== where.value) p.out.splice(p.part, where.write(areaText(next)));
  }
  for (const f of formulasOf(p.t, el)) {
    const r = shifted(p, f.text);
    if (!r.ok) return formulaUnparsed(c, [at]);
    for (const ref of r.broken) p.out.broken.push({ at, formula: f.text, reads: ref, label: null });
    if (r.changed) p.out.splice(p.part, f.write(r.text));
  }
  return null;
}

function sparklines(p: RulePass, ext: number): RefusalReason | null {
  for (const group of descendantsNamed(p.t, "sparklineGroup", ext)) {
    const own = new Set(descendantsNamed(p.t, "sparkline", group));
    for (const el of own) {
      const refused = sparkline(p, el);
      if (refused !== null) return refused;
    }
    // A group's own xm:f, the date axis, outside its sparklines.
    const inner = new Set([...own].flatMap((s) => descendantsNamed(p.t, "f", s)));
    for (const f of descendantsNamed(p.t, "f", group).filter((k) => !inner.has(k)))
      for (const rf of elementFormula(p.t, f)) {
        const r = shifted(p, rf.text);
        if (r.ok && r.changed) p.out.splice(p.part, rf.write(r.text));
      }
  }
  return null;
}

/** A block of another URI that holds a reference, which the change may reach: any line change on its sheet, or a
 * change whose sheet its text names. */
function foreign(p: RulePass, e: ExtBlock): RefusalReason | null {
  const c = p.c;
  const own = p.sheet.key === c.sheet;
  if (own && "kind" in c && c.kind === "delete_sheet") return null;
  if (!own || "kind" in c) {
    const text = decodeAttribute(p.t.source.slice(e.src.start, e.src.end));
    const name = changedName(p.book.model, c);
    if (!namesSheet(text, `${name}!`) && !namesSheet(text, `${name}'!`)) return null;
  }
  const part: PartName = p.part;
  return keptRefers(c, {
    part,
    kind: "other",
    description: `extLst ${e.uri} on ${p.sheet.name}`,
    reads: [],
    occupies: [],
    free: null,
  });
}

function sheetExt(p: RulePass, s: SheetModel): RefusalReason | null {
  for (const e of s.ext) {
    if (!e.refs) continue;
    const ext = descendantsNamed(p.t, "ext").find((k) => elementRange(p.t, k).from === e.src.start);
    if (ext === undefined) continue;
    const refused =
      e.known === "x14_cf" || e.known === "x14_dv"
        ? rules(
            { ...p, what: e.known === "x14_cf" ? "x14 conditional format" : "x14 validation" },
            ext,
            e.known,
          )
        : e.known === "sparklines"
          ? sparklines(p, ext)
          : foreign(p, e);
    if (refused !== null) return refused;
  }
  return null;
}

function rewrite(book: HolderBook, c: AnyChange): HolderResult {
  const out = new EditsBuilder();
  for (const s of ruleSheets(book, c)) {
    if (s.part === null || s.ext.length === 0) continue;
    const t = roundTokens(book.doc, s.part);
    const p: RulePass = {
      book,
      sheet: s,
      part: s.part,
      t,
      c,
      out,
      kind: "ext_x14",
      what: "x14 rule",
    };
    const refused = sheetExt(p, s);
    if (refused !== null) return { refused };
  }
  return out.done();
}

export const extX14Holder: ReferenceHolder = {
  kind: "ext_x14",
  ops: ["shift", "rename", "rename_columns", "delete_sheet"],
  rewrite,
};
