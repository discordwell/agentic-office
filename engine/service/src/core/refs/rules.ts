// The conditional and validation holders: on the changed sheet each rule's sqref shrinks, grows and moves, and a
// rule whose every cell is deleted goes with them, listed in the receipt. On every sheet each rule's formulas, and a
// color scale's, data bar's or icon set's thresholds (cfvo val), move by the anchored rule: written for the top-left
// cell of the first range, translated to the cell that anchors the rule after the change, then shifted. A reference
// that still names a deleted cell from the new anchor is a broken reference. A formula the tokenizer cannot read, or
// an sqref that reads as no range, on the sheet or naming it, refuses the op, as a 3D reference over the sheet does.
// A sheet rename prints each formula that names the sheet with its new name, and a sheet delete names each formula
// that reads it as a broken reference. The x14 rules in extLst are parts/ext.ts's, which pass their own sqref to
// ruleOf.
import type { RefusalReason } from "@agentic-office/contracts";
import { quoteSheet, type Area, type PartName } from "@agentic-office/types";
import type { SheetModel } from "../sml/index.ts";
import { childElements, type XmlSplice, type XmlTokens } from "../xml/index.ts";
import { shownFormula, type CellPos } from "../formula/index.ts";
import { shiftRuleFormula, siteOf, type FormulaShift } from "./formulas.ts";
import { changedName, namesSheet, readsUnnamed, tableSheets, tabFormula } from "./parts/sheet-change.ts";
import { formulaUnparsed, threeD } from "./refusals.ts";
import {
  areaText,
  attrAt,
  attrSplice,
  childNamed,
  childrenNamed,
  removal,
  sqrefAreas,
  textOf,
  textSplice,
  roundTokens,
  type RefArea,
} from "./sheet-xml.ts";
import { sameArea, shiftArea } from "./span.ts";
import {
  EditsBuilder,
  type AnyChange,
  type HolderBook,
  type HolderKind,
  type HolderResult,
  type ReferenceHolder,
} from "./types.ts";

export interface RulePass {
  readonly book: HolderBook;
  readonly sheet: SheetModel;
  readonly part: PartName;
  readonly t: XmlTokens;
  readonly c: AnyChange;
  readonly out: EditsBuilder;
  readonly kind: HolderKind;
  readonly what: string;
}

/** A formula a rule holds, as stored without its "=", and the splice that writes a new one in its place. */
export interface RuleFormula {
  readonly text: string;
  readonly write: (next: string) => XmlSplice;
}

/** A rule's sqref as the part holds it: an attribute, or x14's <xm:sqref> element. */
export interface RuleSqref {
  readonly value: string;
  readonly write: (next: string) => XmlSplice;
}

/** A <formula>, <formula1> or <formula2> element's text. */
export function elementFormula(t: XmlTokens, el: number): RuleFormula[] {
  const body = textOf(t, el);
  return body === null || body.text === ""
    ? []
    : [{ text: body.text, write: (next) => textSplice(body, next) }];
}

/** Each threshold of a cfRule's colorScale, dataBar or iconSet that holds a value: a number or a formula. */
function thresholds(t: XmlTokens, rule: number): RuleFormula[] {
  return childElements(t, rule)
    .flatMap((k) => childrenNamed(t, k, "cfvo"))
    .flatMap((v) => {
      const val = attrAt(t, v, "val");
      return val === null || val.value === ""
        ? []
        : [{ text: val.value, write: (next: string) => attrSplice(t, v, "val", next) }];
    });
}

/** A cfRule's formulas and its thresholds that hold a value. */
export const ruleFormulas = (t: XmlTokens, rule: number): RuleFormula[] => [
  ...childrenNamed(t, rule, "formula").flatMap((el) => elementFormula(t, el)),
  ...thresholds(t, rule),
];

/** The sqref after a line change on its sheet: its text, or null when the change deletes every cell of it. A tab
 * change moves no cell. */
function movedSqref(p: RulePass, areas: readonly RefArea[], was: string): string | null {
  const c = p.c;
  if ("kind" in c || p.sheet.key !== c.sheet) return was;
  const moved = areas.flatMap((a) => shiftArea(a, c) ?? []);
  return moved.length === 0 ? null : moved.map(areaText).join(" ");
}

/** The rule sits on the changed sheet, or a text of it names that sheet. A deleted sheet's own rules go with it. */
function mayRead(p: RulePass, texts: readonly string[]): boolean {
  const c = p.c;
  if (readsUnnamed(c, p.sheet.key)) return !("kind" in c && c.kind === "delete_sheet");
  const changed = changedName(p.book.model, c);
  return texts.some((t) => namesSheet(t, changed));
}

/** The refusal of a formula the shifter cannot move: a 3D span over the sheet, or text the tokenizer cannot read
 * on the changed sheet or naming it. */
function unshifted(p: RulePass, why: string, text: string, at: string): RefusalReason | null {
  if (why === "three_d_reference") return threeD(p.c, [`${p.what} ${at}: =${shownFormula(text)}`]);
  if (why === "unparsed" && mayRead(p, [text])) return formulaUnparsed(p.c, [`${p.what} ${at}`]);
  return null;
}

function shiftedRule(
  p: RulePass,
  f: RuleFormula,
  anchor: CellPos,
  areas: readonly Area[],
  lands: CellPos | undefined,
): FormulaShift {
  const site = siteOf(p.book.model, p.sheet.key);
  return "kind" in p.c
    ? tabFormula(f.text, site, p.c, tableSheets(p.book.model))
    : shiftRuleFormula(f.text, anchor, areas, site, p.c, lands);
}

/** One rule's formulas, each through the anchored rule, or the refusal of one it cannot move; `next`: its sqref after the change. */
function formulas(
  p: RulePass,
  fs: readonly RuleFormula[],
  areas: readonly Area[],
  sqref: string,
  next: string,
): RefusalReason | null {
  const first = areas[0];
  if (first === undefined) return null;
  const anchor = { row: first.top, col: first.left };
  const start = sqrefAreas(next)?.[0];
  const lands = start === undefined ? undefined : { row: start.top, col: start.left };
  const at = `${quoteSheet(p.sheet.name)}!${sqref}`;
  for (const f of fs) {
    const r = shiftedRule(p, f, anchor, areas, lands);
    if (!r.ok) {
      const refused = unshifted(p, r.why, f.text, at);
      if (refused !== null) return refused;
      continue;
    }
    for (const ref of r.broken)
      p.out.broken.push({
        at,
        formula: `${p.what}: =${shownFormula(f.text)}`,
        reads: ref.includes("!") ? ref : `${quoteSheet(p.sheet.name)}!${ref}`,
        label: null,
      });
    if (!r.changed) continue;
    p.out.splice(p.part, f.write(r.text));
    p.out.rewrites.push({ at, holder: p.kind, now: `=${shownFormula(r.text)}`, where: p.what });
  }
  return null;
}

/** A rule element's sqref attribute. */
export function sqrefAttr(t: XmlTokens, el: number): RuleSqref | null {
  const a = attrAt(t, el, "sqref");
  return a === null ? null : { value: a.value, write: (next) => attrSplice(t, el, "sqref", next) };
}

/** One rule: its sqref and its formulas. False when the change removed it. A refusal, if any. */
export function ruleOf(
  p: RulePass,
  sqref: RuleSqref | null,
  fs: readonly RuleFormula[],
): { kept: boolean; refused: RefusalReason | null } {
  if (sqref === null) return { kept: true, refused: null };
  const areas = sqrefAreas(sqref.value);
  if (areas === null) {
    const at = `${p.what} ${quoteSheet(p.sheet.name)}!${sqref.value}`;
    const texts = fs.map((f) => f.text);
    return { kept: true, refused: mayRead(p, texts) ? formulaUnparsed(p.c, [at]) : null };
  }
  if (areas.length === 0) return { kept: true, refused: null };
  const next = movedSqref(p, areas, sqref.value);
  if (next === null) {
    p.out.removed.push(`${p.what} ${sqref.value}`);
    return { kept: false, refused: null };
  }
  const c = p.c;
  if (next !== sqref.value && !("kind" in c)) {
    p.out.splice(p.part, sqref.write(next));
    const grew = areas.some((a, i) => {
      const m = shiftArea(a, { ...c, grow: null });
      const g = sqrefAreas(next)?.[i];
      return m !== null && g !== undefined && !sameArea(m, g);
    });
    if (grew)
      p.out.widened.push({
        at: `${quoteSheet(p.sheet.name)}!${sqref.value}`,
        from: sqref.value,
        to: next,
      });
  }
  return { kept: true, refused: formulas(p, fs, areas, sqref.value, next) };
}

function conditional(p: RulePass): RefusalReason | null {
  for (const cf of childrenNamed(p.t, p.t.root, "conditionalFormatting")) {
    const fs = childrenNamed(p.t, cf, "cfRule").flatMap((rule) => ruleFormulas(p.t, rule));
    const r = ruleOf(p, sqrefAttr(p.t, cf), fs);
    if (r.refused !== null) return r.refused;
    if (!r.kept) p.out.splice(p.part, removal(p.t, cf));
  }
  return null;
}

function validation(p: RulePass): RefusalReason | null {
  const list = childNamed(p.t, p.t.root, "dataValidations");
  if (list === undefined) return null;
  const items = childrenNamed(p.t, list, "dataValidation");
  const gone: number[] = [];
  for (const dv of items) {
    const fs = ["formula1", "formula2"].flatMap((name) => {
      const el = childNamed(p.t, dv, name);
      return el === undefined ? [] : elementFormula(p.t, el);
    });
    const r = ruleOf(p, sqrefAttr(p.t, dv), fs);
    if (r.refused !== null) return r.refused;
    if (!r.kept) gone.push(dv);
  }
  if (gone.length === 0) return null;
  if (gone.length === items.length) {
    p.out.splice(p.part, removal(p.t, list));
    return null;
  }
  p.out.spliceAll(p.part, gone.map((dv) => removal(p.t, dv)));
  if (attrAt(p.t, list, "count") !== null)
    p.out.splice(p.part, attrSplice(p.t, list, "count", String(items.length - gone.length)));
  return null;
}

/** The worksheets a holder of rules visits: every one, less a sheet the change deletes. */
export function ruleSheets(book: HolderBook, c: AnyChange): SheetModel[] {
  return book.model.sheets.filter(
    (s) =>
      s.kind === "worksheet" &&
      s.part !== null &&
      !("kind" in c && c.kind === "delete_sheet" && s.key === c.sheet),
  );
}

function holder(kind: "conditional" | "validation"): ReferenceHolder {
  const what = kind === "conditional" ? "conditional format" : "validation";
  const pass = kind === "conditional" ? conditional : validation;
  return {
    kind,
    ops: ["shift", "rename", "rename_columns", "delete_sheet"],
    rewrite(book: HolderBook, c: AnyChange): HolderResult {
      const out = new EditsBuilder();
      for (const sheet of ruleSheets(book, c)) {
        if (sheet.part === null) continue;
        const t = roundTokens(book.doc, sheet.part);
        const refused = pass({ book, sheet, part: sheet.part, t, c, out, kind, what });
        if (refused !== null) return { refused };
      }
      return out.done();
    },
  };
}

export const conditionalHolder: ReferenceHolder = holder("conditional");
export const validationHolder: ReferenceHolder = holder("validation");
