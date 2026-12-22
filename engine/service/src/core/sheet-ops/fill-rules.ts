// The conditional formats and validations a fill carries: Excel's fill copies its source cell's formats, so each rule
// over the cell a fill copies (`like`), or over the cells just above a column the fill continues, grows to cover the
// filled cells, so a highlight does not stop at the row its rule ended on while the fill runs on. Rules in an extLst
// (x14) are left as they are.
import type { OpenDocument, SheetReceiptNote } from "@agentic-office/contracts";
import { shownFormula } from "../formula/index.ts";
import { formatA1, type CellAt, type RangeAt, type SheetKey } from "@agentic-office/types";
import type { PartEdit } from "../opc/index.ts";
import { elementFormula, ruleFormulas } from "../refs/rules.ts";
import {
  attrAt,
  attrSplice,
  childNamed,
  childrenNamed,
  removal,
  sqrefAreas,
  textOf,
  textSplice,
  tokensOf,
} from "../refs/sheet-xml.ts";
import type { SheetModel, WorkbookModel } from "../sml/index.ts";
import { rowsText } from "./filter-check.ts";
import { filterNames, filterSplices, type FilterMove } from "./filter-move.ts";
import { mergeSplices } from "./merges.ts";
import { anchoredFirst, ruleFormulaAt } from "./rule-anchor.ts";
import { madeSplices, type MadeAt, type RuleMade } from "./rule-made.ts";
import { nthOn, sameAreas, withNth } from "./rule-nth.ts";
import {
  elementRange,
  escapeText,
  localName,
  spliceXml,
  tagName,
  TOKEN,
  type XmlSplice,
  type XmlTokens,
} from "../xml/index.ts";

export interface RuleGrowth {
  readonly sheet: SheetKey;
  /**
   * "filter": the sheet's filter buttons, moved by a format op (filter-move.ts); a fill never moves them. "merge": a
   * merge a write undid (merges.ts), its `to` empty.
   */
  readonly kind: "conditional" | "validation" | "filter" | "merge";
  /** The rule's areas as the file holds them, which of several rules on them it is, and as the fill leaves them. */
  readonly from: readonly RangeAt[];
  readonly nth?: number;
  readonly to: readonly RangeAt[];
  /** A drop-down list's new formula1 (rule-list.ts); undefined keeps its choices. With no `from`, a new list. */
  readonly list?: string;
  /** Filter buttons taken off: the rows their criteria hid, which show again. */
  readonly shows?: readonly number[];
  /** A conditional format's rules made or written anew (rule-made.ts). With no `from`, a new one. */
  readonly make?: RuleMade;
}

const covers = (a: RangeAt, at: CellAt): boolean =>
  at.row >= a.top && at.row <= a.bottom && at.col >= a.left && at.col <= a.right;

/** The filled range goes on down the area: the same columns, from the row under it. */
const under = (a: RangeAt, r: RangeAt): boolean =>
  a.left === r.left && a.right === r.right && a.bottom + 1 === r.top;

/** The filled range goes on right of the area: the same rows, from the column after it. */
const after = (a: RangeAt, r: RangeAt): boolean =>
  a.top === r.top && a.bottom === r.bottom && a.right + 1 === r.left;

/** The areas with the filled range joined: an area it continues down or right takes it, else it is one more. */
function joined(areas: readonly RangeAt[], r: RangeAt): RangeAt[] {
  const below = areas.findIndex((a) => under(a, r));
  const beside = areas.findIndex((a) => after(a, r));
  const k = below >= 0 ? below : beside;
  const at = areas[k];
  if (at === undefined) return [...areas, r];
  const grown = below >= 0 ? { ...at, bottom: r.bottom } : { ...at, right: r.right };
  return areas.map((a, i) => (i === k ? grown : a));
}

/**
 * Whether the rule follows the fill: it covers the copied cell, or it ends just above the filled range, or just left
 * of it where the rule runs across (several columns, or one row). A rule down one column stays there when a fill runs
 * down the next column: that is a column of other content.
 */
function follows(areas: readonly RangeAt[], r: RangeAt, like: CellAt | null): boolean {
  if (
    areas.some(
      (a) => r.top >= a.top && r.bottom <= a.bottom && r.left >= a.left && r.right <= a.right,
    )
  )
    return false;
  if (like !== null && areas.some((a) => covers(a, like))) return true;
  return areas.some(
    (a) => under(a, r) || (after(a, r) && (a.right > a.left || a.top === a.bottom)),
  );
}

/** Each rule of the sheet a fill of `range` carries, grown; `held` is what earlier fills of the call grew. */
export function rulesFollowing(
  sheet: SheetModel,
  range: RangeAt,
  like: CellAt | null,
  held: readonly RuleGrowth[],
): RuleGrowth[] {
  const rules = [
    ...withNth(sheet.conditional.filter((c) => c.from === "main")).map((r) => ({ ...r, kind: "conditional" as const })),
    ...withNth(sheet.validations.filter((v) => v.from === "main")).map((r) => ({ ...r, kind: "validation" as const })),
  ];
  const out: RuleGrowth[] = [];
  for (const { kind, rule, nth } of rules) {
    const grown = { sheet: sheet.key, kind, from: rule.at, nth };
    const was = held.find((g) => sameRule(g, grown));
    const now = was?.to ?? rule.at;
    if (follows(now, range, like)) out.push({ ...(was ?? grown), to: joined(now, range) });
  }
  return out;
}

const sameRule = (a: Omit<RuleGrowth, "to">, b: Omit<RuleGrowth, "to">): boolean =>
  a.sheet === b.sheet &&
  a.kind === b.kind &&
  a.from.length > 0 &&
  sameAreas(a.from, b.from) &&
  (a.nth ?? 0) === (b.nth ?? 0);

/** The growths with `more` among them: a later one of a rule stands in the place of the earlier, which it grew from. */
export function withGrowths(rules: readonly RuleGrowth[], more: readonly RuleGrowth[]): RuleGrowth[] {
  const out = [...rules];
  for (const g of more) {
    const i = out.findIndex((x) => sameRule(x, g));
    if (i >= 0) out[i] = g;
    else out.push(g);
  }
  return out;
}

const sqrefText = (areas: readonly RangeAt[]): string =>
  areas.map((a) => formatA1(a, null)).join(" ");

const areasAt = (t: XmlTokens, el: number) => sqrefAreas(attrAt(t, el, "sqref")?.value ?? "");

const isRemoval = (r: RuleGrowth, kind: RuleGrowth["kind"]): boolean =>
  r.kind === kind && r.to.length === 0;

/** The formulas of a rule's element that its new first cell holds in another form (rule-anchor.ts). */
function movedFormulas(t: XmlTokens, el: number, r: RuleGrowth): XmlSplice[] {
  const held =
    r.kind === "conditional"
      ? childrenNamed(t, el, "cfRule").flatMap((rule, k) =>
          r.make?.rules[k] == null ? ruleFormulas(t, rule) : [],
        )
      : [...(r.list === undefined ? ["formula1"] : []), "formula2"].flatMap((name) => {
          const f = childNamed(t, el, name);
          return f === undefined ? [] : elementFormula(t, f);
        });
  return held.flatMap((f) => {
    const now = ruleFormulaAt(f.text, r.from, r.to);
    return now === f.text ? [] : [f.write(now)];
  });
}

/** The rule's element with its new areas, its formulas at them and its list's new formula1, each where it changed. */
function ruleSplices(t: XmlTokens, el: number, r: RuleGrowth): XmlSplice[] {
  const out = movedFormulas(t, el, r);
  const to = anchoredFirst(r.to);
  if (!sameAreas(areasAt(t, el) ?? [], to))
    out.push(attrSplice(t, el, "sqref", sqrefText(to)));
  const f = r.list === undefined ? undefined : childNamed(t, el, "formula1");
  if (r.list === undefined || f === undefined) return out;
  const held = textOf(t, f);
  // An empty <formula1/> has no text to replace: the element is written whole.
  const whole = elementRange(t, f);
  const text = `<formula1>${escapeText(r.list)}</formula1>`;
  out.push(held === null ? { from: whole.from, to: whole.to, text } : textSplice(held, r.list));
  return out;
}

/** CT_Worksheet's children after <dataValidations> (ECMA-376 Part 1, 18.3.1.99): a new one goes before the first. */
const AFTER_VALIDATIONS = [
  "hyperlinks",
  "printOptions",
  "pageMargins",
  "pageSetup",
  "headerFooter",
  "rowBreaks",
  "colBreaks",
  "customProperties",
  "cellWatches",
  "ignoredErrors",
  "smartTags",
  "drawing",
  "legacyDrawing",
  "legacyDrawingHF",
  "drawingHF",
  "picture",
  "oleObjects",
  "controls",
  "webPublishItems",
  "tableParts",
  "extLst",
];

/** A new drop-down list as Excel writes one: blanks allowed, its input and error messages on. */
const newList = (p: string, r: RuleGrowth): string =>
  `<${p}dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="${sqrefText(r.to)}">` +
  `<${p}formula1>${escapeText(r.list ?? "")}</${p}formula1></${p}dataValidation>`;

/**
 * The new lists written last in the sheet's <dataValidations>, its count `count`, or in a new one where CT_Worksheet
 * takes it.
 */
function newListSplices(
  t: XmlTokens,
  list: number | undefined,
  made: readonly RuleGrowth[],
  count: number,
): XmlSplice[] {
  const root = tagName(t, t.root);
  const p = root.slice(0, root.length - localName(root).length);
  const text = made.map((r) => newList(p, r)).join("");
  const whole = `<${p}dataValidations count="${count}">${text}</${p}dataValidations>`;
  if (list !== undefined && t.kind[list] !== TOKEN.empty) {
    const end = t.start[t.pair[list] ?? list] ?? 0;
    return [attrSplice(t, list, "count", String(count)), { from: end, to: end, text }];
  }
  if (list !== undefined) return [{ ...elementRange(t, list), text: whole }];
  const next = AFTER_VALIDATIONS.map((n) => childNamed(t, t.root, n)).find((e) => e !== undefined);
  const at = next === undefined ? (t.start[t.pair[t.root] ?? t.root] ?? 0) : elementRange(t, next).from;
  return [{ from: at, to: at, text: whole }];
}

/** The conditional formats a save makes or writes anew, each with its element where it has one. */
const madeOf = (
  mine: readonly RuleGrowth[],
  found: readonly { readonly r: RuleGrowth; readonly el: number }[],
): MadeAt[] =>
  mine.flatMap((r) => {
    if (r.make === undefined || r.to.length === 0) return [];
    const el = r.from.length === 0 ? null : found.find((f) => f.r === r)?.el;
    return el === undefined ? [] : [{ el, to: anchoredFirst(r.to), made: r.make }];
  });

/**
 * Each sheet's part with every grown or moved rule's sqref written, on its own element of those that read its old areas,
 * a changed list's formula1 written, each rule moved to no area removed, and each new list written; the filter
 * buttons moved, with the workbook part's name for them.
 */
export function rulesEdits(
  doc: OpenDocument,
  model: WorkbookModel,
  rules: readonly RuleGrowth[],
): PartEdit[] {
  const out: PartEdit[] = [];
  const filters = new Map<SheetModel, FilterMove>();
  for (const sheet of model.sheets) {
    const mine = rules.filter((r) => r.sheet === sheet.key);
    if (mine.length === 0 || sheet.part === null) continue;
    const t = tokensOf(doc, sheet.part);
    const list = childNamed(t, t.root, "dataValidations");
    const els = {
      conditional: childrenNamed(t, t.root, "conditionalFormatting"),
      validation: list === undefined ? [] : childrenNamed(t, list, "dataValidation"),
    };
    const made = mine.filter((r) => r.kind === "validation" && r.from.length === 0);
    const found = mine.flatMap((r) => {
      if (r.kind === "filter" || r.kind === "merge" || r.from.length === 0) return [];
      const el = nthOn(els[r.kind], (e) => areasAt(t, e), r);
      return el === undefined ? [] : [{ r, el }];
    });
    const lists =
      els.validation.length - found.filter((f) => isRemoval(f.r, "validation")).length + made.length;
    const gone = new Set(found.flatMap((f) => (isRemoval(f.r, "conditional") ? [f.el] : [])));
    const splices: XmlSplice[] = [
      ...mergeSplices(
        t,
        mine.flatMap((r) => (r.kind === "merge" ? r.from : [])),
      ),
      ...madeSplices(t, madeOf(mine, found), gone, ["dataValidations", ...AFTER_VALIDATIONS]),
    ];
    const moved = mine.find((r) => r.kind === "filter");
    const from = moved?.from[0];
    if (moved !== undefined && from !== undefined) {
      const move = { from, to: moved.to[0] ?? null, shows: moved.shows ?? [] };
      filters.set(sheet, move);
      splices.push(...filterSplices(t, move));
    }
    for (const { r, el } of found)
      if (r.to.length > 0) splices.push(...ruleSplices(t, el, r));
      else if (r.kind === "conditional" || lists > 0) splices.push(removal(t, el));
    // The last list removed takes its <dataValidations> with it; else its count says how many are left.
    if (made.length > 0) splices.push(...newListSplices(t, list, made, lists));
    else if (list !== undefined && lists !== els.validation.length)
      splices.push(lists === 0 ? removal(t, list) : attrSplice(t, list, "count", String(lists)));
    if (splices.length > 0) out.push({ part: sheet.part, text: spliceXml(t.source, splices) });
  }
  const names = filterNames(doc, model, filters);
  return names.length === 0
    ? out
    : [...out, { part: model.part, text: spliceXml(tokensOf(doc, model.part).source, names) }];
}

/** A conditional format's test as its new first cell holds it, "A2>0", where that is another than it was. */
function testNow(sheet: SheetModel | undefined, r: RuleGrowth): string | undefined {
  if (r.kind !== "conditional" || r.to.length === 0 || r.make !== undefined) return undefined;
  const rule = nthOn(sheet?.conditional.filter((c) => c.from === "main") ?? [], (c) => c.at, r);
  const tests = rule?.rules.flatMap((x) => x.formulas);
  const moved = tests?.find((f) => ruleFormulaAt(f, r.from, r.to) !== f);
  return moved === undefined ? undefined : shownFormula(ruleFormulaAt(moved, r.from, r.to));
}

/** The receipt's note of a rule a fill grew or a format moved; `to` is "" for one removed. */
export const grownNote = (model: WorkbookModel, r: RuleGrowth): SheetReceiptNote => {
  const sheet = model.sheets.find((s) => s.key === r.sheet);
  const at = (areas: readonly RangeAt[]): string => areas.map((a) => formatA1(a, sheet?.name ?? null)).join(" ");
  if (r.kind === "merge") return { note: "merge_undone", merge: at(r.from) };
  const test = testNow(sheet, r);
  const to = at(r.to.length === 0 ? r.to : anchoredFirst(r.to));
  const shows = r.shows === undefined || r.shows.length === 0 ? {} : { shows: rowsText(r.shows) };
  return { note: "rule_extended", what: r.kind, from: at(r.from), to, ...(test === undefined ? {} : { test }), ...shows };
};
