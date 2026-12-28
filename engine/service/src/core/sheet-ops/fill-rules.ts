// The conditional formats and validations a fill carries: Excel's fill copies its source cell's formats, so each rule
// over the cell a fill copies (`like`), or over the cells just above a column the fill continues, grows to cover the
// filled cells, so a highlight does not stop at the row its rule ended on while the fill runs on. Rules in an extLst
// (x14) are left as they are.
import type { OpenDocument, SheetReceiptNote } from "@agentic-office/contracts";
import { shownFormula } from "../formula/index.ts";
import { formatA1, type CellAt, type CellsTake, type RangeAt, type SheetKey, type TakesSaid } from "@agentic-office/types";
import type { PartEdit } from "../opc/index.ts";
import { elementFormula, ruleFormulas } from "../refs/rules.ts";
import {
  attrAt,
  attrSplice,
  childNamed,
  childrenNamed,
  listSplices,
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
import { areasWithout, validationsHeld } from "./one-validation.ts";
import { anchoredFirst, ruleFormulaAt } from "./rule-anchor.ts";
import { madeSplices, type MadeAt, type RuleMade } from "./rule-made.ts";
import { nthOn, sameAreas, withNth } from "./rule-nth.ts";
import {
  attributesOf,
  elementRange,
  escapeAttribute,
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
   * "filter": the sheet's filter buttons, moved by a format op (filter-move.ts); a fill never moves them. "merge":
   * cells merged or parted (merges.ts).
   */
  readonly kind: "conditional" | "validation" | "filter" | "merge";
  /** The rule's areas as the file holds them, which of several rules on them it is, and as the fill leaves them. */
  readonly from: readonly RangeAt[];
  readonly nth?: number;
  readonly to: readonly RangeAt[];
  /** A drop-down list's new formula1 (rule-list.ts); undefined keeps its choices. With no `from`, a new list. */
  readonly list?: string;
  /** What the cells take from now on, and the words beside them, its formulas as the file holds them. With no `from`, a new validation. */
  readonly takes?: CellsTake;
  readonly says?: TakesSaid;
  /** Filter buttons taken off: the rows their criteria hid, which show again. */
  readonly shows?: readonly number[];
  /** A conditional format's rules made or written anew (rule-made.ts). With no `from`, a new one. */
  readonly make?: RuleMade;
  /** A merge a format op asks for or parts; none for one a write undid. */
  readonly asked?: true;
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

/**
 * Each rule of the sheet a fill of `range` carries, grown; `held` is what earlier fills of the call grew. A cell of the
 * range that has a validation keeps it.
 */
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
    if (!follows(now, range, like)) continue;
    const taken = kind === "validation" ? validationsHeld(sheet, withGrowths(held, out)).flatMap((h) => h.to) : [];
    const more = areasWithout([range], taken);
    if (more.length > 0) out.push({ ...(was ?? grown), to: more.reduce<readonly RangeAt[]>(joined, now) });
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

/** Words as an attribute holds them, a line's break as Excel writes it. */
const attribute = (text: string): string => escapeAttribute(text.replace(/_x(?=[0-9A-Fa-f]{4}_)/gu, "_x005F_x").replace(/\r\n?|\n/gu, "_x000a_"), '"');

/** A validation's element written anew: what it takes, where that is asked, and the words beside its cells; all else of it as it was. */
function validationXml(t: XmlTokens, el: number, r: RuleGrowth): string {
  const { takes, says } = r;
  const tag = tagName(t, el);
  const p = tag.slice(0, tag.length - localName(tag).length);
  const had = new Map(attributesOf(t, el).map((a) => [a.name, a.raw]));
  const put = (name: string, raw: string | null): void => void (raw === null ? had.delete(name) : had.set(name, raw));
  put("sqref", sqrefText(anchoredFirst(r.to)));
  if (takes !== undefined) {
    put("type", takes.type);
    put("operator", takes.operator === null || takes.operator === "between" ? null : takes.operator);
    if (takes.type !== "list") put("showDropDown", null);
  }
  for (const [name, title, shows, text] of [["prompt", "promptTitle", "showInputMessage", says?.hint], ["error", "errorTitle", "showErrorMessage", says?.error]] as const) {
    if (text === undefined) continue;
    put(name, text === null ? null : attribute(text));
    if (text === null) put(title, null);
    else put(shows, "1");
  }
  const stood = (name: string): string | null => {
    const f = childNamed(t, el, name);
    const held = f === undefined ? [] : elementFormula(t, f);
    return held[0] === undefined ? null : ruleFormulaAt(held[0].text, r.from, r.to);
  };
  const formulas = takes === undefined ? [r.list ?? stood("formula1"), stood("formula2")] : [takes.formula1, takes.formula2];
  const attributes = [...had].map(([name, raw]) => ` ${name}="${raw.replaceAll('"', "&quot;")}"`).join("");
  return `<${tag}${attributes}>${formulas.map((f, k) => (f === null ? "" : `<${p}formula${k + 1}>${escapeText(f)}</${p}formula${k + 1}>`)).join("")}</${tag}>`;
}

/** The rule's element with its new areas, its formulas at them and its list's new formula1, each where it changed. */
function ruleSplices(t: XmlTokens, el: number, r: RuleGrowth): XmlSplice[] {
  if (r.takes !== undefined || r.says !== undefined) return [{ ...elementRange(t, el), text: validationXml(t, el, r) }];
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

/** A new validation as Excel writes one: blanks allowed, its input and error messages on. */
function newList(p: string, { takes, says, list = "", to }: RuleGrowth): string {
  const { type, operator, formula1, formula2 } = takes ?? { type: "list", operator: null, formula1: list, formula2: null };
  const words = [["error", says?.error], ["prompt", says?.hint]].map(([name, text]) => (text == null ? "" : ` ${name}="${attribute(text)}"`)).join("");
  return (
    `<${p}dataValidation type="${type}"${operator === null || operator === "between" ? "" : ` operator="${operator}"`} allowBlank="1" showInputMessage="1" showErrorMessage="1"${words} sqref="${sqrefText(to)}">` +
    `<${p}formula1>${escapeText(formula1)}</${p}formula1>${formula2 === null ? "" : `<${p}formula2>${escapeText(formula2)}</${p}formula2>`}</${p}dataValidation>`
  );
}

/** The new lists written last in the sheet's <dataValidations>, its count `count`. */
function newListSplices(t: XmlTokens, made: readonly RuleGrowth[], count: number): XmlSplice[] {
  const root = tagName(t, t.root);
  const p = root.slice(0, root.length - localName(root).length);
  return listSplices(t, "dataValidations", made.map((r) => newList(p, r)).join(""), AFTER_VALIDATIONS, count);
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

/** The merges the rules, in their order, take off the sheet and put on it. */
function mergesOf(rules: readonly RuleGrowth[]): readonly [gone: RangeAt[], made: RangeAt[]] {
  const [gone, made]: [RangeAt[], RangeAt[]] = [[], []];
  for (const r of rules.filter((x) => x.kind === "merge")) {
    for (const m of r.from) {
      const own = made.findIndex((x) => sameAreas([x], [m]));
      if (own < 0) gone.push(m);
      else made.splice(own, 1);
    }
    made.push(...r.to);
  }
  return [gone, made];
}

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
    const moved = mine.find((r) => r.kind === "filter");
    const move = moved === undefined ? null : { from: moved.from[0] ?? null, to: moved.to[0] ?? null, shows: moved.shows ?? [] };
    if (move !== null) filters.set(sheet, move);
    // In the order CT_Worksheet has them, as new ones may go at one place.
    const splices: XmlSplice[] = [
      ...(move === null ? [] : filterSplices(t, move)),
      ...mergeSplices(t, ...mergesOf(mine)),
      ...madeSplices(t, madeOf(mine, found), gone, ["dataValidations", ...AFTER_VALIDATIONS]),
    ];
    for (const { r, el } of found)
      if (r.to.length > 0) splices.push(...ruleSplices(t, el, r));
      else if (r.kind === "conditional" || lists > 0) splices.push(removal(t, el));
    // The last list removed takes its <dataValidations> with it; else its count says how many are left.
    if (made.length > 0) splices.push(...newListSplices(t, made, lists));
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
  if (r.kind === "merge" && r.asked !== true) return { note: "merge_undone", merge: at(r.from) };
  const test = testNow(sheet, r);
  const to = at(r.to.length === 0 ? r.to : anchoredFirst(r.to));
  const shows = r.shows === undefined || r.shows.length === 0 ? {} : { shows: rowsText(r.shows) };
  return { note: "rule_extended", what: r.kind, from: at(r.from), to, ...(test === undefined ? {} : { test }), ...shows };
};
