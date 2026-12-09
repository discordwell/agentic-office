// The conditional formats and validations a fill carries: Excel's fill copies its source cell's formats, so each rule
// over the cell a fill copies (`like`), or over the cells just above a column the fill continues, grows to cover the
// filled cells, so a highlight does not stop at the row its rule ended on while the fill runs on. Rules in an extLst
// (x14) are left as they are.
import type { OpenDocument, SheetReceiptNote } from "@agentic-office/contracts";
import { formatA1, type CellAt, type RangeAt, type SheetKey } from "@agentic-office/types";
import type { PartEdit } from "../opc/index.ts";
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
import { filterNames, filterSplices, type FilterMove } from "./filter-move.ts";
import {
  elementRange,
  escapeText,
  spliceXml,
  type XmlSplice,
  type XmlTokens,
} from "../xml/index.ts";

export interface RuleGrowth {
  readonly sheet: SheetKey;
  /** "filter": the sheet's filter buttons, moved by a format op (filter-move.ts); a fill never moves them. */
  readonly kind: "conditional" | "validation" | "filter";
  /** The rule's areas as the file holds them, and as the fill leaves them. */
  readonly from: readonly RangeAt[];
  readonly to: readonly RangeAt[];
  /** A drop-down list's new formula1 (rule-list.ts); undefined keeps its choices. */
  readonly list?: string;
}

const covers = (a: RangeAt, at: CellAt): boolean =>
  at.row >= a.top && at.row <= a.bottom && at.col >= a.left && at.col <= a.right;

/** The areas with the filled range joined: an area it continues down or right takes it, else it is one more. */
function joined(areas: readonly RangeAt[], r: RangeAt): RangeAt[] {
  const below = areas.findIndex(
    (a) => a.left === r.left && a.right === r.right && a.bottom + 1 === r.top,
  );
  const beside = areas.findIndex(
    (a) => a.top === r.top && a.bottom === r.bottom && a.right + 1 === r.left,
  );
  const k = below >= 0 ? below : beside;
  const at = areas[k];
  if (at === undefined) return [...areas, r];
  const grown = below >= 0 ? { ...at, bottom: r.bottom } : { ...at, right: r.right };
  return areas.map((a, i) => (i === k ? grown : a));
}

/** Whether the rule follows the fill: it covers the copied cell, or it ends just above or left of the filled range. */
function follows(areas: readonly RangeAt[], r: RangeAt, like: CellAt | null): boolean {
  if (
    areas.some(
      (a) => r.top >= a.top && r.bottom <= a.bottom && r.left >= a.left && r.right <= a.right,
    )
  )
    return false;
  if (like !== null && areas.some((a) => covers(a, like))) return true;
  return joined(areas, r).length === areas.length;
}

/** Each rule of the sheet a fill of `range` carries, grown; `held` is what earlier fills of the call grew. */
export function rulesFollowing(
  sheet: SheetModel,
  range: RangeAt,
  like: CellAt | null,
  held: readonly RuleGrowth[],
): RuleGrowth[] {
  const rules = [
    ...sheet.conditional
      .filter((c) => c.from === "main")
      .map((c) => ({ kind: "conditional" as const, at: c.at })),
    ...sheet.validations
      .filter((v) => v.from === "main")
      .map((v) => ({ kind: "validation" as const, at: v.at })),
  ];
  const out: RuleGrowth[] = [];
  for (const rule of rules) {
    const was = held.find((g) => g.kind === rule.kind && g.from === rule.at);
    const now = was?.to ?? rule.at;
    if (!follows(now, range, like)) continue;
    out.push({ sheet: sheet.key, kind: rule.kind, from: rule.at, to: joined(now, range) });
  }
  return out;
}

const sqrefText = (areas: readonly RangeAt[]): string =>
  areas.map((a) => formatA1(a, null)).join(" ");

const sameAreas = (text: string, areas: readonly RangeAt[]): boolean => {
  const read = sqrefAreas(text);
  return (
    read !== null &&
    read.length === areas.length &&
    read.every((a, i) => {
      const b = areas[i];
      return (
        b !== undefined &&
        a.top === b.top &&
        a.left === b.left &&
        a.bottom === b.bottom &&
        a.right === b.right
      );
    })
  );
};

const isRemoval = (r: RuleGrowth, kind: RuleGrowth["kind"]): boolean =>
  r.kind === kind && r.to.length === 0;

/** The rule's element with its new areas and its list's new formula1, each only where it changed. */
function ruleSplices(t: XmlTokens, el: number, r: RuleGrowth): XmlSplice[] {
  const out: XmlSplice[] = [];
  if (!sameAreas(attrAt(t, el, "sqref")?.value ?? "", r.to))
    out.push(attrSplice(t, el, "sqref", sqrefText(r.to)));
  const f = r.list === undefined ? undefined : childNamed(t, el, "formula1");
  if (r.list === undefined || f === undefined) return out;
  const held = textOf(t, f);
  // An empty <formula1/> has no text to replace: the element is written whole.
  const whole = elementRange(t, f);
  const text = `<formula1>${escapeText(r.list)}</formula1>`;
  out.push(held === null ? { from: whole.from, to: whole.to, text } : textSplice(held, r.list));
  return out;
}

/**
 * Each sheet's part with every grown or moved rule's sqref written, on the element whose sqref reads its old areas,
 * a changed list's formula1 written, and each rule moved to no area removed; the filter buttons moved, with the
 * workbook part's name for them.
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
    const found = mine.flatMap((r) => {
      if (r.kind === "filter") return [];
      const el = els[r.kind].find((e) => sameAreas(attrAt(t, e, "sqref")?.value ?? "", r.from));
      return el === undefined ? [] : [{ r, el }];
    });
    const lists = els.validation.length - found.filter((f) => isRemoval(f.r, "validation")).length;
    const splices: XmlSplice[] = [];
    const moved = mine.find((r) => r.kind === "filter");
    const [from, to] = [moved?.from[0], moved?.to[0]];
    if (from !== undefined && to !== undefined) {
      filters.set(sheet, { from, to });
      splices.push(...filterSplices(t, { from, to }));
    }
    for (const { r, el } of found)
      if (r.to.length > 0) splices.push(...ruleSplices(t, el, r));
      else if (r.kind === "conditional" || lists > 0) splices.push(removal(t, el));
    // The last list removed takes its <dataValidations> with it; else its count says how many are left.
    if (list !== undefined && lists !== els.validation.length)
      splices.push(lists === 0 ? removal(t, list) : attrSplice(t, list, "count", String(lists)));
    if (splices.length > 0) out.push({ part: sheet.part, text: spliceXml(t.source, splices) });
  }
  const names = filterNames(doc, model, filters);
  return names === null ? out : [...out, names];
}

/** The receipt's note of a rule a fill grew or a format moved; `to` is "" for one removed. */
export const grownNote = (model: WorkbookModel, r: RuleGrowth): SheetReceiptNote => {
  const name = model.sheets.find((s) => s.key === r.sheet)?.name ?? null;
  const at = (areas: readonly RangeAt[]): string => areas.map((a) => formatA1(a, name)).join(" ");
  return { note: "rule_extended", what: r.kind, from: at(r.from), to: at(r.to) };
};
