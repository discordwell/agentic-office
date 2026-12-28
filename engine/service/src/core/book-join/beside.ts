// What stands in a sheet's own part beside its cells, taken from `theirs` as its elements are: its filter, merged cells,
// colour rules, lists of choices and links, each over the cells where they stand in the file made, its formulas led.
import type { Area, SheetKey } from "@agentic-office/types";
import type { PartPlan } from "../deck-write/parts.ts";
import { relationshipsOf } from "../opc/index.ts";
import type { HolderBook } from "../refs/index.ts";
import { descendantsNamed } from "../refs/parts/xml.ts";
import { areaOfText, areaText, attrAt, attrSplice, childNamed, childrenNamed, listSplices, localOf, removal, sqrefAreas, textOf, textSplice, tokensOf } from "../refs/sheet-xml.ts";
import { filterNames } from "../sheet-ops/filter-move.ts";
import { AFTER_MERGES } from "../sheet-ops/merges.ts";
import { PRINTING_ON, slot } from "../sheet-write/page-settings.ts";
import { cellPrefix } from "../sheet-write/rows.ts";
import type { SheetModel } from "../sml/index.ts";
import { X14, XM } from "../sml/rules.ts";
import { relId } from "../sml/xml.ts";
import { attribute, attributesOf, childElements, escapeAttribute, elementRange, namespaceOf, textContent, type XmlSplice, type XmlTokens } from "../xml/index.ts";
import { asksOf, calledNow, isOne, ledAreas, meets, union, type Ask, type KindOf, type Onto } from "./asks.ts";
import { filledFormula, ledFormula, united } from "./formulas.ts";
import { TABLES } from "./frames.ts";
import { grafted, sayingOf, settingsSaid } from "./graft.ts";
import type { Looks } from "./ink.ts";
import { isTableRead } from "./tables.ts";

type Name = "filter" | "merges" | "colours" | "lists" | "links";
interface Thing {
  readonly from?: "main" | "x14";
}
interface KindIn<T> extends KindOf<T> {
  readonly name: Name;
  /** The elements of a part that `all` has, in its order. */
  readonly elements: (t: XmlTokens) => readonly number[];
}
type Kind = KindIn<Thing>;

const inList = (t: XmlTokens, list: string, one: string): number[] => {
  const at = childNamed(t, t.root, list);
  return at === undefined ? [] : childrenNamed(t, at, one);
};
/** The elements of a list that Excel keeps apart in the part's extensions. */
function inExt(t: XmlTokens, list: string, one: string): number[] {
  return inList(t, "extLst", "ext").flatMap((ext) => childrenNamed(t, ext, list).filter((l) => namespaceOf(t, l) === X14).flatMap((l) => childrenNamed(t, l, one)));
}
const hasArea = (t: XmlTokens, el: number): boolean => areaOfText(attrAt(t, el, "ref")?.value ?? "") !== null;
const kind = <T>(k: KindIn<T>): Kind => k as unknown as Kind;

/** What a validation takes, without the words that Excel shows beside its cells. */
const takesAlike = (v: SheetModel["validations"][number]): string => JSON.stringify([v.type, v.operator ?? "between", v.formula1, v.formula2, v.at.map(areaText)]);
const isTables = (s: SheetModel, a: Area): boolean => s.tables.some((t) => isOne(t.range, a));
const KINDS: readonly Kind[] = [
  kind<Area>({ name: "filter", alone: true, changes: (t) => (t.filter === null ? [] : [t.filter]), all: (s) => (s.autoFilter === null || isTables(s, s.autoFilter) ? [] : [s.autoFilter]), areas: (a) => [a], elements: (t) => childrenNamed(t, t.root, "autoFilter").filter((el) => hasArea(t, el)) }),
  kind<Area>({ name: "merges", alone: true, changes: (t) => t.merges, all: (s) => s.merges, areas: (a) => [a], elements: (t) => inList(t, "mergeCells", "mergeCell").filter((el) => hasArea(t, el)) }),
  kind<SheetModel["conditional"][number]>({ name: "colours", alone: false, changes: (t) => t.colours, all: (s) => s.conditional, areas: (c) => c.at, elements: (t) => [...childrenNamed(t, t.root, "conditionalFormatting"), ...inExt(t, "conditionalFormattings", "conditionalFormatting")] }),
  kind<SheetModel["validations"][number]>({ name: "lists", alone: true, changes: (t) => t.lists, all: (s) => s.validations, areas: (v) => v.at, isBeside: (a, b) => takesAlike(a) === takesAlike(b), elements: (t) => [...inList(t, "dataValidations", "dataValidation"), ...inExt(t, "dataValidations", "dataValidation")] }),
  kind<SheetModel["hyperlinks"][number]>({ name: "links", alone: true, changes: (t) => t.links, all: (s) => s.hyperlinks, areas: (h) => [h.at], elements: (t) => inList(t, "hyperlinks", "hyperlink").filter((el) => hasArea(t, el) && (relId(t, el) !== undefined || attrAt(t, el, "location") !== null)) }),
];

/** Where the lists of CT_Worksheet go that a part has not (ECMA-376 Part 1, 18.3.1.99). */
const AFTER: Readonly<Record<Name, readonly string[]>> = {
  filter: ["sortState", "dataConsolidate", "customSheetViews", "mergeCells", ...AFTER_MERGES],
  merges: AFTER_MERGES,
  colours: ["dataValidations", "hyperlinks", ...PRINTING_ON],
  lists: ["hyperlinks", ...PRINTING_ON],
  links: PRINTING_ON,
};
const LISTS: Partial<Record<Name, { readonly name: string; readonly counted: boolean }>> = {
  merges: { name: "mergeCells", counted: true },
  lists: { name: "dataValidations", counted: true },
  links: { name: "hyperlinks", counted: false },
};
const EXT: Partial<Record<Name, { readonly uri: string; readonly list: string }>> = {
  colours: { uri: "{78C0D931-6437-407d-A8EE-F0AAD7539E65}", list: "conditionalFormattings" },
  lists: { uri: "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}", list: "dataValidations" },
};

/** What came of the asks of one sheet: those both sides changed, and those that find no room. */
export interface Outcome {
  readonly clashed: (item: string, its: string | null, over: readonly Area[]) => "now" | "theirs";
  readonly left: (item: string, why: "over_another" | "holds_values", over: readonly Area[]) => void;
}
/** What goes on the part after all else, and whether the sheet has its filter no more. */
export interface Brought {
  readonly last: readonly XmlSplice[];
  readonly isFilterGone: boolean;
}

interface Put {
  readonly kind: Kind;
  readonly item: string;
  readonly el: number;
  readonly areas: readonly Area[];
  readonly from: "main" | "x14";
  /** The element of the file made that it takes the place of. */
  readonly cut: readonly number[];
  /** Attributes that `now` gave it and `theirs` left as they were. */
  readonly kept: ReadonlyMap<string, string>;
}

/** Brings them on the parts of `plan`; `looks` takes the looks of the rules. What is given back goes on the part after all else. */
export function bringBeside(plan: PartPlan, book: HolderBook, { base, theirs, now }: { readonly base: HolderBook; readonly theirs: HolderBook; readonly now: HolderBook }, o: Onto, looks: Looks, outcome: Outcome): Brought {
  const made = book.model.sheets.find((s) => s.key === o.key);
  if (made?.part == null || o.sheet.part === null) return { last: [], isFilterGone: false };
  // The text of neither sheet is looked at for nothing: a long one takes seconds.
  if (KINDS.every((k) => asksOf(k, o).length === 0)) return { last: [], isFilterGone: false };
  const { part } = made;
  const last: XmlSplice[] = [];
  const [t, from] = [plan.tokens(made.part), tokensOf(theirs.doc, o.sheet.part)];
  const g = new Grafts(plan, theirs, o, looks, from, t, made);
  // A table that `theirs` made a list again goes with this write.
  const leaving = new Set(asksOf(TABLES, o).flatMap((a) => (a.put === null && a.its === null ? a.cut.map((c) => calledNow(o, c.name)) : [])));
  const tables = made.tables.filter((x) => !leaving.has(x.name) || isTableRead(book, x));
  const puts: Put[] = [];
  const cuts = new Map<Name, Set<number>>();
  const grown: XmlSplice[] = [];
  for (const k of KINDS) {
    const [all, els] = [k.all(made), k.elements(t)];
    const [its, itsEls] = [k.all(o.sheet), k.elements(from)];
    const asks = asksOf(k, o);
    // A list the reader and this one count otherwise is one it does not know its way in.
    if (asks.length === 0 || all.length !== els.length || its.length !== itsEls.length) continue;
    const gone = new Set<number>();
    cuts.set(k.name, gone);
    const standing = (x: Thing): number => placeOf(k, o, all, x, gone);
    for (const a of asks) {
      const areas = a.put === null ? [] : ledAreas(o.routes.theirs, o.sheet.key, k.areas(a.put));
      const at = a.cut.map(standing).filter((n) => n >= 0);
      const el = a.put === null ? undefined : itsEls[its.indexOf(a.put)];
      if (a.grew !== null) {
        // Its own change in `now` stands, with the lines that it has there.
        if (at[0] !== undefined && el !== undefined && areas.length > 0 && a.its === null) grown.push(...g.grown(els[at[0]] ?? 0, el, a.grew === "theirs" ? areas : spread(k.areas(all[at[0]] as Thing), areas), a.grew === "both"));
        continue;
      }
      if (a.put !== null && (el === undefined || areas.length === 0)) continue;
      const over = areas.length > 0 ? areas : at.flatMap((n) => k.areas(all[n] as Thing));
      if (a.its !== null) {
        if (a.put === null && a.cut.length === 0) continue;
        const same = el !== undefined && at[0] !== undefined && g.saying(k.name, el, areas) === g.standing(k.name, els[at[0]] ?? 0);
        if (same || outcome.clashed(a.item, a.its, over) === "now") continue;
      } else if (a.put === null && at.length === 0) continue;
      // Something of it that no word is for: another gap between two bars, a message beside a list.
      else if (a.old !== null && a.cut[0] !== undefined && k.name !== "lists" && isElsewise(k, o, a.old, a.cut[0], base, now) && outcome.clashed(a.item, null, over) === "now") continue;
      if (el === undefined) {
        for (const n of at) gone.add(n);
        continue;
      }
      // One whose cells are as they were has those that the lines of both sides gave it.
      const isSpread = a.cut.length === 1 && at[0] !== undefined && isStill(k, o, a);
      const wide = isSpread ? spread(areas, k.areas(all[at[0] ?? 0] as Thing)) : areas;
      // A table has the buttons of a filter over its cells already.
      if (k.name === "filter" && tables.some((x) => wide.every((c) => meets(x.range, c) && c.top >= x.range.top && c.bottom <= x.range.bottom && c.left >= x.range.left && c.right <= x.range.right))) continue;
      const others = k.alone ? all.flatMap((x, n) => (gone.has(n) || at.includes(n) || !k.areas(x).some((b) => wide.some((c) => meets(b, c))) ? [] : [n])) : [];
      const isSame = others.length === 1 && g.saying(k.name, el, wide) === g.standing(k.name, els[others[0] ?? 0] ?? 0);
      if (isSame) continue;
      if (others.length > 0 || ((k.name === "merges" || k.name === "filter") && tables.some((x) => wide.some((c) => meets(x.range, c)))) || puts.some((p) => p.kind === k && k.alone && p.areas.some((b) => wide.some((c) => meets(b, c))))) {
        outcome.left(a.item, "over_another", wide);
        continue;
      }
      // Merged, they would show the first alone.
      if (k.name === "merges" && wide.some((c) => isHiding(made, o.sheet, c, a.put as Area))) {
        outcome.left(a.item, "holds_values", wide);
        continue;
      }
      // The same rule is there already.
      if (!k.alone && at.length === 0 && els.some((e, n) => !gone.has(n) && g.saying(k.name, el, wide) === g.standing(k.name, e))) continue;
      for (const n of at) gone.add(n);
      const kept = k.name === "lists" && a.old !== null && a.cut[0] !== undefined ? ownSettings(k, o, a.old, a.cut[0], el, base, now, from) : new Map<string, string>();
      puts.push({ kind: k, item: a.item, el, areas: wide, from: a.put?.from ?? "main", cut: at.map((n) => els[n] ?? 0), kept });
    }
  }
  const splice = (x: XmlSplice): void => plan.splice(part, x);
  const order = priorities(t, from, KINDS[2]!.elements(t).filter((_, n) => cuts.get("colours")?.has(n) !== true), puts.filter((p) => p.kind.name === "colours"));
  for (const s of order.moved) splice(s);
  for (const s of grown) splice(s);
  for (const k of KINDS) {
    const [els, gone] = [k.elements(t), cuts.get(k.name) ?? new Set<number>()];
    const off = els.filter((_, n) => gone.has(n));
    const of = puts.filter((p) => p.kind === k);
    if (off.length + of.length === 0) continue;
    if (k.name === "links") g.unlink(off);
    const texts = (which: "main" | "x14"): string[] => of.filter((p) => p.from === which).map((p) => g.text(k.name, p.el, p.areas, order.of, p.kept));
    for (const s of listed(t, k.name, off, texts("main"))) splice(s);
    last.push(...extended(t, k.name, off, texts("x14")));
  }
  const to = puts.find((p) => p.kind.name === "filter")?.areas[0] ?? null;
  const isFilterGone = made.autoFilter !== null && to === null && (cuts.get("filter")?.size ?? 0) > 0;
  // Excel keeps the cells of a filter under a name of its own.
  if (to !== null || isFilterGone) for (const s of filterNames(plan.doc, book.model, new Map([[made, { from: made.autoFilter === null ? null : { ...made.autoFilter, sheet: made.key }, to: to === null ? null : { ...to, sheet: made.key } }]]))) plan.splice(book.model.part, s);
  return { last, isFilterGone };
}

/** The thing of the file made that one of `now` is: over the same cells, or the first over some of them. */
function placeOf(k: Kind, o: Onto, all: readonly Thing[], x: Thing, gone: ReadonlySet<number>): number {
  const own = o.meanwhile?.s.now;
  if (own === undefined) return -1;
  // None of them went or came yet where there are as many: a rule stays on its cells where the rows of these are sorted.
  const n = k.all(own).length === all.length ? k.all(own).indexOf(x) : -1;
  if (n >= 0 && !gone.has(n)) return n;
  const areas = ledAreas(o.routes.now, own.key, k.areas(x));
  const alike = (a: readonly Area[]): boolean => a.length === areas.length && a.every((b, n) => { const c = areas[n]; return c !== undefined && isOne(b, c); });
  const free = all.flatMap((y, n) => (gone.has(n) || (y.from ?? "main") !== (x.from ?? "main") ? [] : [n]));
  const same = free.filter((n) => alike(k.areas(all[n] as Thing)));
  // Among several over the same cells, the one with the same place among them.
  const rank = k.all(own).filter((y) => (y.from ?? "main") === (x.from ?? "main") && alike(ledAreas(o.routes.now, own.key, k.areas(y)))).indexOf(x);
  return same[Math.max(0, Math.min(rank, same.length - 1))] ?? free.find((n) => k.areas(all[n] as Thing).some((a) => areas.some((b) => meets(a, b)))) ?? -1;
}

/** The element that a thing of a version's sheet is, with the tokens it is in. */
function elementOf(k: Kind, book: HolderBook, key: SheetKey, x: Thing): { readonly t: XmlTokens; readonly el: number } | null {
  const s = book.model.sheets.find((y) => y.key === key);
  if (s?.part == null) return null;
  const t = tokensOf(book.doc, s.part);
  const [all, els] = [k.all(s), k.elements(t)];
  const el = all.length === els.length ? els[all.indexOf(x)] : undefined;
  return el === undefined ? null : { t, el };
}
/** Whether `now` changed something of a thing that its cells, its test and its look do not say. */
function isElsewise(k: Kind, o: Onto, old: Thing, its: Thing, base: HolderBook, now: HolderBook): boolean {
  const m = o.meanwhile;
  // A program that writes the file anew spells each its own way.
  if (m === null || JSON.stringify(base.model.savedBy) !== JSON.stringify(now.model.savedBy)) return false;
  const [a, b] = [elementOf(k, base, m.s.old.key, old), elementOf(k, now, m.s.now.key, its)];
  return a !== null && b !== null && settingsSaid(a.t, a.el) !== settingsSaid(b.t, b.el);
}
/** The attributes of a list of choices that `now` changed or put in and `theirs` did not touch: its messages. */
function ownSettings(k: Kind, o: Onto, old: Thing, its: Thing, el: number, base: HolderBook, now: HolderBook, from: XmlTokens): Map<string, string> {
  const m = o.meanwhile;
  const [a, b] = m === null ? [null, null] : [elementOf(k, base, m.s.old.key, old), elementOf(k, now, m.s.now.key, its)];
  const out = new Map<string, string>();
  if (a === null || b === null) return out;
  for (const { name } of attributesOf(b.t, b.el)) {
    const [was, is, theirs] = [attrAt(a.t, a.el, name)?.value, attrAt(b.t, b.el, name)?.value, attrAt(from, el, name)?.value];
    if (is !== undefined && is !== was && theirs === was && !/^(?:sqref|ref|xmlns.*|\w+:.*)$/u.test(name)) out.set(name, is);
  }
  return out;
}
const isHeld = (s: SheetModel, row: number, col: number): boolean => { const c = s.cells.get(row, col); return c !== undefined && (c.input.kind !== "empty" || c.cached !== null); };
/** Whether merging the cells `a` of a sheet would hide something in them that the merged ones of `theirs` do not hide there. */
function isHiding(s: SheetModel, theirs: SheetModel, a: Area, its: Area): boolean {
  for (let r = a.top; r <= a.bottom; r++)
    for (const c of s.cells.row(r)) if (c.at.col >= a.left && c.at.col <= a.right && (r !== a.top || c.at.col !== a.left) && isHeld(s, r, c.at.col) && !isHeld(theirs, its.top + r - a.top, its.left + c.at.col - a.left)) return true;
  return false;
}

/** Whether `theirs` left the cells of the thing as they were in base, but for lines. */
function isStill(k: Kind, o: Onto, a: Ask<Thing>): boolean {
  const c = k.changes(o.did).find((x) => x.now === a.put);
  const map = o.meanwhile?.s;
  if (c?.old == null || a.put === null || map === undefined) return false;
  const [x, y] = [k.areas(c.old), k.areas(a.put)];
  return x.length === y.length && x.every((b, n) => { const d = y[n]; return d !== undefined && b.left === d.left && b.right === d.right && b.top === d.top; });
}
const spread = (a: readonly Area[], b: readonly Area[]): readonly Area[] => (a.length === b.length ? a.map((x, n) => { const y = b[n]; return y === undefined || !meets(x, y) ? x : union(x, y); }) : a);

/** A list of the part with elements taken out and put in. */
function listed(t: XmlTokens, name: Name, off: readonly number[], texts: readonly string[]): XmlSplice[] {
  const main = off.filter((el) => namespaceOf(t, el) !== X14);
  if (main.length + texts.length === 0) return [];
  const list = LISTS[name];
  const whole = texts.join("");
  if (list === undefined) {
    const at = slot(t, t.root, AFTER[name]);
    return [...main.map((el) => removal(t, el)), ...(whole === "" ? [] : [{ from: at, to: at, text: whole }])];
  }
  const holder = childNamed(t, t.root, list.name);
  const had = holder === undefined ? 0 : childElements(t, holder).length;
  const count = had - main.length + texts.length;
  if (holder !== undefined && count === 0) return [removal(t, holder)];
  const counted = list.counted ? count : null;
  if (whole === "") return [...(counted === null || holder === undefined ? [] : [attrSplice(t, holder, "count", String(counted))]), ...main.map((el) => removal(t, el))];
  return [...main.map((el) => removal(t, el)), ...listSplices(t, list.name, whole, AFTER[name], counted)];
}

/** The same for the lists that Excel keeps in the part's extensions. */
function extended(t: XmlTokens, name: Name, off: readonly number[], texts: readonly string[]): XmlSplice[] {
  const ext = EXT[name];
  const own = off.filter((el) => namespaceOf(t, el) === X14);
  if (ext === undefined || own.length + texts.length === 0) return [];
  const holders = inList(t, "extLst", "ext");
  const block = holders.find((el) => attribute(t, el, "uri")?.toUpperCase() === ext.uri.toUpperCase());
  const list = block === undefined ? undefined : childElements(t, block)[0];
  const whole = texts.join("");
  if (block === undefined || list === undefined) {
    if (whole === "") return [];
    const p = cellPrefix(t);
    return listSplices(t, "extLst", `<${p}ext uri="${ext.uri}" xmlns:x14="${X14}"><x14:${ext.list} xmlns:xm="${XM}">${whole}</x14:${ext.list}></${p}ext>`, []);
  }
  const left = childElements(t, list).length - own.length + texts.length;
  if (left === 0) return [holders.length === 1 ? removal(t, t.parent[block] ?? block) : removal(t, block)];
  const end = t.start[t.pair[list] ?? list] ?? 0;
  return [...(attrAt(t, list, "count") === null ? [] : [attrSplice(t, list, "count", String(left))]), ...own.map((el) => removal(t, el)), ...(whole === "" ? [] : [{ from: end, to: end, text: whole }])];
}

const rulesIn = (t: XmlTokens, els: readonly number[]): number[] => els.flatMap((el) => childrenNamed(t, el, "cfRule"));
const priorityOf = (t: XmlTokens, rule: number): number => Number(attrAt(t, rule, "priority")?.value ?? Number.MAX_SAFE_INTEGER);

/** Which rule goes before which: each that is put in stands where it does in `theirs`, those there already as they do. */
function priorities(t: XmlTokens, from: XmlTokens, stay: readonly number[], puts: readonly Put[]): { readonly of: ReadonlyMap<number, number>; readonly moved: readonly XmlSplice[] } {
  const of = new Map<number, number>();
  if (puts.length === 0) return { of, moved: [] };
  const sorted = (x: XmlTokens, rules: readonly number[]): number[] => [...rules].sort((a, b) => priorityOf(x, a) - priorityOf(x, b));
  const theirs = sorted(from, rulesIn(from, KINDS[2]!.elements(from)));
  const order: { readonly el: number; readonly isNew: boolean }[] = sorted(t, rulesIn(t, stay)).map((el) => ({ el, isNew: false }));
  const mine = new Set(rulesIn(from, puts.map((p) => p.el)));
  for (const [rank, el] of theirs.entries()) if (mine.has(el)) order.splice(Math.min(rank, order.length), 0, { el, isNew: true });
  // A part that already has them one after the other keeps every number it can.
  const moved: XmlSplice[] = [];
  let last = 0;
  for (const { el, isNew } of order) {
    const own = isNew ? 0 : priorityOf(t, el);
    const next = !isNew && own > last ? own : last + 1;
    last = next;
    if (isNew) of.set(el, next);
    else if (next !== own && attrAt(t, el, "priority") !== null) moved.push(attrSplice(t, el, "priority", String(next)));
  }
  return { of, moved };
}

/** Elements of `theirs` written for the part of the file made. */
class Grafts {
  readonly #plan: PartPlan;
  readonly #theirs: HolderBook;
  readonly #o: Onto;
  readonly #looks: Looks;
  readonly #from: XmlTokens;
  readonly #t: XmlTokens;
  readonly #made: SheetModel;

  constructor(plan: PartPlan, theirs: HolderBook, o: Onto, looks: Looks, from: XmlTokens, t: XmlTokens, made: SheetModel) {
    [this.#plan, this.#theirs, this.#o, this.#looks, this.#from, this.#t, this.#made] = [plan, theirs, o, looks, from, t, made];
  }

  text(name: Name, el: number, areas: readonly Area[], order: ReadonlyMap<number, number> | null, kept: ReadonlyMap<string, string> = new Map()): string {
    const [t, o] = [this.#from, this.#o];
    const { theirs } = o.routes;
    const sheet = o.sheet.key;
    const cells = areas.map(areaText).join(" ");
    const [anchor] = sqrefAreas(attrAt(t, el, "sqref")?.value ?? attrAt(t, el, "ref")?.value ?? sqrefText(t, el)) ?? [];
    // A rule's formula is written for its first cell, and reads as far from any other of its cells.
    const led = (f: string): string => (anchor === undefined || areas[0] === undefined ? null : filledFormula(f, sheet, anchor.top, areas[0].top, theirs)) ?? f;
    const x14 = namespaceOf(t, el) === X14;
    const more = [...kept].filter(([attr]) => attrAt(t, el, attr) === null).map(([attr, value]) => ` ${attr}="${escapeAttribute(value, '"')}"`).join("");
    const text = grafted(t, el, {
      prefix: cellPrefix(this.#t),
      attr: (e, attr, value) => {
        if (e === el && kept.has(attr)) return kept.get(attr) ?? value;
        if (attr === "sqref") return cells;
        if (attr === "ref") return e === el ? cells : (ledAreas(theirs, sheet, sqrefAreas(value) ?? []).map(areaText).join(" ") || value);
        if (attr === "dxfId" && !x14) return String(this.#looks.rule(Number(value)) ?? "") || null;
        if (attr === "priority" && localOf(t, e) === "cfRule") return String(order?.get(e) ?? value);
        if (attr === "val" && localOf(t, e) === "cfvo") return led(value);
        if (attr === "location") return ledFormula(value, sheet, theirs)?.text ?? value;
        if (attr.endsWith(":id") && name === "links") return this.#link(value, order !== null);
        return value;
      },
      text: (e, text) => {
        const local = localOf(t, e);
        if (local === "sqref") return cells;
        return local === "f" || /^formula\d?$/u.test(local) ? led(text) : text;
      },
    });
    return more === "" ? text : text.replace(/^<[^\s/>]+/u, (tag) => tag + more);
  }

  /** What the element says there, to hold against one that stands. */
  saying(name: Name, el: number, areas: readonly Area[]): string {
    return sayingOf(this.text(name, el, areas, null));
  }
  standing(name: Name, el: number): string {
    const { from, to } = elementRange(this.#t, el);
    const text = grafted(this.#t, el, { prefix: cellPrefix(this.#t), attr: (_, attr, value) => (attr.endsWith(":id") && name === "links" ? (this.#rel(this.#made, value) ?? value) : value) });
    return to > from ? sayingOf(text) : "";
  }

  /** An element that stands over the cells it has now, its formulas over what those of `theirs` read, or of `both` sides. */
  grown(el: number, its: number, areas: readonly Area[], both: boolean): XmlSplice[] {
    const [t, out] = [this.#t, [] as XmlSplice[]];
    const cells = areas.map(areaText).join(" ");
    const name = attrAt(t, el, "sqref") !== null ? "sqref" : attrAt(t, el, "ref") !== null ? "ref" : null;
    const own = childrenNamed(t, el, "sqref")[0];
    const body = own === undefined ? null : textOf(t, own);
    if (name !== null && attrAt(t, el, name)?.value !== cells) out.push(attrSplice(t, el, name, cells));
    else if (name === null && body !== null && body.text !== cells) out.push(textSplice(body, cells));
    const formulas = (x: XmlTokens, at: number): number[] => ["formula", "formula1", "formula2", "f"].flatMap((n) => descendantsNamed(x, n, at)).filter((f) => childElements(x, f).length === 0);
    const [mine, others] = [formulas(t, el), formulas(this.#from, its)];
    if (mine.length === others.length)
      for (const [k, f] of mine.entries()) {
        const had = textOf(t, f);
        const [led, still] = [ledFormula(textContent(this.#from, others[k] ?? 0), this.#o.sheet.key, this.#o.routes.theirs), had === null ? null : ledFormula(had.text, this.#made.key, this.#o.routes.made)];
        const anchor = areas[0]?.top ?? 1;
        const text = led === null || still === null ? null : both ? united(still, led) : filledFormula(textContent(this.#from, others[k] ?? 0), this.#o.sheet.key, this.#anchorOf(its) ?? anchor, anchor, this.#o.routes.theirs);
        if (had !== null && text !== null && text !== had.text) out.push(textSplice(had, text));
      }
    return out;
  }

  /** The first row of a rule of `theirs`, for which its formulas are written. */
  #anchorOf(el: number): number | undefined {
    const t = this.#from;
    return (sqrefAreas(attrAt(t, el, "sqref")?.value ?? attrAt(t, el, "ref")?.value ?? sqrefText(t, el)) ?? [])[0]?.top;
  }

  #rel(sheet: SheetModel, id: string): string | undefined {
    const doc = sheet === this.#made ? this.#plan.doc : this.#theirs.doc;
    return relationshipsOf(doc, sheet.part).find((r) => r.id === id)?.target;
  }

  /** The address of a link, as a relationship of the part it goes into; `isPut` false: only the address itself. */
  #link(id: string, isPut: boolean): string | null {
    const url = this.#rel(this.#o.sheet, id);
    if (url === undefined || this.#made.part === null) return null;
    const type = relationshipsOf(this.#theirs.doc, this.#o.sheet.part).find((r) => r.id === id)?.type;
    return isPut && type !== undefined ? this.#plan.relate(this.#made.part, type, { url }) : url;
  }

  /** The relationships of links that go, where no link that stays has them. */
  unlink(gone: readonly number[]): void {
    const { part } = this.#made;
    const stays = new Set(inList(this.#t, "hyperlinks", "hyperlink").filter((el) => !gone.includes(el)).map((el) => relId(this.#t, el)));
    for (const id of new Set(gone.map((el) => relId(this.#t, el)))) if (id !== undefined && part !== null && !stays.has(id)) this.#plan.unrelate(part, id);
  }
}

/** The cells of a rule kept in the extensions, which has them as an element's text. */
function sqrefText(t: XmlTokens, el: number): string {
  const own = childrenNamed(t, el, "sqref")[0];
  return own === undefined ? "" : textContent(t, own);
}
