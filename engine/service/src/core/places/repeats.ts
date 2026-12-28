// What a list repeats: the table rows, or outside a table the paragraphs, that hold places named as its columns are, or
// the item of a repeating section of its name (w15:repeatingSection). A template that has the row ready several times
// has it once: the list says how many there are.
import { wAt } from "../revisions/write/xml.ts";
import { child, children, wVal, type Named } from "../wml/index.ts";
import { elementRange, textContent, TOKEN, type XmlSplice } from "../xml/index.ts";
import { endsLeft } from "./lines-gone.ts";
import { folded } from "./marks.ts";
import type { Place } from "./places.ts";
import { cellsOf } from "./sums.ts";

/** A list among the values. */
export interface ListAsked {
  readonly key: number;
  readonly name: string;
  /** Its columns by their folded names, and those of them that no plain value has, which tell its rows from others. */
  readonly columns: ReadonlySet<string>;
  readonly telling: ReadonlySet<string>;
}

/** The elements that stand once for each of a list's rows. */
export interface Unit {
  readonly list: ListAsked;
  readonly first: number;
  readonly last: number;
  /** Where they begin, and the end of all that goes for them: that of the last of the rows made ready. */
  readonly from: number;
  readonly to: number;
  readonly places: readonly Place[];
}

/** The column of `list` that a place names, "Boats.Fee" said in full; "Fee" where `among` has it. */
function columnIn(p: Place, list: ListAsked, among: ReadonlySet<string>): { readonly column: string; readonly full: boolean } | null {
  const own = `${folded(list.name)}.`;
  for (const name of p.names.map(folded)) {
    if (name.startsWith(own) && name.length > own.length) return { column: name.slice(own.length), full: true };
    if (among.has(name)) return { column: name, full: false };
  }
  return null;
}
export const columnOf = (p: Place, list: ListAsked): string | null => columnIn(p, list, list.columns)?.column ?? null;

const NOTHING = new Set(["w:proofErr", "w:bookmarkStart", "w:bookmarkEnd"]);

/** The element next to `el` under the same parent, past what shows nothing; -1 for none. */
function nextOf(n: Named, el: number): number {
  const kin = children(n, n.t.parent[el] ?? -1);
  return kin.slice(kin.indexOf(el) + 1).find((c) => !NOTHING.has(n.name[c] ?? "")) ?? -1;
}

const inside = (n: Named, p: Place, from: number, to: number): boolean => (n.t.start[p.at] ?? 0) >= from && (n.t.start[p.at] ?? 0) < to;
const isNamed = (p: Place, list: ListAsked): boolean => p.k === "control" && p.names.some((x) => folded(x) === folded(list.name));

/**
 * The list that an element's places are of: one whose name they say, or that a control round them has, else the one with
 * the most of them among its columns, and of two alike the one that has no rows yet.
 */
function listOf(n: Named, el: number, own: readonly Place[], places: readonly Place[], lists: readonly ListAsked[], served: ReadonlySet<ListAsked>): ListAsked | null {
  const start = n.t.start[el] ?? 0;
  const scored = lists.flatMap((list) => {
    const hits = own.flatMap((p) => columnIn(p, list, list.telling) ?? []);
    if (hits.length === 0) return [];
    const round = places.some((p) => isNamed(p, list) && (n.t.start[p.at] ?? 0) < start && elementRange(n.t, p.at).to > start);
    return [{ list, score: (hits.some((h) => h.full) ? 1e6 : 0) + (round ? 1e3 : 0) + new Set(hits.map((h) => h.column)).size + (served.has(list) ? 0 : 0.5) }];
  });
  return scored.toSorted((a, b) => b.score - a.score)[0]?.list ?? null;
}

interface Held {
  readonly el: number;
  readonly list: ListAsked;
}

/** Elements that hold a list's places, one after another, cut into what one row of the list fills: only copies of the first are rows made ready. */
function unitsOf(n: Named, held: readonly Held[], places: readonly Place[]): Unit[] {
  const out: Unit[] = [];
  let run: Held[][] = [];
  const close = (): void => {
    const [template] = run;
    const end = run.at(-1)?.at(-1);
    const [first, last] = [template?.[0], template?.at(-1)];
    if (first !== undefined && last !== undefined && end !== undefined) out.push(unit(n, first.list, first.el, last.el, elementRange(n.t, end.el).to, places));
    run = [];
  };
  for (const h of held) {
    const before = run.at(-1)?.at(-1);
    if (before !== undefined && (before.list !== h.list || nextOf(n, before.el) !== h.el)) close();
    const record = run.at(-1);
    const first = record?.[0];
    if (record === undefined || first === undefined || textContent(n.t, first.el) === textContent(n.t, h.el)) run.push([h]);
    else record.push(h);
  }
  close();
  return out;
}

function unit(n: Named, list: ListAsked, first: number, last: number, to: number, places: readonly Place[]): Unit {
  const { from } = elementRange(n.t, first);
  const end = elementRange(n.t, last).to;
  return { list, first, last, from, to, places: places.filter((p) => inside(n, p, from, end)) };
}

/** What the lists repeat in a part, none in another: in a row that repeats, a table of its own stands as it is. */
export function repeatsIn(n: Named, places: readonly Place[], lists: readonly ListAsked[]): Unit[] {
  const units: Unit[] = [];
  const served = new Set<ListAsked>();
  const add = (all: readonly Unit[]): void => {
    for (const u of all) {
      if (units.some((o) => u.from < o.to && o.from < u.to)) continue;
      units.push(u);
      served.add(u.list);
    }
  };
  const blocks = (c: number): boolean => ["w:tr", "w:p", "w:tbl", "w:sdt"].includes(n.name[c] ?? "");
  for (const p of places) {
    // A list of no rows names no columns: a control of its name says what goes with it.
    const list = p.k === "control" && (p.section || lists.some((l) => l.columns.size === 0 && isNamed(p, l) && children(n, p.props.content).every(blocks))) ? lists.find((l) => isNamed(p, l)) : undefined;
    const items = p.k === "control" && list !== undefined ? children(n, p.props.content) : [];
    const [first, last] = [items[0], items.at(-1)];
    if (list !== undefined && first !== undefined && last !== undefined) add([unit(n, list, first, first, elementRange(n.t, last).to, places)]);
  }
  const free = (p: Place): boolean => !units.some((u) => inside(n, p, u.from, u.to)) && !(p.k === "control" && p.section);
  const held = (of: (p: Place) => number): Held[] =>
    [...Map.groupBy(places.filter((p) => free(p) && of(p) >= 0), of)]
      .toSorted(([a], [b]) => a - b)
      .flatMap(([el, own]) => {
        const list = listOf(n, el, own, places, lists, served);
        if (list !== null) served.add(list);
        return list === null ? [] : [{ el, list }];
      });
  add(unitsOf(n, held((p) => p.row), places));
  // Where a list has its rows in a table, a line of the text with fewer of its names is about something else: "Dear [Name],".
  const names = (u: Unit): number => new Set(u.places.flatMap((p) => columnOf(p, u.list) ?? [])).size;
  const most = new Map<ListAsked, number>();
  for (const u of units) most.set(u.list, Math.max(most.get(u.list) ?? 0, names(u)));
  const isFull = (u: Unit): boolean => u.places.some((p) => columnIn(p, u.list, u.list.columns)?.full === true);
  add(unitsOf(n, held((p) => (p.row >= 0 ? -1 : p.para)), places).filter((u) => names(u) >= (most.get(u.list) ?? 0) || isFull(u)));
  return units;
}

/**
 * What goes with a list of no rows: the table that is left without a row, and the words alone of a paragraph that its
 * cell, its box or its section needs, or that parts two tables. `isListed`: whether an element is another list's.
 */
export function emptied(n: Named, u: Unit, isListed: (el: number) => boolean): XmlSplice[] {
  if (n.name[u.first] === "w:p") return [withoutParagraphs(n, u)];
  // A control round the row alone goes with it.
  let [el, { from, to }] = [u.first, { from: u.from, to: u.to }];
  for (let up = n.t.parent[el] ?? -1; n.name[up] === "w:sdtContent"; up = n.t.parent[el] ?? -1) {
    if (children(n, up).some((c) => (n.t.start[c] ?? 0) < from || (n.t.start[c] ?? 0) >= to)) break;
    el = n.t.parent[up] ?? -1;
    ({ from, to } = elementRange(n.t, el));
  }
  const table = n.t.parent[el] ?? -1;
  if (n.name[table] !== "w:tbl") {
    const alone = !["w:body", "w:sdtContent"].includes(n.name[table] ?? "") && !children(n, table).some((c) => n.name[c] === "w:p");
    return [{ from, to, text: `${alone && n.name[el] !== "w:tr" ? `<${wAt(n.t, el).el("p")}/>` : ""}${endsLeft(n, from, to)}` }];
  }
  const others = children(n, table).some((c) => ["w:tr", "w:sdt"].includes(n.name[c] ?? "") && ((n.t.start[c] ?? 0) < from || (n.t.start[c] ?? 0) >= to));
  const whole = elementRange(n.t, table);
  if (!others) return [{ ...whole, text: endsLeft(n, whole.from, whole.to) }];
  return [{ from, to, text: endsLeft(n, from, to) }, ...mergedOn(n, table, from, to, isListed)];
}

/** The cells that a row which goes holds for those under it, merged into one, put into the first row that stays. */
function mergedOn(n: Named, table: number, from: number, to: number, isListed: (el: number) => boolean): XmlSplice[] {
  const start = (el: number): number => n.t.start[el] ?? 0;
  const rows = children(n, table).filter((c) => n.name[c] === "w:tr");
  const next = rows.find((r) => start(r) >= to);
  if (next === undefined || isListed(next)) return [];
  const merge = (cell: number): string | null => ((el) => (el < 0 ? null : (wVal(n, el) ?? "continue")))(child(n, child(n, cell, "w:tcPr"), "w:vMerge"));
  const below = cellsOf(n, next);
  return rows
    .filter((r) => start(r) >= from && start(r) < to)
    .flatMap((r) => cellsOf(n, r))
    .flatMap((c): XmlSplice[] => {
      const under = merge(c.el) === "restart" ? below.find((b) => b.at === c.at && merge(b.el) === "continue") : undefined;
      const own = elementRange(n.t, c.el);
      return under === undefined ? [] : [{ ...elementRange(n.t, under.el), text: n.t.source.slice(own.from, own.to) }];
    });
}

function withoutParagraphs(n: Named, u: Unit): XmlSplice {
  const kin = children(n, n.t.parent[u.first] ?? -1);
  const own = kin.filter((c) => (n.t.start[c] ?? 0) >= u.from && (n.t.start[c] ?? 0) < u.to && n.name[c] === "w:p");
  const others = kin.some((c) => n.name[c] === "w:p" && !own.includes(c));
  // Two tables with nothing between them are one, and a cell that ends in a table is no cell.
  const [before, after] = [kin.findLast((c) => (n.t.start[c] ?? 0) < u.from && !NOTHING.has(n.name[c] ?? "")), kin.find((c) => (n.t.start[c] ?? 0) >= u.to && !NOTHING.has(n.name[c] ?? ""))];
  const parts = n.name[before ?? -1] === "w:tbl" && n.name[after ?? -1] !== "w:p";
  const ends = own.find((c) => child(n, child(n, c, "w:pPr"), "w:sectPr") >= 0);
  const stays = ends ?? (others && !parts ? undefined : own[0]);
  if (stays === undefined) return { from: u.from, to: u.to, text: endsLeft(n, u.from, u.to) };
  const { from, to } = elementRange(n.t, stays);
  if (n.t.kind[stays] === TOKEN.empty) return { from: u.from, to: u.to, text: n.t.source.slice(from, to) };
  const pPr = child(n, stays, "w:pPr");
  const head = n.t.source.slice(from, pPr < 0 ? n.t.start[stays + 1] : elementRange(n.t, pPr).to);
  return { from: u.from, to: u.to, text: `${head}${n.t.source.slice(n.t.start[n.t.pair[stays] ?? stays], to)}` };
}

const ONCE = /<(?:[\w.-]+:)?(?:bookmarkStart|bookmarkEnd|commentRangeStart|commentRangeEnd|commentReference|footnoteReference|endnoteReference)\b[^>]*\/>| w14:(?:paraId|textId)="[^"]*"/gu;
const ID = /<(?:[\w.-]+:)?id [\w.-]+:val="(-?\d+)"\s*\/>/gu;
/** What ties a control to data: the copies of a row would all show the first one's. */
const BOUND = /<([\w.-]+:)?dataBinding\b[^>]*?(?:\/>|>[^<]*<\/\1dataBinding>)/gu;
const SECTION = /<([\w.-]+:)?sectPr\b[\s\S]*?<\/\1sectPr>/gu;

/** The markup of a unit as one of its copies; `isOwn`: whether an id was given to this very copy. Without the ids, bookmarks and marks of notes that a file has once, but in the first, and without the end of a section, but in the last. */
export const asCopy = (xml: string, first: boolean, last: boolean, isOwn: (id: number) => boolean): string => {
  const unbound = xml.replace(BOUND, "");
  const once = first ? unbound : unbound.replace(ONCE, "").replace(ID, (whole, id: string) => (isOwn(Number(id)) ? whole : ""));
  return last ? once : once.replace(SECTION, "");
};
