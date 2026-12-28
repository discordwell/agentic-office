// What a list repeats: the table rows, or outside a table the paragraphs, that hold places named as its columns are, or
// the item of a repeating section of its name (w15:repeatingSection). A template that has the row ready several times
// has it once: the list says how many there are.
import { child, children, type Named } from "../wml/index.ts";
import { elementRange, TOKEN, type XmlSplice } from "../xml/index.ts";
import { folded } from "./marks.ts";
import type { Place } from "./places.ts";

/** A list among the values: its columns by their folded names, those that are no value of their own. */
export interface ListAsked {
  readonly key: number;
  readonly name: string;
  readonly columns: ReadonlySet<string>;
}

/** The elements that stand once for each of a list's rows. */
export interface Unit {
  readonly list: ListAsked;
  readonly first: number;
  readonly last: number;
  /** The end of all that goes for them: that of the last of the rows made ready. */
  readonly to: number;
  readonly places: readonly Place[];
}

/** The column of `list` that a place names: "Fee", or "Boats.Fee". */
export function columnOf(p: Place, list: ListAsked): string | null {
  const own = `${folded(list.name)}.`;
  for (const name of p.names.map(folded)) {
    const column = name.startsWith(own) ? name.slice(own.length) : name;
    if (list.columns.has(column) || (column !== name && column !== "")) return column;
  }
  return null;
}

const NOTHING = new Set(["w:proofErr", "w:bookmarkStart", "w:bookmarkEnd"]);

/** The element next to `el` under the same parent, past what shows nothing; -1 for none. */
function nextOf(n: Named, el: number): number {
  const kin = children(n, n.t.parent[el] ?? -1);
  return kin.slice(kin.indexOf(el) + 1).find((c) => !NOTHING.has(n.name[c] ?? "")) ?? -1;
}

interface Held {
  readonly el: number;
  readonly places: readonly Place[];
}

/** Elements that hold a list's places, one after another, cut into what one row of the list fills. */
function unitsOf(n: Named, held: readonly Held[], list: ListAsked): Unit[] {
  const out: Unit[] = [];
  let run: Held[][] = [];
  const names = (h: Held | undefined): string => [...new Set((h?.places ?? []).flatMap((p) => columnOf(p, list) ?? []))].sort().join("|");
  const close = (): void => {
    const [template] = run;
    const end = run.at(-1)?.at(-1);
    const [first, last] = [template?.[0], template?.at(-1)];
    if (first !== undefined && last !== undefined && end !== undefined)
      out.push({ list, first: first.el, last: last.el, to: elementRange(n.t, end.el).to, places: (template ?? []).flatMap((h) => h.places) });
    run = [];
  };
  for (const h of held) {
    const before = run.at(-1)?.at(-1);
    if (before !== undefined && nextOf(n, before.el) !== h.el) close();
    const record = run.at(-1);
    if (record === undefined || names(record[0]) === names(h)) run.push([h]);
    else record.push(h);
  }
  close();
  return out;
}

export function repeatsIn(n: Named, places: readonly Place[], lists: readonly ListAsked[]): Unit[] {
  const taken = new Set<Place>();
  const units: Unit[] = [];
  const add = (u: Unit): void => {
    units.push(u);
    const { from } = elementRange(n.t, u.first);
    for (const p of places) if ((n.t.start[p.at] ?? 0) >= from && (n.t.start[p.at] ?? 0) < u.to) taken.add(p);
  };
  for (const list of lists) {
    for (const p of places) {
      if (p.k !== "control" || !p.section || taken.has(p) || !p.names.some((x) => folded(x) === folded(list.name))) continue;
      const items = children(n, p.props.content);
      const [first, last] = [items[0], items.at(-1)];
      if (first === undefined || last === undefined) continue;
      const { from, to } = elementRange(n.t, first);
      add({ list, first, last: first, to: elementRange(n.t, last).to, places: places.filter((q) => q !== p && (n.t.start[q.at] ?? 0) >= from && (n.t.start[q.at] ?? 0) < to) });
      taken.add(p);
    }
    const held = (of: (p: Place) => number): Held[] =>
      [...Map.groupBy(places.filter((p) => !taken.has(p) && of(p) >= 0), of)]
        .filter(([, own]) => own.some((p) => columnOf(p, list) !== null))
        .map(([el, own]) => ({ el, places: own }))
        .sort((a, b) => a.el - b.el);
    for (const u of unitsOf(n, held((p) => p.row), list)) add(u);
    for (const u of unitsOf(n, held((p) => (p.row >= 0 ? -1 : p.para)), list)) add(u);
  }
  return units;
}

/** What goes with a list of no rows: the table that is left without a row, and a paragraph that its cell or box needs stays empty. */
export function emptied(n: Named, u: Unit): XmlSplice {
  const parent = n.t.parent[u.first] ?? -1;
  const { from } = elementRange(n.t, u.first);
  const outside = children(n, parent).filter((c) => (n.t.start[c] ?? 0) < from || (n.t.start[c] ?? 0) >= u.to);
  if (n.name[u.first] === "w:tr" && n.name[parent] === "w:tbl" && !outside.some((c) => n.name[c] === "w:tr" || n.name[c] === "w:sdt"))
    return { ...elementRange(n.t, parent), text: "" };
  if (n.name[u.first] !== "w:p" || outside.some((c) => n.name[c] === "w:p") || n.t.kind[u.first] === TOKEN.empty) return { from, to: u.to, text: "" };
  const pPr = child(n, u.first, "w:pPr");
  const kept = pPr < 0 ? n.t.start[u.first + 1] ?? from : elementRange(n.t, pPr).to;
  const end = n.t.pair[u.first] ?? u.first;
  return { from: kept, to: u.to, text: n.t.source.slice(n.t.start[end] ?? 0, n.t.start[end + 1] ?? 0) };
}

const ONCE = /<(?:[\w.-]+:)?(?:bookmarkStart|bookmarkEnd|commentRangeStart|commentRangeEnd|commentReference|footnoteReference|endnoteReference)\b[^>]*\/>|<(?:[\w.-]+:)?id [\w.-]+:val="-?\d+"\s*\/>| w14:(?:paraId|textId)="[^"]*"/gu;

/** The markup of a unit as it stands a second time: without the ids, bookmarks and marks of notes that a file has once. */
export const again = (xml: string): string => xml.replace(ONCE, "");
