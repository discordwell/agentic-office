// Property changes as tracked revisions (ECMA-376 17.13.5): a properties element gets its new properties and a change
// element that records the earlier ones whole, under the turn's stamp. A change this turn, or an earlier own turn
// (ownStamp), already wrote keeps what it recorded, so a rejection restores what was there before either; another
// author's pending change is never rewritten.
import { ownStamp, type TurnStamp } from "@agentic-office/types";
import type { Named } from "../../wml/index.ts";
import { attr, children } from "../../wml/index.ts";
import { elementRange, TOKEN, type XmlSplice } from "../../xml/index.ts";
import type { RevisionIds } from "./ids.ts";
import { wAt, type W } from "./xml.ts";

/** Each properties element: its change element, the children that are not its properties, and where they sit. */
export const PROPERTIES = {
  "w:rPr": { change: "rPrChange", kept: ["w:ins", "w:del", "w:moveFrom", "w:moveTo"], first: true },
  "w:pPr": { change: "pPrChange", kept: ["w:rPr", "w:sectPr"], first: false },
  "w:tblPr": { change: "tblPrChange", kept: [], first: false },
  "w:trPr": { change: "trPrChange", kept: ["w:ins", "w:del"], first: false },
  "w:tblPrEx": { change: "tblPrExChange", kept: [], first: false },
  "w:tcPr": { change: "tcPrChange", kept: ["w:cellIns", "w:cellDel", "w:cellMerge"], first: false },
  "w:sectPr": {
    change: "sectPrChange",
    kept: ["w:headerReference", "w:footerReference"],
    first: true,
  },
  "w:tblGrid": { change: "tblGridChange", kept: [], first: false },
} as const;
export type PropertiesName = keyof typeof PROPERTIES;

export type PropertyWrite =
  | { readonly ok: true; readonly splice: XmlSplice }
  | { readonly ok: false; readonly why: "foreign_change" | "no_properties" };

const source = (n: Named, el: number): string => {
  const r = elementRange(n.t, el);
  return n.t.source.slice(r.from, r.to);
};

/** The properties now in `props` (its children less the kept ones and its change), as markup. */
export function current(n: Named, props: number): string {
  const spec = PROPERTIES[n.name[props] as PropertiesName];
  return children(n, props)
    .filter(
      (c) =>
        !(spec.kept as readonly string[]).includes(n.name[c] ?? "") &&
        n.name[c] !== `w:${spec.change}`,
    )
    .map((c) => source(n, c))
    .join("");
}

/** The properties change element `change` records, as markup: "" for none. */
function recordedIn(n: Named, change: number): string {
  const recorded = children(n, change)[0];
  if (recorded === undefined || n.t.kind[recorded] === TOKEN.empty) return "";
  return n.t.source.slice(
    n.t.start[recorded + 1] ?? 0,
    n.t.start[n.t.pair[recorded] ?? recorded] ?? 0,
  );
}

/**
 * The earlier properties to record: what the turn's own pending change recorded, or the properties now; null under
 * another author's pending change.
 */
export function earlier(n: Named, props: number, stamp: TurnStamp): string | null {
  const spec = PROPERTIES[n.name[props] as PropertiesName];
  const change = children(n, props).find((c) => n.name[c] === `w:${spec.change}`);
  if (change === undefined) return current(n, props);
  const own = ownStamp(stamp, attr(n, change, "w", "author"), attr(n, change, "w", "date"));
  if (!own && spec.change !== "tblGridChange") return null;
  return recordedIn(n, change);
}

/**
 * Whether element `el` is itself an insertion this author's turns made: a run in their w:ins, a paragraph whose mark
 * they inserted, a row they inserted or a cell of one. Its properties change with no change element, as Word records
 * none on a person's own new text: rejecting the insertion takes the element out whole.
 */
export function ownInserted(n: Named, el: number, stamp: TurnStamp): boolean {
  const own = (x: number | undefined): boolean =>
    x !== undefined && ownStamp(stamp, attr(n, x, "w", "author"), attr(n, x, "w", "date"));
  const marked = (props: number, mark: string): boolean =>
    props >= 0 && own(children(n, props).find((c) => n.name[c] === mark));
  const name = n.name[el];
  const up = n.t.parent[el] ?? -1;
  if (name === "w:r") return n.name[up] === "w:ins" && own(up);
  if (name === "w:p")
    return marked(propertiesOf(n, propertiesOf(n, el, "w:pPr"), "w:rPr"), "w:ins");
  if (name === "w:tr") return marked(propertiesOf(n, el, "w:trPr"), "w:ins");
  if (name === "w:tc")
    return marked(propertiesOf(n, el, "w:tcPr"), "w:cellIns") || ownInserted(n, up, stamp);
  return false;
}

/**
 * The earlier properties a change of `props` records, as Word records them: a section's page size with its
 * orientation stated (w:orient, ECMA-376 Part 1, 17.6.13 and 17.18.65), portrait unless the page is wider than tall,
 * as Word's own change of orientation writes it; without it, a rejected change gives the old page's sizes but leaves
 * the orientation Word reads as it is now.
 */
export function recordedProperties(w: W, props: PropertiesName, earlier: string): string {
  if (props !== "w:sectPr") return earlier;
  const size = new RegExp(`<${w.el("pgSz")}(\\s[^>]*?)?\\s*/>`, "u").exec(earlier);
  const attrs = size?.[1] ?? "";
  const named = (local: string): RegExpExecArray | null =>
    new RegExp(`\\s${w.el(local)}="([^"]*)"`, "u").exec(attrs);
  const [width, height] = [named("w"), named("h")];
  if (size === null || named("orient") !== null || width === null || height === null) return earlier;
  const wide = Number(width[1]) > Number(height[1]);
  const at = height.index + height[0].length;
  const orient = ` ${w.el("orient")}="${wide ? "landscape" : "portrait"}"`;
  const page = `<${w.el("pgSz")}${attrs.slice(0, at)}${orient}${attrs.slice(at)}/>`;
  return `${earlier.slice(0, size.index)}${page}${earlier.slice(size.index + size[0].length)}`;
}

/**
 * The splice that gives properties element `props` the properties `next` (markup of its property children, in schema
 * order) as a tracked change: the earlier properties are recorded whole in its change element, which goes last. On
 * an element of the author's own insertion there is no change element (ownInserted).
 */
export function propertyChange(
  n: Named,
  props: number,
  next: string,
  ids: RevisionIds,
  stamp: TurnStamp,
): PropertyWrite {
  const name = n.name[props] as PropertiesName | undefined;
  if (name === undefined || !(name in PROPERTIES)) return { ok: false, why: "no_properties" };
  const spec = PROPERTIES[name];
  const was = earlier(n, props, stamp);
  if (was === null) return { ok: false, why: "foreign_change" };
  const w = wAt(n.t, props);
  const local = name.slice(2);
  const recorded = recordedProperties(w, name, was);
  const change = ownInserted(n, n.t.parent[props] ?? -1, stamp)
    ? ""
    : `<${w.el(spec.change)}${w.revision(ids.next(), stamp)}><${w.el(local)}>${recorded}</${w.el(local)}></${w.el(spec.change)}>`;
  return { ok: true, splice: propertiesSplice(n, props, next, change) };
}

/** Properties element `props` with the properties `next` and no change: on an element of the author's own insertion. */
export const untrackedProperties = (n: Named, props: number, next: string): XmlSplice =>
  propertiesSplice(n, props, next, "");

/** Properties element `props` written anew: the properties `next`, the children it keeps, and `change` last. */
function propertiesSplice(n: Named, props: number, next: string, change: string): XmlSplice {
  const name = n.name[props] as PropertiesName;
  const spec = PROPERTIES[name];
  const w = wAt(n.t, props);
  const kept = children(n, props)
    .filter((c) => (spec.kept as readonly string[]).includes(n.name[c] ?? ""))
    .map((c) => source(n, c))
    .join("");
  const inner = spec.first ? `${kept}${next}${change}` : `${next}${kept}${change}`;
  const open = n.t.source.slice(n.t.start[props] ?? 0, n.t.nameEnd[props] ?? 0);
  const attrs =
    n.t.kind[props] === TOKEN.empty
      ? n.t.source.slice(n.t.nameEnd[props] ?? 0, (n.t.start[props + 1] ?? 0) - 2)
      : n.t.source.slice(n.t.nameEnd[props] ?? 0, (n.t.start[props + 1] ?? 0) - 1);
  const range = elementRange(n.t, props);
  return { ...range, text: `${open}${attrs.trimEnd()}>${inner}</${w.el(name.slice(2))}>` };
}

/**
 * Element `el`'s properties `props` set to `next` with no change that records them, for one the batch made: a pending
 * change there stays as it is.
 */
export function madeProperties(n: Named, el: number, props: PropertiesName, next: string): XmlSplice {
  const { at, change } = changeIn(n, el, props);
  if (at >= 0) return propertiesSplice(n, at, next, change < 0 ? "" : source(n, change));
  const w = wAt(n.t, el);
  const spot = newPropertiesSplice(n, el, props);
  return { ...spot, text: `<${w.el(props.slice(2))}>${next}</${w.el(props.slice(2))}>` };
}

/** The pending change element in element `el`'s properties `props`, or -1, and those properties, or -1. */
function changeIn(n: Named, el: number, props: PropertiesName): { at: number; change: number } {
  const at = n.name[el] === props ? el : propertiesOf(n, el, props);
  const change = children(n, at).find((c) => n.name[c] === `w:${PROPERTIES[props].change}`) ?? -1;
  return { at, change: at < 0 ? -1 : change };
}

/**
 * Element `el`'s properties `props` set to `next` with no change, under a pending change of the author's own that
 * stays as it is (its w:id, stamp and the earlier properties it records): a direct save's write, which leaves that
 * change for a person to decide; or with that change taken out where `next` are the properties it records, as it
 * then changes nothing. Null where `el` holds no such change.
 */
function underOwnChange(
  n: Named,
  el: number,
  props: PropertiesName,
  next: string,
  stamp: TurnStamp,
): XmlSplice | null {
  const { at, change } = changeIn(n, el, props);
  if (change < 0) return null;
  if (!ownStamp(stamp, attr(n, change, "w", "author"), attr(n, change, "w", "date"))) return null;
  return propertiesSplice(n, at, next, recordedIn(n, change) === next ? "" : source(n, change));
}

/** Whether properties `next` are the ones element `el`'s pending change of its properties `props` records. */
export function undoesChange(n: Named, el: number, props: PropertiesName, next: string): boolean {
  const { change } = changeIn(n, el, props);
  return change >= 0 && recordedIn(n, change) === next;
}

/**
 * Element `el`'s pending change of its properties `props` taken out, where it is under `stamp` (the author and date of
 * the change it went with) and records the properties they have, so changes nothing. Null for any other.
 */
export function idleChange(
  n: Named,
  el: number,
  props: PropertiesName,
  stamp: { readonly author: string | undefined; readonly date: string | undefined },
): XmlSplice | null {
  const { at, change } = changeIn(n, el, props);
  if (change < 0) return null;
  const same = attr(n, change, "w", "author") === stamp.author && attr(n, change, "w", "date") === stamp.date;
  return same && recordedIn(n, change) === current(n, at) ? { ...elementRange(n.t, change), text: "" } : null;
}

/**
 * Element `el`'s properties `props` set to `next`, as changeProperties writes them; a direct save, which accepts what
 * it writes, writes them under a pending change of the author's own as it is (underOwnChange): a paragraph's, a run's,
 * a table's, its grid's, a row's or a cell's change stays one for a person to decide, and rejecting it gives the
 * element as it was before it.
 */
export function savedProperties(
  direct: boolean,
  n: Named,
  el: number,
  props: PropertiesName,
  next: string,
  ids: RevisionIds,
  stamp: TurnStamp,
): PropertyWrite {
  const kept = direct ? underOwnChange(n, el, props, next, stamp) : null;
  return kept === null ? changeProperties(n, el, props, next, ids, stamp) : { ok: true, splice: kept };
}

/**
 * Element `el`'s properties `props` as they are, written as a tracked change: Word's change of a row's or a cell's
 * properties that goes with a change of its table's (ops/table-write.ts). An earlier change of the author's keeps
 * what it recorded and takes the turn's stamp; another author's is left as it is (foreign_change).
 */
export function sameProperties(
  n: Named,
  el: number,
  props: PropertiesName,
  ids: RevisionIds,
  stamp: TurnStamp,
): PropertyWrite {
  const existing = propertiesOf(n, el, props);
  return changeProperties(n, el, props, existing < 0 ? "" : current(n, existing), ids, stamp);
}

/** The properties element named `props` of element `el`, or -1. */
export function propertiesOf(n: Named, el: number, props: PropertiesName): number {
  return children(n, el).find((c) => n.name[c] === props) ?? -1;
}

/**
 * Where a missing properties element goes: first in its element, but a row's after its table property exceptions, and a
 * table's grid after its properties.
 * The caller writes `<w:xPr/>` there first, then calls propertyChange on the part as written.
 */
export function newPropertiesSplice(n: Named, el: number, props: PropertiesName): XmlSplice {
  const w = wAt(n.t, el);
  const first = props === "w:trPr" ? "w:tblPrEx" : props === "w:tblGrid" ? "w:tblPr" : null;
  const ex = first === null ? undefined : children(n, el).find((c) => n.name[c] === first);
  const at = ex === undefined ? (n.t.start[el + 1] ?? 0) : elementRange(n.t, ex).to;
  return { from: at, to: at, text: `<${w.el(props.slice(2))}/>` };
}

/**
 * Element `el`'s properties element `props` set to `next` as a tracked change, the element created when it is
 * missing (its earlier properties are then none). For a run (w:rPr), a paragraph (w:pPr), a table (w:tblPr), a row
 * (w:trPr), a cell (w:tcPr), a section (the w:sectPr itself) and a table grid (w:tblGrid, `next` its w:gridCol list).
 */
export function changeProperties(
  n: Named,
  el: number,
  props: PropertiesName,
  next: string,
  ids: RevisionIds,
  stamp: TurnStamp,
): PropertyWrite {
  const existing = n.name[el] === props ? el : propertiesOf(n, el, props);
  if (existing >= 0) return propertyChange(n, existing, next, ids, stamp);
  const w = wAt(n.t, el);
  const local = props.slice(2);
  const spec = PROPERTIES[props];
  const change = ownInserted(n, el, stamp)
    ? ""
    : `<${w.el(spec.change)}${w.revision(ids.next(), stamp)}><${w.el(local)}/></${w.el(spec.change)}>`;
  const at = newPropertiesSplice(n, el, props).from;
  return {
    ok: true,
    splice: { from: at, to: at, text: `<${w.el(local)}>${next}${change}</${w.el(local)}>` },
  };
}
