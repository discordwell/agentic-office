// Property changes as tracked revisions (ECMA-376 17.13.5): a properties element gets its new properties and a change
// element that records the earlier ones whole, under the turn's stamp. A change this turn, or an earlier own turn
// (ownStamp), already wrote keeps what it recorded, so a rejection restores what was there before either; another
// author's pending change is never rewritten.
import { ownStamp, type TurnStamp } from "@agentic-office/types";
import type { Named } from "../../wml/index.ts";
import { attr, children } from "../../wml/index.ts";
import { elementRange, TOKEN, type XmlSplice } from "../../xml/index.ts";
import type { RevisionIds } from "./ids.ts";
import { wAt } from "./xml.ts";

/** Each properties element: its change element, the children that are not its properties, and where they sit. */
export const PROPERTIES = {
  "w:rPr": { change: "rPrChange", kept: ["w:ins", "w:del", "w:moveFrom", "w:moveTo"], first: true },
  "w:pPr": { change: "pPrChange", kept: ["w:rPr", "w:sectPr"], first: false },
  "w:tblPr": { change: "tblPrChange", kept: [], first: false },
  "w:trPr": { change: "trPrChange", kept: ["w:ins", "w:del"], first: false },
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
function current(n: Named, props: number): string {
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

/** The earlier properties to record: what the turn's own pending change recorded, or the properties now. */
function earlier(n: Named, props: number, stamp: TurnStamp): string | null {
  const spec = PROPERTIES[n.name[props] as PropertiesName];
  const change = children(n, props).find((c) => n.name[c] === `w:${spec.change}`);
  if (change === undefined) return current(n, props);
  const own = ownStamp(stamp, attr(n, change, "w", "author"), attr(n, change, "w", "date"));
  if (!own && spec.change !== "tblGridChange") return null;
  const recorded = children(n, change)[0];
  if (recorded === undefined || n.t.kind[recorded] === TOKEN.empty) return "";
  return n.t.source.slice(
    n.t.start[recorded + 1] ?? 0,
    n.t.start[n.t.pair[recorded] ?? recorded] ?? 0,
  );
}

/**
 * The splice that gives properties element `props` the properties `next` (markup of its property children, in schema
 * order) as a tracked change: the earlier properties are recorded whole in its change element, which goes last.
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
  const kept = children(n, props)
    .filter((c) => (spec.kept as readonly string[]).includes(n.name[c] ?? ""))
    .map((c) => source(n, c))
    .join("");
  const local = name.slice(2);
  const change = `<${w.el(spec.change)}${w.revision(ids.next(), stamp)}><${w.el(local)}>${was}</${w.el(local)}></${w.el(spec.change)}>`;
  const inner = spec.first ? `${kept}${next}${change}` : `${next}${kept}${change}`;
  const open = n.t.source.slice(n.t.start[props] ?? 0, n.t.nameEnd[props] ?? 0);
  const attrs =
    n.t.kind[props] === TOKEN.empty
      ? n.t.source.slice(n.t.nameEnd[props] ?? 0, (n.t.start[props + 1] ?? 0) - 2)
      : n.t.source.slice(n.t.nameEnd[props] ?? 0, (n.t.start[props + 1] ?? 0) - 1);
  const range = elementRange(n.t, props);
  return {
    ok: true,
    splice: { ...range, text: `${open}${attrs.trimEnd()}>${inner}</${w.el(local)}>` },
  };
}

/** The properties element named `props` of element `el`, or -1. */
export function propertiesOf(n: Named, el: number, props: PropertiesName): number {
  return children(n, el).find((c) => n.name[c] === props) ?? -1;
}

/**
 * Where a missing properties element goes: first in its element, but a row's after its table property exceptions.
 * The caller writes `<w:xPr/>` there first, then calls propertyChange on the part as written.
 */
export function newPropertiesSplice(n: Named, el: number, props: PropertiesName): XmlSplice {
  const w = wAt(n.t, el);
  const ex =
    props === "w:trPr" ? children(n, el).find((c) => n.name[c] === "w:tblPrEx") : undefined;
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
  const change = `<${w.el(spec.change)}${w.revision(ids.next(), stamp)}><${w.el(local)}/></${w.el(spec.change)}>`;
  const at = newPropertiesSplice(n, el, props).from;
  return {
    ok: true,
    splice: { from: at, to: at, text: `<${w.el(local)}>${next}${change}</${w.el(local)}>` },
  };
}
