// What trackedSince's second pass shares: the splices it writes on the later version by part, the anchors whose listed
// differences it wrote, and a properties element's change as Word records it.
import type { TurnStamp } from "@agentic-office/types";
import { PROPERTIES, recordedProperties, type PropertiesName } from "../revisions/write/props.ts";
import type { RevisionIds } from "../revisions/write/ids.ts";
import { wAt } from "../revisions/write/xml.ts";
import { children, type Named } from "../wml/index.ts";
import { elementRange, prefixOf, tagName, TOKEN, type XmlSplice } from "../xml/index.ts";
import { canonical } from "./format.ts";

export class Pass {
  readonly splices: Map<string, XmlSplice[]> = new Map();
  /** Anchors of either version whose listed difference is now a tracked change. */
  readonly written: Set<string> = new Set();
  /** The body's last section's properties are a tracked change. */
  lastSection = false;
  readonly ids: RevisionIds;
  readonly stamp: TurnStamp;

  constructor(ids: RevisionIds, stamp: TurnStamp) {
    this.ids = ids;
    this.stamp = stamp;
  }

  add(part: string, ...splices: readonly XmlSplice[]): void {
    this.splices.set(part, [...(this.splices.get(part) ?? []), ...splices]);
  }
}

export const sourceOf = (n: Named, el: number): string => {
  const r = elementRange(n.t, el);
  return n.t.source.slice(r.from, r.to);
};

/** The children of properties element `el` that are properties: not its revision marks, kept parts or change. */
function propertyChildren(n: Named, el: number): number[] {
  if (el < 0 || n.t.kind[el] !== TOKEN.start) return [];
  const spec = PROPERTIES[n.name[el] as PropertiesName];
  return children(n, el).filter(
    (c) =>
      !(spec.kept as readonly string[]).includes(n.name[c] ?? "") &&
      n.name[c] !== `w:${spec.change}`,
  );
}

/** A properties element's properties as markup; "" for none (-1). */
export const propertiesNow = (n: Named, el: number): string =>
  propertyChildren(n, el)
    .map((c) => sourceOf(n, c))
    .join("");

/** The same, in a form two versions compare by. */
export const canonicalNow = (n: Named, el: number): string =>
  propertyChildren(n, el)
    .map((c) => canonical(n, c))
    .join("");

/** True when properties element `el` already holds a pending change of its properties. */
export function changed(n: Named, el: number): boolean {
  if (el < 0) return false;
  const spec = PROPERTIES[n.name[el] as PropertiesName];
  return children(n, el).some((c) => n.name[c] === `w:${spec.change}`);
}

/** Two elements whose WordprocessingML prefix is the same, so markup copied from one reads alike at the other. */
export const samePrefix = (x: Named, xe: number, y: Named, ye: number): boolean =>
  prefixOf(tagName(x.t, xe)) === prefixOf(tagName(y.t, ye));

/** A change element of properties `props` (as "w:rPr") that records `earlier`, at element `at`'s prefix. */
export function changeOf(
  n: Named,
  at: number,
  props: PropertiesName,
  earlier: string,
  p: Pass,
): string {
  const w = wAt(n.t, at);
  const change = PROPERTIES[props].change;
  const local = props.slice(2);
  const recorded = recordedProperties(w, props, earlier);
  return `<${w.el(change)}${w.revision(p.ids.next(), p.stamp)}><${w.el(local)}>${recorded}</${w.el(local)}></${w.el(change)}>`;
}

/** Properties element `el` with `inner` put last in it, or, for an empty one, written whole with it. */
export function appended(n: Named, el: number, inner: string): XmlSplice {
  const t = n.t;
  if (t.kind[el] === TOKEN.start) {
    const at = t.start[t.pair[el] ?? el] ?? 0;
    return { from: at, to: at, text: inner };
  }
  const tag = sourceOf(n, el);
  const open = `${tag.slice(0, tag.length - 2).trimEnd()}>`;
  return { ...elementRange(t, el), text: `${open}${inner}</${tagName(t, el)}>` };
}
