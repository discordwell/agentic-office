// The part of XPath 1.0 that a field's tie to data uses (w:xpath, ECMA-376 17.5.2.6): a path from the root by names, `*`
// and `//`, with places and what a name, an attribute or a child must say in brackets, to an element, an attribute or
// an element's text. A path with anything else is not read, and says so.
import { attributesOf, childElements, decodeAttribute, localName, namespaceOf, tagName, textContent, type XmlTokens } from "../xml/index.ts";

type Attribute = ReturnType<typeof attributesOf>[number];
/** What a path leads to: an element, or an attribute of one. */
export interface PathEnd {
  readonly el: number;
  readonly attribute: Attribute | null;
}

/** A condition on the element that stands `nth` of `of` among those the step takes beside it. */
type Condition = (t: XmlTokens, el: number, nth: number, of: number) => boolean;
interface Step {
  /** Whatever depth below, as after `//`. */
  readonly deep: boolean;
  readonly to: "element" | "attribute" | "text";
  /** The name it takes, and its namespace; null for any. */
  readonly local: string | null;
  readonly ns: string | null;
  readonly conditions: readonly Condition[];
}
export interface DataPath {
  readonly steps: readonly Step[];
}

const NAME = "[\\w.\\-\\u00b7-\\uffff]+";
const QNAME = `(?:(${NAME}):)?(${NAME}|\\*)`;
const SAID = `=\\s*(?:'([^']*)'|"([^"]*)")`;
const STEP = /(\/\/?)((?:[^/[\]'"]|\[(?:[^\]'"]|'[^']*'|"[^"]*")*\])+)/uy;
const NAMED = new RegExp(`^(@|attribute::|child::)?${QNAME}$`, "u");
const TEXT = /^text\(\)$/u;

type Spaces = ReadonlyMap<string, string>;
/** Whether an element or attribute has this name; an undeclared prefix is of no namespace there is. */
const isNamed = (name: string, ns: string, prefix: string | undefined, local: string, spaces: Spaces): boolean =>
  (local === "*" || name === local) && (prefix === undefined ? local === "*" || ns === "" : ns === spaces.get(prefix));

function conditionOf(written: string, spaces: Spaces): Condition | null {
  const test = written.trim();
  if (/^\d+$/u.test(test)) return (_, _el, nth) => nth === Number(test);
  if (/^(?:position\(\)\s*=\s*)?last\(\)$/u.test(test)) return (_, _el, nth, of) => nth === of;
  const place = /^position\(\)\s*=\s*(\d+)$/u.exec(test);
  if (place !== null) return (_, _el, nth) => nth === Number(place[1]);
  const all = test.split(/\s+and\s+(?=(?:[^'"]|'[^']*'|"[^"]*")*$)/u);
  if (all.length > 1) {
    const each = all.map((x) => conditionOf(x, spaces));
    return each.some((x) => x === null) ? null : (t, el, nth, of) => each.every((x) => x?.(t, el, nth, of) === true);
  }
  const own = new RegExp(`^(name|local-name|namespace-uri)\\(\\)\\s*${SAID}$`, "u").exec(test);
  if (own !== null) {
    const want = own[2] ?? own[3] ?? "";
    if (own[1] === "local-name") return (t, el) => localName(tagName(t, el)) === want;
    if (own[1] === "namespace-uri") return (t, el) => namespaceOf(t, el) === want;
    // A prefix is the path's own; the part may write another for the same namespace.
    const [local = "", prefix] = want.split(":").reverse();
    return (t, el) => tagName(t, el) === want || (localName(tagName(t, el)) === local && prefix !== undefined && spaces.get(prefix) === namespaceOf(t, el));
  }
  const said = new RegExp(`^(?:(@)?${QNAME}|(?:\\.|text\\(\\)))\\s*(?:${SAID})?$`, "u").exec(test);
  if (said === null) return null;
  const [, at, prefix, local, a, b] = said;
  const want = a ?? b;
  if (local === undefined) return want === undefined ? null : (t, el) => textContent(t, el) === want;
  if (at !== undefined)
    return (t, el) => attributesOf(t, el).some((x) => (local === "*" || localName(x.name) === local) && !x.name.startsWith("xmlns") && (want === undefined || decodeAttribute(x.raw) === want));
  return (t, el) => childElements(t, el).some((c) => isNamed(localName(tagName(t, c)), namespaceOf(t, c), prefix, local, spaces) && (want === undefined || textContent(t, c) === want));
}

/** A path read, or null for one that says more than is read here. */
export function pathOf(written: string, spaces: Spaces): DataPath | null {
  const path = written.trim().startsWith("/") ? written.trim() : `/${written.trim()}`;
  const steps: Step[] = [];
  let at = 0;
  for (const m of path.matchAll(new RegExp(STEP, "gu"))) {
    if (m.index !== at) return null;
    at += m[0].length;
    const [, slash, step = ""] = m;
    const open = step.indexOf("[");
    const name = (open < 0 ? step : step.slice(0, open)).trim();
    const brackets = open < 0 ? "" : step.slice(open);
    const conditions = [...brackets.matchAll(/\[((?:[^\]'"]|'[^']*'|"[^"]*")*)\]/gu)].map(([, x = ""]) => conditionOf(x, spaces));
    if (conditions.some((x) => x === null)) return null;
    const own = { deep: slash === "//", conditions: conditions.flatMap((x) => x ?? []) };
    const n = NAMED.exec(name);
    if (TEXT.test(name)) steps.push({ ...own, to: "text", local: null, ns: null });
    else if (n === null) return null;
    else {
      const [, axis, prefix, local = ""] = n;
      const to = axis === "@" || axis === "attribute::" ? "attribute" : "element";
      if (to === "attribute" && own.conditions.length > 0) return null;
      steps.push({ ...own, to, local: local === "*" ? null : local, ns: prefix === undefined ? (local === "*" ? null : "") : (spaces.get(prefix) ?? "\u0000") });
    }
  }
  const ends = steps.slice(0, -1).some((s) => s.to !== "element");
  return at !== path.length || steps.length === 0 || ends ? null : { steps };
}

const DOCUMENT = -1;
const childrenOf = (t: XmlTokens, el: number): number[] => (el === DOCUMENT ? [t.root] : childElements(t, el));
const withAll = (t: XmlTokens, el: number): number[] => [el, ...childrenOf(t, el).flatMap((c) => withAll(t, c))];

/** The first thing in the document that a path leads to; null for none. */
export function endOf(t: XmlTokens, { steps }: DataPath): PathEnd | null {
  let from: readonly number[] = [DOCUMENT];
  for (const step of steps) {
    const contexts = step.deep ? [...new Set(from.flatMap((x) => withAll(t, x)))] : from;
    if (step.to === "text") {
      from = contexts.filter((x) => x !== DOCUMENT);
      continue;
    }
    if (step.to === "attribute") {
      for (const el of contexts.filter((x) => x !== DOCUMENT).sort((a, b) => a - b)) {
        const attribute = attributesOf(t, el).find((x) => !x.name.startsWith("xmlns") && (step.local === null || localName(x.name) === step.local));
        if (attribute !== undefined) return { el, attribute };
      }
      return null;
    }
    const taken = contexts.flatMap((x) => {
      const beside = childrenOf(t, x).filter((c) => (step.local === null || localName(tagName(t, c)) === step.local) && (step.ns === null || namespaceOf(t, c) === step.ns));
      return step.conditions.reduce((some, holds) => some.filter((c, k) => holds(t, c, k + 1, some.length)), beside);
    });
    from = [...new Set(taken)].sort((a, b) => a - b);
  }
  const [el] = from;
  return el === undefined ? null : { el, attribute: null };
}

/** The namespace and name of the element right under the root that a path leads to by names alone; null for another path. */
export function rootChildOf({ steps }: DataPath, root: { readonly ns: string; readonly local: string }): { readonly ns: string; readonly local: string } | null {
  const [top, own, ...more] = steps;
  if (top === undefined || own === undefined || more.some((s) => s.to !== "text") || top.deep || own.deep || own.to !== "element") return null;
  return top.ns !== root.ns || top.local !== root.local || own.ns === null || own.local === null ? null : { ns: own.ns, local: own.local };
}
