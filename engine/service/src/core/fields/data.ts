// The data a field is tied to (w:dataBinding, ECMA-376 17.5.2.6): one element or attribute of a custom XML part, or one
// of the file's own properties, which Word puts into every field tied to it as it opens the file. A path that leads to
// nothing, or a store the file lacks, ties to nothing: Word leaves such a field as it is.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { emptyPropertyPart, packagePart, propertiesPart, propertySplice, type FileProperty } from "../opc/index.ts";
import { attr, child, customXmlParts, itemIdOf, type Named } from "../wml/index.ts";
import {
  attributesOf,
  childElements,
  decodeAttribute,
  elementRange,
  escapeAttribute,
  escapeText,
  localName,
  namespaceOf,
  tagName,
  textContent,
  tokenText,
  type XmlSplice,
  type XmlTokens,
} from "../xml/index.ts";

export interface Tie {
  /** The same for every field tied to the same place. */
  readonly key: string;
  readonly part: PartName;
  /** What a person calls the place: "the file's title", "<Tenant> in customXml/item1.xml". */
  readonly name: string;
  /** The file's own property it is, as Word calls it; null for other data. */
  readonly property: string | null;
  /** What it holds, "" for nothing. */
  readonly held: string;
  /** What gives it another value. */
  readonly splice: (value: string) => XmlSplice;
}

const CORE = "{6C3C8BC8-F283-45AE-878A-BAB7291924A1}";
const EXTENDED = "{6668398D-A668-4E3E-A5EB-62B293D839F1}";
/** The file's properties by their elements: what Word calls each, and its name where a write can add one that is missing. */
const PROPERTIES: Readonly<Record<string, readonly [said: string, name?: FileProperty]>> = {
  title: ["title", "title"],
  subject: ["subject", "subject"],
  creator: ["author", "author"],
  keywords: ["tags", "keywords"],
  description: ["comments", "description"],
  category: ["category", "category"],
  contentStatus: ["status"],
  Company: ["company", "company"],
  Manager: ["manager", "manager"],
};

interface Store {
  readonly part: PartName;
  readonly tokens: XmlTokens;
}

const stores = new WeakMap<OpenDocument, ReadonlyMap<string, Store>>();

/** The parts a field may be tied to, by the id that names each, in capitals. */
function storesOf(doc: OpenDocument): ReadonlyMap<string, Store> {
  const had = stores.get(doc);
  if (had !== undefined) return had;
  const own = ([[CORE, "core"], [EXTENDED, "extended"]] as const).flatMap(([id, kind]) => {
    const part = propertiesPart(doc, kind);
    // A file without the part has an empty one, which a write makes (constructs/write-properties.ts).
    const held = packagePart(doc, part);
    const tokens = held === undefined ? emptyPropertyPart(part) : (held.xml?.tokens ?? null);
    return tokens === null ? [] : [[id, { part, tokens }] as const];
  });
  const data = customXmlParts(doc).map(({ part, tokens }, k) => [(itemIdOf(doc, part) ?? `#${k}`).toUpperCase(), { part, tokens }] as const);
  const out = new Map([...data, ...own]);
  stores.set(doc, out);
  return out;
}

/** One step of a path: the element's name and namespace, its place among those, and what an attribute of it must say. */
interface Step {
  readonly takes: (t: XmlTokens, el: number) => boolean;
  readonly nth: number | null;
}

const NAME = "[\\w.\\-\\u00b7-\\uffff]+";
const TESTS = new RegExp(`^(?:(${NAME}):)?(${NAME}|\\*)((?:\\[[^\\]]*\\])*)$`, "u");

/** What stands in the brackets after a step's name, or null for what no Word writes. */
function conditionOf(test: string, spaces: ReadonlyMap<string, string>): Step["takes"] | null {
  const all = test.split(/\s+and\s+/u).map((one): Step["takes"] | null => {
    const m = /^(?:(name|local-name|namespace-uri)\(\)|@(?:[\w.-]+:)?([\w.-]+))\s*=\s*(?:'([^']*)'|"([^"]*)")$/u.exec(one.trim());
    if (m === null) return null;
    const [, fn, name, a, b] = m;
    const want = a ?? b ?? "";
    if (name !== undefined) return (t, el) => attributesOf(t, el).some((x) => localName(x.name) === name && decodeAttribute(x.raw) === want);
    // A prefix is the path's own; the part may write another for the same namespace.
    const [local = "", prefix] = want.split(":").reverse();
    if (fn === "name") return (t, el) => tagName(t, el) === want || (localName(tagName(t, el)) === local && prefix !== undefined && spaces.get(prefix) === namespaceOf(t, el));
    return fn === "local-name" ? (t, el) => localName(tagName(t, el)) === want : (t, el) => namespaceOf(t, el) === want;
  });
  return all.some((x) => x === null) ? null : (t, el) => all.every((x) => x?.(t, el) === true);
}

function stepOf(step: string, spaces: ReadonlyMap<string, string>): Step | null {
  const m = TESTS.exec(step);
  if (m === null) return null;
  const [, prefix, local = "", brackets = ""] = m;
  let nth: number | null = null;
  const takes: Step["takes"][] = [];
  if (local !== "*") takes.push((t, el) => localName(tagName(t, el)) === local && (prefix === undefined || !spaces.has(prefix) || namespaceOf(t, el) === spaces.get(prefix)));
  for (const [, test = ""] of brackets.matchAll(/\[([^\]]*)\]/gu)) {
    if (/^\s*\d+\s*$/u.test(test)) nth = Number(test);
    else {
      const condition = conditionOf(test, spaces);
      if (condition === null) return null;
      takes.push(condition);
    }
  }
  return { takes: (t, el) => takes.every((x) => x(t, el)), nth };
}

/** The steps of a path, split at the slashes that stand in no quotes. */
const stepsIn = (path: string): string[] => (path.startsWith("/") ? path.slice(1) : path).match(/(?:'[^']*'|"[^"]*"|[^/'"])+/gu) ?? [];

/** The element a path leads to, and the attribute of it at its end; null for none. */
function placeOf(t: XmlTokens, path: string, spaces: ReadonlyMap<string, string>): { readonly el: number; readonly attribute: string | null } | null {
  const steps = stepsIn(path);
  const last = steps.at(-1) ?? "";
  const attribute = last.startsWith("@") ? localName(last.slice(1)) : null;
  const down = attribute !== null || last === "text()" ? steps.slice(0, -1) : steps;
  let among: readonly number[] = [t.root];
  let el = -1;
  for (const written of down) {
    const step = stepOf(written, spaces);
    const found = step === null ? undefined : among.filter((x) => step.takes(t, x))[(step.nth ?? 1) - 1];
    if (found === undefined) return null;
    [el, among] = [found, childElements(t, found)];
  }
  return el < 0 ? null : { el, attribute };
}

function tieAt({ part, tokens: t }: Store, id: string, path: string, spaces: ReadonlyMap<string, string>): Tie | null {
  const place = placeOf(t, path, spaces);
  const isProperty = id === CORE || id === EXTENDED;
  const named = localName((stepsIn(path).at(-1) ?? "").replace(/\[.*$/u, ""));
  const said = isProperty ? PROPERTIES[named] : undefined;
  if (place === null) {
    const property = said?.[1];
    // A property nobody has set has no element, and Word makes one.
    return property === undefined ? null : { key: `${part} ${property}`, part, name: `the file's ${said?.[0]}`, property: said?.[0] ?? null, held: "", splice: (value) => propertySplice(t, property, value) };
  }
  const { el, attribute } = place;
  if (attribute !== null) {
    const a = attributesOf(t, el).find((x) => localName(x.name) === attribute);
    if (a === undefined) return null;
    const quote = t.source[a.valueStart - 1] === "'" ? "'" : '"';
    return {
      key: `${part} ${el}@${attribute}`,
      part,
      name: `"${attribute}" of <${localName(tagName(t, el))}> in ${part.slice(1)}`,
      property: null,
      held: decodeAttribute(a.raw),
      splice: (value) => ({ from: a.valueStart, to: a.valueEnd, text: escapeAttribute(value, quote) }),
    };
  }
  if (childElements(t, el).length > 0) return null;
  return {
    key: said?.[1] === undefined ? `${part} ${el}` : `${part} ${said[1]}`,
    part,
    name: said === undefined ? `<${localName(tagName(t, el))}> in ${part.slice(1)}` : `the file's ${said[0]}`,
    property: said?.[0] ?? null,
    held: textContent(t, el).replaceAll("_x000d_", "").replace(/\r\n?/gu, "\n"),
    // Its own start tag stays: it may declare its prefix there and nowhere else.
    splice: (value) => ({ ...elementRange(t, el), text: `${tokenText(t, el).replace(/\s*\/?>$/u, ">")}${escapeText(value)}</${tagName(t, el)}>` }),
  };
}

/** The data the control with properties `pr` is tied to; null for none. */
export function tieOf(doc: OpenDocument, n: Named, pr: number): Tie | null {
  const binding = pr < 0 ? -1 : child(n, pr, "w:dataBinding");
  if (binding < 0) return null;
  const [id, path] = [(attr(n, binding, "w", "storeItemID") ?? "").toUpperCase(), attr(n, binding, "w", "xpath") ?? ""];
  const maps = attr(n, binding, "w", "prefixMappings") ?? "";
  const spaces = new Map([...maps.matchAll(/xmlns:([\w.-]+)\s*=\s*(?:'([^']*)'|"([^"]*)")/gu)].map((m) => [m[1] ?? "", m[2] ?? m[3] ?? ""] as const));
  const all = storesOf(doc);
  // With no store named, the first the path leads into.
  const among = id === "" ? [...all] : [...all].filter(([x]) => x === id);
  for (const [x, store] of among) {
    const tie = tieAt(store, x, path, spaces);
    if (tie !== null) return tie;
  }
  return null;
}
