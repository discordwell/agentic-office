// A Word part read under Office's own prefixes. A program may bind any prefix to a namespace, as ElementTree's ns0, or
// make WordprocessingML the default one, whose attributes no prefix of the elements then reaches (Namespaces in XML
// 6.2). The part means the same, so an edit may write w:val into every part it opens. A prefix is renamed where it is
// declared, its uses with it; one no edit touches keeps its bytes.
import {
  attributesOf,
  decodeAttribute,
  localName,
  OFFICE_PREFIXES,
  prefixOf,
  spliceXml,
  tagName,
  TOKEN,
  type XmlAttribute,
  type XmlSplice,
  type XmlTokens,
} from "../xml/index.ts";

const OFFICE: ReadonlySet<string> = new Set(OFFICE_PREFIXES.values());
/** The namespaces a Word part's root is of: WordprocessingML, and those of the comments' and people's parts. */
const ROOTS = /^w(?:\d.*)?$/u;
/** The root's start tag, past a declaration, comments and instructions. */
const ROOT = /^(?:\s|<\?[\s\S]*?\?>|<!--[\s\S]*?-->|\uFEFF)*<(?:([^\s:/>!?]+):)?[^\s:/>!?]+(?=[\s/>])([^>]*)>/u;
const DECLARED = /xmlns(?::([^\s=]+))?\s*=\s*(?:"([^"]*)"|'([^']*)')/uy;
/** Attributes whose value lists prefixes, or names under them (ECMA-376 Part 3, 7.2 to 7.6). */
const LISTS = /^(?:Ignorable|MustUnderstand|ProcessContent|PreserveElements|PreserveAttributes|Requires)$/u;

/** Each declaration of a text: the prefix, "" for the default, and the namespace. */
function* declarationsIn(text: string): Generator<readonly [string, string]> {
  for (let at = text.indexOf("xmlns"); at >= 0; at = text.indexOf("xmlns", at + 5)) {
    DECLARED.lastIndex = at;
    const m = DECLARED.exec(text);
    if (m !== null) yield [m[1] ?? "", decodeAttribute(m[2] ?? m[3] ?? "")];
  }
}

/** Whether a text is a Word part that has a prefix otherwise than Office, by its declarations alone. */
export function namedOtherwise(text: string): boolean {
  const m = ROOT.exec(text);
  const own = [...declarationsIn(m?.[2] ?? "")].find(([prefix]) => prefix === (m?.[1] ?? ""));
  return own !== undefined && ROOTS.test(OFFICE_PREFIXES.get(own[1]) ?? "") && declaresOtherwise(text);
}

/** Whether a declaration in the text binds a prefix otherwise than Office does. */
export function declaresOtherwise(text: string): boolean {
  for (const [prefix, uri] of declarationsIn(text)) {
    const office = OFFICE_PREFIXES.get(uri);
    if (office === undefined ? OFFICE.has(prefix) : office !== prefix) return true;
  }
  return false;
}

/** The prefix a declaration is read under: Office's, or its own, a new one where Office has it for another namespace. */
function readingOf(text: string): (prefix: string, uri: string) => string {
  const taken = new Set([...OFFICE, ...[...declarationsIn(text)].map(([prefix]) => prefix)]);
  const made = new Map<string, string>();
  let k = 0;
  return (prefix, uri) => {
    const office = OFFICE_PREFIXES.get(uri);
    if (office !== undefined || !OFFICE.has(prefix)) return office ?? prefix;
    const had = made.get(`${prefix} ${uri}`);
    if (had !== undefined) return had;
    do k++;
    while (taken.has(`${prefix}_${k}`));
    const name = `${prefix}_${k}`;
    made.set(`${prefix} ${uri}`, name);
    return name;
  };
}

type Scope = ReadonlyMap<string, string>;
const qualified = (prefix: string, local: string): string => (prefix === "" ? local : `${prefix}:${local}`);
const declares = (a: XmlAttribute): boolean => a.name === "xmlns" || a.name.startsWith("xmlns:");
const declaredBy = (a: XmlAttribute): string => (a.name === "xmlns" ? "" : a.name.slice(6));

/** An element's attributes under the prefixes of its scope; a second declaration of one goes. */
function attributeSplices(t: XmlTokens, attributes: readonly XmlAttribute[], scope: Scope): XmlSplice[] {
  const out: XmlSplice[] = [];
  const seen = new Set<string>();
  for (const a of attributes) {
    const from = t.source.lastIndexOf(a.name, a.valueStart - 2);
    if (declares(a)) {
      const to = scope.get(declaredBy(a)) ?? "";
      if (seen.has(to)) out.push({ from: from - 1, to: a.valueEnd + 1, text: "" });
      else if (to !== declaredBy(a))
        out.push({ from, to: from + a.name.length, text: to === "" ? "xmlns" : `xmlns:${to}` });
      seen.add(to);
      continue;
    }
    const prefix = prefixOf(a.name);
    const to = prefix === "" ? "" : (scope.get(prefix) ?? prefix);
    if (to !== prefix) out.push({ from, to: from + prefix.length, text: to });
    if (!LISTS.test(localName(a.name))) continue;
    const listed = a.raw.replaceAll(/[^\s:]+(?::[^\s:]*)?/gu, (item) => {
      const [p = "", ...local] = item.split(":");
      return [scope.get(p) ?? p, ...local].join(":");
    });
    if (listed !== a.raw) out.push({ from: a.valueStart, to: a.valueEnd, text: listed });
  }
  return out;
}

/** The part's text with each prefix of a namespace Office has one for as Office writes it. */
export function underWordNames(t: XmlTokens): string {
  const readAs = readingOf(t.source);
  const out: XmlSplice[] = [];
  const stack: Scope[] = [];
  let scope: Scope = new Map();
  for (let i = 0; i < t.count; i++) {
    const kind = t.kind[i];
    if (kind !== TOKEN.start && kind !== TOKEN.empty && kind !== TOKEN.end) continue;
    const outer = scope;
    const attributes = kind === TOKEN.end ? [] : attributesOf(t, i);
    const own = attributes.filter(declares);
    if (own.length > 0) {
      const inner = new Map(outer);
      for (const a of own) inner.set(declaredBy(a), readAs(declaredBy(a), decodeAttribute(a.raw)));
      scope = inner;
    }
    const name = tagName(t, i);
    const to = scope.get(prefixOf(name)) ?? prefixOf(name);
    const at = (t.start[i] ?? 0) + (kind === TOKEN.end ? 2 : 1);
    if (to !== prefixOf(name))
      out.push({ from: at, to: at + name.length, text: qualified(to, localName(name)) });
    out.push(...attributeSplices(t, attributes, scope));
    if (kind === TOKEN.start) stack.push(outer);
    else scope = kind === TOKEN.end ? (stack.pop() ?? new Map()) : outer;
  }
  return spliceXml(t.source, out);
}
