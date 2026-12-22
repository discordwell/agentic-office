// A Word part whose elements stand with no prefix, WordprocessingML being its default namespace, is read with one.
// Its attributes are of a namespace too, and a default namespace never reaches an attribute (Namespaces in XML 6.2),
// so markup written into such a part by the elements' own prefix would give w:val as a bare val, which no reader
// takes. The part means the same either way, and one no edit touches keeps its bytes.
import {
  attributesOf,
  decodeAttribute,
  spliceXml,
  tagName,
  TOKEN,
  type XmlSplice,
  type XmlTokens,
} from "../xml/index.ts";

const WORD = new Set([
  "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
  "http://purl.oclc.org/ooxml/wordprocessingml/main",
]);
/** The root's start tag, past a declaration, comments and instructions, where its name has no prefix. */
const BARE_ROOT = /^(?:\s|<\?[\s\S]*?\?>|<!--[\s\S]*?-->|\uFEFF)*<[^\s:/>!?]+(?=[\s/>])([^>]*)>/u;
const DEFAULT = /\sxmlns\s*=\s*(?:"([^"]*)"|'([^']*)')/u;

/** Whether the part's root is a WordprocessingML element with no prefix, by its first tag alone. */
export function bareWord(text: string): boolean {
  const m = DEFAULT.exec(BARE_ROOT.exec(text)?.[1] ?? "");
  return m !== null && WORD.has(decodeAttribute(m[1] ?? m[2] ?? ""));
}

/** A prefix for WordprocessingML everywhere in the part: the root's own where nothing binds it again, else a new one. */
function prefixFor(t: XmlTokens, uri: string): { readonly prefix: string; readonly declared: boolean } {
  const bound = new Map<string, number>();
  for (const m of t.source.matchAll(/\sxmlns:([^\s=]+)\s*=/gu))
    bound.set(m[1] ?? "", (bound.get(m[1] ?? "") ?? 0) + 1);
  for (const a of attributesOf(t, t.root)) {
    const prefix = a.name.startsWith("xmlns:") ? a.name.slice(6) : "";
    if (bound.get(prefix) === 1 && decodeAttribute(a.raw) === uri) return { prefix, declared: true };
  }
  let prefix = "w";
  for (let k = 1; bound.has(prefix); k++) prefix = `w${k}`;
  return { prefix, declared: false };
}

/** The part's text with a prefix on each WordprocessingML element that has none. */
export function withWordPrefix(t: XmlTokens): string {
  const defaultOf = (i: number, outer: string): string => {
    if (!t.source.slice(t.nameEnd[i], t.start[i + 1]).includes("xmlns")) return outer;
    const own = attributesOf(t, i).find((a) => a.name === "xmlns");
    return own === undefined ? outer : decodeAttribute(own.raw);
  };
  const { prefix, declared } = prefixFor(t, defaultOf(t.root, ""));
  const splices: XmlSplice[] = [];
  const open: string[] = [];
  let names = "";
  for (let i = 0; i < t.count; i++) {
    const kind = t.kind[i];
    if (kind !== TOKEN.start && kind !== TOKEN.empty && kind !== TOKEN.end) continue;
    const mine = kind === TOKEN.end ? names : defaultOf(i, names);
    const at = (t.start[i] ?? 0) + (kind === TOKEN.end ? 2 : 1);
    if (WORD.has(mine) && !tagName(t, i).includes(":"))
      splices.push({ from: at, to: at, text: `${prefix}:` });
    if (i === t.root && !declared) {
      const end = t.nameEnd[i] ?? at;
      splices.push({ from: end, to: end, text: ` xmlns:${prefix}="${mine}"` });
    }
    if (kind === TOKEN.start) {
      open.push(names);
      names = mine;
    } else if (kind === TOKEN.end) names = open.pop() ?? "";
  }
  return spliceXml(t.source, splices);
}
