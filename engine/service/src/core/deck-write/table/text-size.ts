// A table cell's text at one size, as PowerPoint writes a table whose text was set to one size: the a:rPr of every
// run, line break and field and the a:endParaRPr of every paragraph state its sz (ECMA-376 Part 1, 21.1.2.3.9 and
// 21.1.2.2.3), each made where the cell has none, so an empty cell's line is as tall as a written one's.
import { A } from "../../pml/xml.ts";
import { attributesOf, localName, namespaceOf, tagName } from "../../xml/access.ts";
import { spliceXml, type XmlSplice } from "../../xml/patch.ts";
import { TOKEN, tokenizeXml, type XmlTokens } from "../../xml/tokenize.ts";
import { newEl, readEl, RPR_ATTRS, withAttr, writeEl, type El } from "../el.ts";

/** The elements whose first child is the a:rPr that sizes them. */
const SIZED = new Set(["r", "br", "fld"]);

const isTag = (t: XmlTokens, i: number): boolean =>
  t.kind[i] === TOKEN.start || t.kind[i] === TOKEN.empty;
const isA = (t: XmlTokens, i: number, local: string): boolean =>
  localName(tagName(t, i)) === local && namespaceOf(t, i) === A;

/** The child of element i named `local` in DrawingML, or -1. */
function childNamed(t: XmlTokens, i: number, local: string): number {
  for (let k = i + 1; k < t.count && k !== t.pair[i]; k++)
    if (t.parent[k] === i && isTag(t, k) && isA(t, k, local)) return k;
  return -1;
}

/** Element i with `inner` put first (`at` "first") or last among its children. */
function holding(t: XmlTokens, i: number, inner: string, at: "first" | "last"): XmlSplice {
  const [from, next] = [t.start[i] ?? 0, t.start[i + 1] ?? 0];
  if (t.kind[i] === TOKEN.empty) {
    const tag = t.source.slice(from, next).replace(/\s*\/>$/u, ">");
    return { from, to: next, text: `${tag}${inner}</${tagName(t, i)}>` };
  }
  const to = at === "first" ? next : (t.start[t.pair[i] ?? 0] ?? 0);
  return { from: to, to, text: inner };
}

/** The namespace declarations in scope at element i of a part, as written, the nearest of each prefix. */
export function declarationsAt(t: XmlTokens, i: number): string {
  const seen = new Map<string, string>();
  for (let k = i; k >= 0; k = t.parent[k] ?? -1)
    for (const x of attributesOf(t, k))
      if ((x.name === "xmlns" || x.name.startsWith("xmlns:")) && !seen.has(x.name))
        seen.set(x.name, x.raw);
  return [...seen].map(([n, v]) => ` ${n}="${v}"`).join("");
}

/**
 * The a:tc's XML with every run's, break's and field's a:rPr and every paragraph's a:endParaRPr at `pt` points,
 * their other attributes and children as written. `a` is the slide's DrawingML prefix with its colon, "" for the
 * default namespace; `declarations` those in scope at the table (declarationsAt).
 */
export function cellAtSize(xml: string, a: string, declarations: string, pt: number): string {
  const sz = String(Math.round(pt * 100));
  const open = `<cell${declarations}>`;
  const read = tokenizeXml(`${open}${xml}</cell>`);
  if (!read.ok) throw new RangeError(`a table cell does not read: ${read.fault.detail}`);
  const t = read.tokens;
  const sized = (el: El): string => writeEl(withAttr(el, "sz", sz, RPR_ATTRS));
  const out: XmlSplice[] = [];
  for (let i = 0; i < t.count; i++) {
    if (!isTag(t, i) || namespaceOf(t, i) !== A) continue;
    const name = localName(tagName(t, i));
    const local = SIZED.has(name) ? "rPr" : name === "p" ? "endParaRPr" : null;
    if (local === null) continue;
    const own = childNamed(t, i, local);
    if (own < 0) {
      out.push(holding(t, i, sized(newEl(`${a}${local}`)), local === "rPr" ? "first" : "last"));
      continue;
    }
    const to = t.start[(t.pair[own] ?? own) + 1] ?? 0;
    out.push({ from: t.start[own] ?? 0, to, text: sized(readEl(t, own)) });
  }
  return spliceXml(t.source, out).slice(open.length, -"</cell>".length);
}
