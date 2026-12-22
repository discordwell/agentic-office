// A property on all of a table cell's text, as PowerPoint writes a cell whose text was set whole: the a:rPr of every
// run, line break and field and the a:endParaRPr of every paragraph state it (ECMA-376 Part 1, 21.1.2.3.9 and
// 21.1.2.2.3), each made where the cell has none. Its size is one (sz), so an empty cell's line is as tall as a
// written one's; its colour another (cell-colours.ts).
import { A } from "../../pml/xml.ts";
import { attributesOf, localName, namespaceOf, tagName } from "../../xml/access.ts";
import { spliceXml, type XmlSplice } from "../../xml/patch.ts";
import { TOKEN, tokenizeXml, type XmlTokens } from "../../xml/tokenize.ts";
import { attrOf, newEl, readEl, RPR_ATTRS, withAttr, writeEl, type El } from "../el.ts";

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
 * An a:tc's XML with the splices `edits` finds in its tokens. `declarations` are the namespaces in scope at the table
 * (declarationsAt).
 */
export function cellEdited(
  xml: string,
  declarations: string,
  edits: (t: XmlTokens) => readonly XmlSplice[],
): string {
  const open = `<cell${declarations}>`;
  const read = tokenizeXml(`${open}${xml}</cell>`);
  if (!read.ok) throw new RangeError(`a table cell does not read: ${read.fault.detail}`);
  const t = read.tokens;
  return spliceXml(t.source, [...edits(t)]).slice(open.length, -"</cell>".length);
}

/**
 * Every run's, break's and field's a:rPr and every paragraph's a:endParaRPr of a cell's tokens as `set` gives it, one
 * made where there is none and `set` puts something in it. `a` is the slide's DrawingML prefix with its colon, "" for
 * the default namespace.
 */
export function onText(t: XmlTokens, a: string, set: (el: El) => El): XmlSplice[] {
  const out: XmlSplice[] = [];
  for (let i = 0; i < t.count; i++) {
    if (!isTag(t, i) || namespaceOf(t, i) !== A) continue;
    const name = localName(tagName(t, i));
    const local = SIZED.has(name) ? "rPr" : name === "p" ? "endParaRPr" : null;
    if (local === null) continue;
    const own = childNamed(t, i, local);
    if (own < 0) {
      const made = set(newEl(`${a}${local}`));
      if (made.attrs.length + made.kids.length === 0) continue;
      out.push(holding(t, i, writeEl(made), local === "rPr" ? "first" : "last"));
      continue;
    }
    const to = t.start[(t.pair[own] ?? own) + 1] ?? 0;
    out.push({ from: t.start[own] ?? 0, to, text: writeEl(set(readEl(t, own))) });
  }
  return out;
}

/**
 * The a:tc's XML with all its text at the points `size` gives for the size it states, null for none, the other
 * attributes and children of its properties as written.
 */
export function cellAtSize(
  xml: string,
  a: string,
  declarations: string,
  size: (stated: number | null) => number,
): string {
  const sized = (el: El): El => {
    const sz = attrOf(el, "sz");
    const pt = size(sz === undefined ? null : Number(sz) / 100);
    return withAttr(el, "sz", String(Math.round(pt * 100)), RPR_ATTRS);
  };
  return cellEdited(xml, declarations, (t) => onText(t, a, sized));
}
