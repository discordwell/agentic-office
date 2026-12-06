// A text block's formatting as the compare sees it: its paragraph properties and, character by character, the run
// properties and link target of the text it shows in the accepted view. Two blocks with one fingerprint look alike.
// Revision markup, a pending format change's old properties, rsids and attribute order do not count.
import { decodeAttribute } from "../xml/index.ts";
import { attributesOf, TOKEN } from "../xml/index.ts";
import { removes } from "../revisions/read/shape.ts";
import { child, children, type Named, type Piece, type WPara } from "../wml/index.ts";

/** Elements that record a revision or a section, not how the block looks. */
const NOT_FORMAT = new Set([
  "w:ins",
  "w:del",
  "w:moveFrom",
  "w:moveTo",
  "w:rPrChange",
  "w:pPrChange",
  "w:sectPr",
]);
const RSID = /^w:rsid/u;
const PROPERTIES = new Set(["w:pPr", "w:rPr"]);

function attributes(n: Named, el: number): string {
  const scope = n.scope[el];
  return attributesOf(n.t, el)
    .flatMap((a) => {
      if (a.name === "xmlns" || a.name.startsWith("xmlns:")) return [];
      const colon = a.name.indexOf(":");
      const prefix = colon === -1 ? "" : (scope?.get(a.name.slice(0, colon)) ?? "?");
      const name = colon === -1 ? a.name : `${prefix}:${a.name.slice(colon + 1)}`;
      return RSID.test(name) ? [] : [`${name}=${decodeAttribute(a.raw)}`];
    })
    .sort()
    .join(" ");
}

/** An element in a form that ignores attribute order and its own revision markup; "" for -1. */
export function canonical(n: Named, el: number): string {
  if (el < 0) return "";
  const name = n.name[el] ?? "";
  const kids = n.t.kind[el] === TOKEN.start ? children(n, el) : [];
  const inner = kids
    .filter((c) => !NOT_FORMAT.has(n.name[c] ?? ""))
    .map((c) => canonical(n, c))
    .join("");
  const attrs = attributes(n, el);
  // A properties element that held only revision markup says nothing: a paragraph mark marked inserted is unformatted.
  if (PROPERTIES.has(name) && inner === "" && attrs === "") return "";
  return `<${name} ${attrs}>${inner}</>`;
}

interface Segment {
  readonly props: string;
  text: string;
}

function runProps(n: Named, run: number, link: string): string {
  const rPr = n.name[run] === "w:r" ? child(n, run, "w:rPr") : -1;
  return `${link}|${canonical(n, rPr)}`;
}

function walk(n: Named, pieces: readonly Piece[], link: string, out: Segment[]): void {
  const push = (props: string, text: string): void => {
    const last = out.at(-1);
    if (last?.props === props) last.text += text;
    else out.push({ props, text });
  };
  for (const p of pieces) {
    switch (p.k) {
      case "mark":
        break;
      case "link":
        walk(n, p.children, p.target, out);
        break;
      case "control":
        walk(n, p.children, link, out);
        break;
      case "field":
        if (!removes(p.revs)) walk(n, p.result, link, out);
        break;
      case "text":
        if (!removes(p.revs)) push(runProps(n, p.run, link), p.text);
        break;
      case "tab":
      case "break":
      case "object":
        if (!removes(p.revs))
          push(runProps(n, p.run, link), p.k === "tab" ? "⇥" : p.k === "break" ? "↵" : "⟦⟧");
    }
  }
}

/**
 * The fingerprint of a paragraph's formatting in its story's markup. With `withText`, which run properties each
 * character has; without, the order of the run properties only, for two blocks whose words differ.
 */
export function formatOf(n: Named, para: WPara, withText: boolean): string {
  const segments: Segment[] = [];
  walk(n, para.pieces, "", segments);
  const pPr = canonical(n, child(n, para.at, "w:pPr"));
  const runs = withText
    ? segments.map((s) => `${s.props}\u0002${s.text}`)
    : segments.map((s) => s.props);
  return `${pPr}\u0001${runs.join("\u0003")}`;
}
