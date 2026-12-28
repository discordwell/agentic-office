// A content control given words, a choice, a day or a tick: what it shows, in the look of what it showed or of its own
// text, and what it keeps beside it, its hint gone. Its marks for comments and bookmarks stay.
import { tickedControl } from "../constructs/write-check.ts";
import { fullDate, lastValue, placeholderGone, valueProps } from "../constructs/write-fill.ts";
import { wAt } from "../revisions/write/xml.ts";
import { child, children, type Named } from "../wml/index.ts";
import { elementRange, TOKEN, tagName, tokenText, type XmlSplice } from "../xml/index.ts";
import type { Place } from "./places.ts";
import { contentOf } from "./put.ts";
import type { Shown } from "./shown.ts";
import { atomsIn } from "./words.ts";

const KEPT = new Set(["w:bookmarkStart", "w:bookmarkEnd", "w:commentRangeStart", "w:commentRangeEnd"]);

const sourceOf = (n: Named, el: number): string => {
  const { from, to } = elementRange(n.t, el);
  return n.t.source.slice(from, to);
};
const inner = (n: Named, el: number): { readonly from: number; readonly to: number } => ({
  from: n.t.start[el + 1] ?? 0,
  to: n.t.kind[el] === TOKEN.empty ? (n.t.start[el + 1] ?? 0) : (n.t.start[n.t.pair[el] ?? el] ?? 0),
});

/** `el` with `xml` as all it holds. */
function holding(n: Named, el: number, xml: string): XmlSplice {
  if (n.t.kind[el] !== TOKEN.empty) return { ...inner(n, el), text: xml };
  return { ...elementRange(n.t, el), text: `${tokenText(n.t, el).replace(/\s*\/>$/u, ">")}${xml}</${tagName(n.t, el)}>` };
}

/** The look of the words: that of those it showed, or the control's own where it showed its hint. */
function lookOf(n: Named, p: Extract<Place, { k: "control" }>): string {
  const own = p.props.pr < 0 ? -1 : child(n, p.props.pr, "w:rPr");
  if (p.props.placeholder && own >= 0) return sourceOf(n, own);
  const run = atomsIn(n, p.props.content).find((a) => a.kind === "text")?.run;
  return run === undefined ? (own < 0 ? "" : sourceOf(n, own)) : valueProps(n, run);
}

/** The paragraph properties of a further line, which ends no section. */
function propsOf(n: Named, p: number): string {
  const pPr = child(n, p, "w:pPr");
  if (pPr < 0) return "";
  const own = sourceOf(n, pPr);
  const sect = child(n, pPr, "w:sectPr");
  return sect < 0 ? own : own.replace(sourceOf(n, sect), "");
}

/** Splices, or null for a control that holds more than words: a row, a table. */
export function controlSplices(n: Named, p: Extract<Place, { k: "control" }>, shown: Shown): XmlSplice[] | null {
  const { props } = p;
  if (props.kind === "checkbox") {
    const texts = atomsIn(n, props.content).filter((a) => a.kind === "text");
    return tickedControl(n, props, texts.map((a) => a.el), shown.text === "1");
  }
  if (props.content < 0) return null;
  const w = wAt(n.t, props.content);
  const rPr = lookOf(n, p);
  const run = (words: string): string => (words === "" ? "" : `<${w.el("r")}>${rPr}${contentOf(w, words)}</${w.el("r")}>`);
  const beside = [...placeholderGone(n, props), ...fullDate(n, props, shown.full), ...lastValue(n, props, shown.text)];
  const kids = children(n, props.content);
  const cell = kids.find((c) => n.name[c] === "w:tc");
  const holder = cell ?? props.content;
  const blocks = cell === undefined ? kids : children(n, cell);
  if (blocks.some((c) => n.name[c] === "w:tr" || n.name[c] === "w:tbl")) return null;
  const [first, ...rest] = blocks.filter((c) => n.name[c] === "w:p");
  if (first === undefined) {
    const kept = kids.filter((c) => KEPT.has(n.name[c] ?? "")).map((c) => sourceOf(n, c));
    const [before, after] = [kept.filter((x) => !/End\b/u.test(x.slice(0, 40))), kept.filter((x) => /End\b/u.test(x.slice(0, 40)))];
    const words = run(shown.text);
    // Round a whole paragraph a control holds paragraphs, and none is there yet.
    const xml = p.para < 0 ? `<${w.el("p")}>${words}</${w.el("p")}>` : words;
    return [...beside, holding(n, holder, `${before.join("")}${xml}${after.join("")}`)];
  }
  const lines = props.kind === "plain_text" ? [shown.text] : shown.text.replace(/\r\n?/gu, "\n").split("\n");
  const kept = children(n, first).filter((c) => KEPT.has(n.name[c] ?? ""));
  const pPr = child(n, first, "w:pPr");
  const own = `${pPr < 0 ? "" : sourceOf(n, pPr)}${kept.map((c) => sourceOf(n, c)).join("")}${run(lines[0] ?? "")}`;
  const more = lines.slice(1).map((line) => `<${w.el("p")}>${propsOf(n, first)}${run(line)}</${w.el("p")}>`);
  const { to } = elementRange(n.t, first);
  const one = holding(n, first, own);
  const firstSplices: XmlSplice[] = one.to === to ? [{ ...one, text: one.text + more.join("") }] : [one, { from: to, to, text: more.join("") }];
  return [...beside, ...firstSplices, ...rest.map((c) => ({ ...elementRange(n.t, c), text: "" }))];
}
