// A content control given words, a choice, a day or a tick: what it shows, in the look of what it showed or of its own
// text, and what it keeps beside it, its hint gone. Its marks for comments and bookmarks stay.
import { tickedControl } from "../constructs/write-check.ts";
import { fullDate, lastValue, placeholderGone, valueProps } from "../constructs/write-fill.ts";
import { wAt } from "../revisions/write/xml.ts";
import type { StyleSheet } from "../styles/index.ts";
import { attr, child, children, type Named } from "../wml/index.ts";
import { elementRange, TOKEN, tagName, tokenText, type XmlSplice } from "../xml/index.ts";
import type { Place } from "./places.ts";
import { contentOf } from "./put.ts";
import type { Shown } from "./shown.ts";
import { atomsIn } from "./words.ts";

const MARKS = new Set(["w:bookmarkStart", "w:bookmarkEnd", "w:commentRangeStart", "w:commentRangeEnd"]);
/** The marks of bookmarks and comments among a control's words, and the run that holds a comment's own. */
const stays = (n: Named, c: number): boolean => MARKS.has(n.name[c] ?? "") || (n.name[c] === "w:r" && children(n, c).some((x) => n.name[x] === "w:commentReference"));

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
function lookOf(sheet: StyleSheet, n: Named, p: Extract<Place, { k: "control" }>): string {
  const own = p.props.pr < 0 ? -1 : child(n, p.props.pr, "w:rPr");
  if (p.props.placeholder && own >= 0) return sourceOf(n, own);
  const run = atomsIn(n, p.props.content).find((a) => a.kind === "text")?.run;
  return run === undefined ? (own < 0 ? "" : sourceOf(n, own)) : valueProps(sheet, n, run);
}

/** The paragraph properties of a further line, which ends no section. */
function propsOf(n: Named, p: number): string {
  const pPr = child(n, p, "w:pPr");
  if (pPr < 0) return "";
  const own = sourceOf(n, pPr);
  const sect = child(n, pPr, "w:sectPr");
  return sect < 0 ? own : own.replace(sourceOf(n, sect), "");
}

/** The sign of a box's state where the control draws it as a symbol of a font. */
function symbolOf(n: Named, pr: number, el: number, ticked: boolean): XmlSplice {
  const state = child(n, child(n, pr, "w14:checkbox"), ticked ? "w14:checkedState" : "w14:uncheckedState");
  const w = wAt(n.t, el);
  const font = (state < 0 ? undefined : attr(n, state, "w14", "font")) ?? "MS Gothic";
  const code = ((state < 0 ? undefined : attr(n, state, "w14", "val")) ?? (ticked ? "2612" : "2610")).padStart(4, "0");
  // A symbol font's own signs stand from F000 on (17.3.3.30).
  const sign = code.startsWith("00") ? `F0${code.slice(2)}` : code;
  return { ...elementRange(n.t, el), text: `<${w.el("sym")}${w.attrs({ font, char: sign })}/>` };
}

/** Splices, or null for a control that holds more than words: a row, a table. */
export function controlSplices(sheet: StyleSheet, n: Named, p: Extract<Place, { k: "control" }>, shown: Shown): XmlSplice[] | null {
  const { props } = p;
  if (props.kind === "checkbox") {
    const atoms = atomsIn(n, props.content);
    const texts = atoms.filter((a) => a.kind === "text").map((a) => a.el);
    const symbol = texts.length > 0 ? undefined : atoms.find((a) => n.name[a.el] === "w:sym");
    const ticked = shown.text === "1";
    return [...tickedControl(n, props, texts, ticked), ...(symbol === undefined ? [] : [symbolOf(n, props.pr, symbol.el, ticked)])];
  }
  if (props.content < 0) return null;
  const w = wAt(n.t, props.content);
  const rPr = lookOf(sheet, n, p);
  const run = (words: string): string => (words === "" ? "" : `<${w.el("r")}>${rPr}${contentOf(w, words)}</${w.el("r")}>`);
  const beside = [...placeholderGone(n, props), ...fullDate(n, props, shown.full), ...lastValue(n, props, shown.text)];
  const kids = children(n, props.content);
  const cell = kids.find((c) => n.name[c] === "w:tc");
  const holder = cell ?? props.content;
  const blocks = cell === undefined ? kids : children(n, cell);
  if (blocks.some((c) => n.name[c] === "w:tr" || n.name[c] === "w:tbl")) return null;
  const [first, ...rest] = blocks.filter((c) => n.name[c] === "w:p");
  if (first === undefined) {
    const kept = kids.filter((c) => stays(n, c)).map((c) => sourceOf(n, c));
    const opens = (x: string): boolean => /^<(?:[\w.-]+:)?\w+Start\b/u.test(x);
    const [before, after] = [kept.filter(opens), kept.filter((x) => !opens(x))];
    const words = run(shown.text);
    // Round a whole paragraph a control holds paragraphs, and none is there yet.
    const xml = p.para < 0 ? `<${w.el("p")}>${words}</${w.el("p")}>` : words;
    return [...beside, holding(n, holder, `${before.join("")}${xml}${after.join("")}`)];
  }
  const lines = props.kind === "plain_text" ? [shown.text] : shown.text.replace(/\r\n?/gu, "\n").split("\n");
  const kept = children(n, first).filter((c) => stays(n, c));
  const pPr = child(n, first, "w:pPr");
  const [before, after] = [kept.filter((c) => (n.name[c] ?? "").endsWith("Start")), kept.filter((c) => !(n.name[c] ?? "").endsWith("Start"))].map((all) => all.map((c) => sourceOf(n, c)).join(""));
  const own = `${pPr < 0 ? "" : sourceOf(n, pPr)}${before ?? ""}${run(lines[0] ?? "")}${after ?? ""}`;
  const more = lines.slice(1).map((line) => `<${w.el("p")}>${propsOf(n, first)}${run(line)}</${w.el("p")}>`);
  const { to } = elementRange(n.t, first);
  const one = holding(n, first, own);
  const firstSplices: XmlSplice[] = one.to === to ? [{ ...one, text: one.text + more.join("") }] : [one, { from: to, to, text: more.join("") }];
  return [...beside, ...firstSplices, ...rest.map((c) => ({ ...elementRange(n.t, c), text: "" }))];
}
