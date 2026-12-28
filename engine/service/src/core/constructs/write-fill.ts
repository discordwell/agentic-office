// A FillPlan written. An inline control's text or placeholder is a tracked deletion and the value a tracked
// insertion in its first run's properties, less the placeholder style; w:showingPlcHdr goes. A complex merge field's
// runs are deleted whole and the value inserted after them. A block control's paragraphs are deleted and the new
// ones inserted after the last, as doc.delete and doc.insert write a block that ends its container.
import type { OpId, PartName } from "@agentic-office/types";
import { layoutOf, type CharSeg, type Layout, type TextSeg } from "../ops/layout.ts";
import { atomToken, quote } from "../projection/coverage.ts";
import { deletedRuns, newParagraphs, ownInserted } from "../revisions/write/index.ts";
import { rewriteRun, type RunWork } from "../revisions/write/runs.ts";
import { closeRevision, newRun, openRevision, wAt, type W } from "../revisions/write/xml.ts";
import {
  child,
  children,
  holderOf,
  wVal,
  type ControlProps,
  type Named,
  type WPara,
} from "../wml/index.ts";
import { partXml, propertiesPart } from "../opc/index.ts";
import {
  attributesOf,
  childElements,
  elementRange,
  escapeAttribute,
  escapeText,
  localName,
  tagName,
  TOKEN,
  tokenText,
  type XmlSplice,
} from "../xml/index.ts";
import type { FillItem, FillPlan } from "./fill.ts";
import type { ParagraphLike } from "../revisions/write/blocks.ts";
import type { StyleSheet } from "../styles/index.ts";
import type { ConstructState } from "./host.ts";
import { olderSplices } from "./write-older.ts";

/** The style of a hint, whatever the file's language calls its id: Word's Placeholder Text. */
export const isHintStyle = (sheet: StyleSheet, id: string | null | undefined): boolean =>
  typeof id === "string" && (/PlaceholderText/u.test(id) || sheet.byId.get(id)?.name?.toLowerCase() === "placeholder text");

/** A run's properties for the value: its own, without a pending format change or the placeholder style. */
export function valueProps(sheet: StyleSheet, n: Named, run: number | undefined): string {
  const rPr = run === undefined ? -1 : child(n, run, "w:rPr");
  if (rPr < 0) return "";
  const kept = children(n, rPr).filter(
    (c) =>
      n.name[c] !== "w:rPrChange" &&
      !(n.name[c] === "w:rStyle" && isHintStyle(sheet, wVal(n, c))),
  );
  if (kept.length === 0) return "";
  const range = elementRange(n.t, rPr);
  const open = n.t.source.slice(range.from, n.t.start[rPr + 1] ?? range.from);
  const inner = kept.map((c) =>
    n.t.source.slice(elementRange(n.t, c).from, elementRange(n.t, c).to),
  );
  const close = n.t.source.slice(n.t.start[n.t.pair[rPr] ?? rPr] ?? range.to, range.to);
  return `${open}${inner.join("")}${close}`;
}

export function inserted(s: ConstructState, w: W, rPr: string, text: string): string {
  if (text === "") return "";
  const { ids, ctx } = s.host;
  return `${openRevision(w, "ins", ids, ctx.stamp)}${newRun(w, rPr, text)}${closeRevision(w, "ins")}`;
}

/** A run of words that stands struck, though the file showed others. */
function struck(s: ConstructState, w: W, rPr: string, text: string): string {
  const { ids, ctx } = s.host;
  const run = newRun(w, rPr, text).replaceAll(new RegExp(`(</?)${w.el("t")}(?=[ >/])`, "gu"), `$1${w.el("delText")}`);
  return `${openRevision(w, "del", ids, ctx.stamp)}${run}${closeRevision(w, "del")}`;
}

function placeholderGone(n: Named, props: ControlProps): XmlSplice[] {
  return props.showing < 0 ? [] : [{ ...elementRange(n.t, props.showing), text: "" }];
}

/** The control round paragraph `p` moved in round its runs, showing no placeholder. */
function movedIn(n: Named, p: number, sdt: number, props: ControlProps): XmlSplice[] {
  const t = n.t;
  const at = (token: number): number => t.start[token] ?? t.source.length;
  const range = elementRange(t, sdt);
  const open = { from: range.from, to: at(props.content + 1) };
  const close = { from: at(t.pair[props.content] ?? props.content), to: range.to };
  const gone = props.showing < 0 ? { from: open.to, to: open.to } : elementRange(t, props.showing);
  const pPr = child(n, p, "w:pPr");
  const from = pPr >= 0 ? elementRange(t, pPr).to : at(p + 1);
  const to = at(t.pair[p] ?? p);
  const head = t.source.slice(open.from, gone.from) + t.source.slice(gone.to, open.to);
  return [
    { ...open, text: "" },
    { from, to: from, text: head },
    { from: to, to, text: t.source.slice(close.from, close.to) },
    { ...close, text: "" },
  ];
}

/**
 * A date picker stores the date it shows in w:fullDate, as Word writes one picked: its value replaced, or added; taken
 * off where the control is emptied ("").
 */
export function fullDate(n: Named, props: ControlProps, full: string | null): XmlSplice[] {
  const at = props.date?.at ?? -1;
  if (full === null || at < 0) return [];
  const old = attributesOf(n.t, at).find((a) => localName(a.name) === "fullDate");
  if (full === "") {
    const tag = tokenText(n.t, at);
    const [m] = tag.matchAll(/\s+(?:[\w.-]+:)?fullDate\s*=\s*(?:"[^"]*"|'[^']*')/gu);
    const from = (n.t.start[at] ?? 0) + (m?.index ?? 0);
    return m === undefined ? [] : [{ from, to: from + m[0].length, text: "" }];
  }
  if (old !== undefined) return [{ from: old.valueStart, to: old.valueEnd, text: full }];
  const end = n.t.nameEnd[at] ?? 0;
  return [{ from: end, to: end, text: ` ${wAt(n.t, at).el("fullDate")}="${full}"` }];
}

/** The value a list last had chosen, where the control keeps it (w:lastValue): the one of the item now shown. */
function lastValue(n: Named, props: ControlProps, text: string): XmlSplice[] {
  const item = props.items.find((i) => i.display === text);
  const lists = props.pr < 0 ? [] : ["w:dropDownList", "w:comboBox"].map((x) => child(n, props.pr, x));
  const old = lists
    .flatMap((el) => (el < 0 ? [] : attributesOf(n.t, el)))
    .find((a) => localName(a.name) === "lastValue");
  return old === undefined
    ? []
    : [{ from: old.valueStart, to: old.valueEnd, text: escapeAttribute(item?.value ?? text, '"') }];
}

/** The match range of an atom in its paragraph's layout, by its first element. */
export function atomRange(
  s: ConstructState,
  n: Named,
  para: WPara,
  first: number,
): { from: number; to: number } | null {
  const layout = layoutOf(para, s.host.wdoc, (el) => n.name[el] === "w:t");
  const seg = layout?.segments.find((x) => x.k === "atom" && x.first === first);
  return seg === undefined ? null : { from: seg.from, to: seg.to };
}

const shownIn = (layout: Layout): (TextSeg | CharSeg)[] =>
  layout.segments.filter((x): x is TextSeg | CharSeg => x.k === "text" || x.k === "char");

/** All a layout shows deleted, and `xml` put after the last of it; empty where it shows nothing. */
export function replaceShown(
  s: ConstructState,
  n: Named,
  w: W,
  layout: Layout,
  rPr: string,
  words: string,
  held?: string,
): XmlSplice[] {
  const shown = shownIn(layout);
  const segs = new Map(shown.map((x) => [x.leaf.el, x]));
  const works = new Map<number, RunWork>();
  // In the author's own pending insertion the words change with no mark of their own, as in a line's words.
  const end = shown.at(-1)?.leaf.run ?? -1;
  const own = end >= 0 && ownInserted(n, end, s.host.ctx.stamp) ? n.t.parent[end] : undefined;
  const strikes = held !== undefined && own === undefined;
  const xml = `${strikes ? struck(s, w, rPr, held) : ""}${own === undefined ? inserted(s, w, rPr, words) : newRun(w, rPr, words)}`;
  for (const x of shown) {
    const drop = strikes || (own !== undefined && n.t.parent[x.leaf.run] === own);
    const work = works.get(x.leaf.run) ?? { run: x.leaf.run, dels: [], inserts: [], ...(drop ? { drop } : {}) };
    work.dels.push({ from: x.from, to: x.to });
    works.set(x.leaf.run, work);
  }
  const last = shown.at(-1);
  if (last !== undefined && xml !== "")
    works.get(last.leaf.run)?.inserts.push({ at: last.to, side: "after", xml });
  return [...works.values()].map((work) => ({
    ...elementRange(n.t, work.run),
    text: rewriteRun(n, w, work, segs, s.host.ids, s.host.ctx.stamp),
  }));
}

/** `xml` as the first content of `el`, a w:p after its properties; a self-closed one opened round it. */
function intoEmpty(n: Named, el: number, w: W, name: "p" | "sdtContent", xml: string): XmlSplice {
  if (n.t.kind[el] === TOKEN.empty) {
    const open = `${tokenText(n.t, el).slice(0, -2).trimEnd()}>`;
    return { ...elementRange(n.t, el), text: `${open}${xml}</${w.el(name)}>` };
  }
  const pPr = name === "p" ? child(n, el, "w:pPr") : -1;
  const at = pPr >= 0 ? elementRange(n.t, pPr).to : (n.t.start[el + 1] ?? 0);
  return { from: at, to: at, text: xml };
}

/** The look its maker gave a control for the words typed over its hint (w:sdtPr's w:rPr, 17.5.2.27); null for none. */
export function ownLook(n: Named, props: ControlProps): string | null {
  const rPr = props.placeholder ? child(n, props.pr, "w:rPr") : -1;
  if (rPr < 0) return null;
  const { from, to } = elementRange(n.t, rPr);
  return n.t.source.slice(from, to);
}

type InlineItem = Extract<FillItem, { k: "inline" }>;

/** An inline control's fill, without what its line then reads; `tail`: a run after the words where it held nothing. `dress`: the words' look from that of those they replace. */
export function inlineSplices(s: ConstructState, item: InlineItem, tail = "", dress: (rPr: string) => string = (x) => x): XmlSplice[] {
  const out: XmlSplice[] = [];
  const { n, layout, slot } = item;
  const props = slot.control.props;
  const w = wAt(n.t, props.content < 0 ? slot.control.at : props.content);
  // An emptied control has a run without words, in the look of those it held (fields/write.ts).
  const bare = props.content < 0 ? -1 : n.name.findIndex((x, i) => i > props.content && i < (n.t.pair[props.content] ?? 0) && x === "w:r");
  const run = shownIn(layout)[0]?.leaf.run ?? (bare >= 0 ? bare : props.pr < 0 ? undefined : props.pr);
  const look = dress(ownLook(n, props) ?? valueProps(s.host.wdoc.sheet, n, run));
  const xml = inserted(s, w, look, item.text);
  const held = holderOf(slot.para) === slot.control;
  const replaced = replaceShown(s, n, w, layout, look, item.text, item.held);
  if (replaced.length > 0) out.push(...replaced);
  else if (xml !== "")
    out.push(intoEmpty(n, held ? slot.para.at : props.content, w, held ? "p" : "sdtContent", `${xml}${tail}`));
  // Rich text with no prompt of its own reads as a field only while it shows one (wml/held.ts): among the paragraph's
  // runs it stays one.
  const moves = held && props.kind === "rich_text" && !props.prompt && replaced.length > 0;
  out.push(
    ...(moves ? movedIn(n, slot.para.at, slot.control.at, props) : placeholderGone(n, props)),
    ...fullDate(n, props, item.full),
    ...lastValue(n, props, item.text),
  );
  return out;
}

function writeInline(s: ConstructState, item: InlineItem, op: OpId, out: XmlSplice[]): void {
  const { n, slot } = item;
  out.push(...inlineSplices(s, item));
  const range = atomRange(s, n, slot.para, slot.control.at);
  if (range !== null)
    s.region(
      item.target.anchor,
      op,
      item.target.block.body.k === "text" ? item.target.block.body.text : "",
      { ...range, text: atomToken(`control ${quote(item.text)}`) },
    );
}

/** A run deleted whole: inside a w:del, its text and instruction renamed as deleted (ECMA-376 17.13.5). */
function deletedRunXml(s: ConstructState, n: Named, run: number, w: W): string {
  const t = n.t;
  const range = elementRange(t, run);
  const renames: XmlSplice[] = [];
  for (let i = run + 1; i < (t.pair[run] ?? run); i++) {
    const to =
      n.name[i] === "w:t" ? "delText" : n.name[i] === "w:instrText" ? "delInstrText" : null;
    if (to === null || (t.kind[i] !== TOKEN.start && t.kind[i] !== TOKEN.empty)) continue;
    renames.push({ from: (t.start[i] ?? 0) + 1, to: t.nameEnd[i] ?? 0, text: w.el(to) });
    if (t.kind[i] === TOKEN.start) {
      const end = t.pair[i] ?? i;
      renames.push({ from: (t.start[end] ?? 0) + 2, to: t.nameEnd[end] ?? 0, text: w.el(to) });
    }
  }
  let body = "";
  let at = range.from;
  for (const r of renames.sort((a, b) => a.from - b.from)) {
    body += t.source.slice(at, r.from) + r.text;
    at = r.to;
  }
  body += t.source.slice(at, range.to);
  return `${openRevision(w, "del", s.host.ids, s.host.ctx.stamp)}${body}${closeRevision(w, "del")}`;
}

function writeMerge(
  s: ConstructState,
  item: Extract<FillItem, { k: "merge" }>,
  op: OpId,
  out: XmlSplice[],
): void {
  const { n, slot } = item;
  const f = slot.field;
  const w = wAt(n.t, f.at);
  const parent = n.t.parent[f.at] ?? -1;
  const runs = children(n, parent).filter((c) => c >= f.at && c <= f.end && n.name[c] === "w:r");
  const resultRun = f.result.find((p) => p.k === "text");
  const rPr = valueProps(
    s.host.wdoc.sheet,
    n,
    resultRun !== undefined && resultRun.k === "text" ? resultRun.run : f.at,
  );
  for (const r of runs) out.push({ ...elementRange(n.t, r), text: deletedRunXml(s, n, r, w) });
  const after = elementRange(n.t, f.end).to;
  out.push({ from: after, to: after, text: inserted(s, w, rPr, item.text) });
  const range = atomRange(s, n, slot.para, f.at);
  if (range !== null)
    s.region(
      item.target.anchor,
      op,
      item.target.block.body.k === "text" ? item.target.block.body.text : "",
      { ...range, text: item.text },
    );
}

export function writeBlock(
  s: ConstructState,
  item: Extract<FillItem, { k: "block" }>,
  op: OpId,
  part: PartName,
  out: XmlSplice[],
  looks?: (k: number) => ParagraphLike,
): void {
  const { n, slot } = item;
  const { ids, ctx } = s.host;
  const paras = slot.sdt.blocks.flatMap((b) => (b.k === "p" ? [b.at] : []));
  const texts = item.blocks.map((b) => b.text);
  const [first, end] = [paras[0], paras.at(-1)];
  if (item.isNew === true && first !== undefined && end !== undefined) {
    out.push({
      from: elementRange(n.t, first).from,
      to: elementRange(n.t, end).to,
      text: newParagraphs(n, end, texts.map((_, k) => looks?.(k) ?? end), texts, ids, ctx.stamp),
    });
    out.push(...placeholderGone(n, slot.sdt.props));
    s.region(item.target.anchor, op, "", null);
    return;
  }
  for (const p of paras) {
    out.push(...deletedRuns(n, p, ids, ctx.stamp));
    s.host.mark(part, p, "del", op);
  }
  const last = paras.at(-1);
  if (last !== undefined) {
    s.host.mark(part, last, "ins", op);
    const at = elementRange(n.t, last).to;
    out.push({
      from: at,
      to: at,
      text: newParagraphs(
        n,
        last,
        texts.map((_, k) => looks?.(k) ?? last),
        texts,
        ids,
        ctx.stamp,
        last,
      ),
    });
  } else {
    const c = slot.sdt.props.content;
    const at = n.t.start[c + 1] ?? 0;
    out.push({
      from: at,
      to: at,
      text: newParagraphs(
        n,
        c,
        texts.map(() => null),
        texts,
        ids,
        ctx.stamp,
      ),
    });
  }
  out.push(...placeholderGone(n, slot.sdt.props));
  s.region(item.target.anchor, op, "", null);
}

/**
 * A fill of a control bound to a file property, as a header's title is, writes the property too: Word fills a bound
 * control from it when it opens the file, so the control alone would go back (a manual's running title).
 */
function propertyWrite(s: ConstructState, plan: FillPlan): void {
  const item = plan.items.find((i) => i.k === "inline" && i.slot.control.props.property !== null);
  const name = item?.k === "inline" ? item.slot.control.props.property : null;
  const part = propertiesPart(s.host.state.doc, "core");
  const read = partXml(s.host.state.doc, part);
  if (item?.k !== "inline" || name === null || read === undefined || !read.ok) return;
  const t = read.xml.tokens;
  const el = childElements(t, t.root).find((c) => localName(tagName(t, c)) === name);
  if (el === undefined) return;
  const q = tagName(t, el);
  s.propertyEdit(part, {
    ...elementRange(t, el),
    text: `<${q}>${escapeText(item.text)}</${q}>`,
  });
}

export function writeFill(s: ConstructState, plan: FillPlan): void {
  propertyWrite(s, plan);
  for (const item of plan.items) {
    const part = item.target.story.story.part;
    const splices = s.host.part(part).splices;
    const before =
      item.k === "inline" ? (item.slot.control.props.placeholder ? null : item.layout.text) : null;
    if (item.k === "inline") writeInline(s, item, plan.op, splices);
    else if (item.k === "merge") writeMerge(s, item, plan.op, splices);
    else if (item.k === "block") writeBlock(s, item, plan.op, part, splices);
    else splices.push(...olderSplices(s, item, plan.op));
    const after = item.k === "block" ? item.blocks.map((b) => b.text).join("\n") : item.text;
    s.declare({ op: plan.op, kind: "fill", on: item.target.anchor, key: plan.name, before, after });
  }
}
