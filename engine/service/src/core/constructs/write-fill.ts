// A FillPlan written. An inline control's text or placeholder is a tracked deletion and the value a tracked
// insertion in its first run's properties, less the placeholder style; w:showingPlcHdr goes. A complex merge field's
// runs are deleted whole and the value inserted after them. A block control's paragraphs are deleted and the new
// ones inserted after the last, as doc.delete and doc.insert write a block that ends its container.
import type { OpId, PartName } from "@agentic-office/types";
import { layoutOf, type CharSeg, type TextSeg } from "../ops/layout.ts";
import { atomToken, quote } from "../projection/coverage.ts";
import { deletedRuns, newParagraphs } from "../revisions/write/index.ts";
import { rewriteRun, type RunWork } from "../revisions/write/runs.ts";
import { closeRevision, newRun, openRevision, wAt, type W } from "../revisions/write/xml.ts";
import { child, children, type ControlProps, type Named, type WPara } from "../wml/index.ts";
import { partXml, propertiesPart } from "../opc/index.ts";
import {
  attributesOf,
  childElements,
  elementRange,
  escapeText,
  localName,
  tagName,
  TOKEN,
  tokenText,
  type XmlSplice,
} from "../xml/index.ts";
import type { FillItem, FillPlan } from "./fill.ts";
import type { ConstructState } from "./host.ts";

/** A run's properties for the value: its own, without a pending format change or the placeholder style. */
function valueProps(n: Named, run: number | undefined): string {
  const rPr = run === undefined ? -1 : child(n, run, "w:rPr");
  if (rPr < 0) return "";
  const kept = children(n, rPr).filter(
    (c) =>
      n.name[c] !== "w:rPrChange" &&
      !(n.name[c] === "w:rStyle" && /PlaceholderText/u.test(tokenText(n.t, c))),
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

function inserted(s: ConstructState, w: W, rPr: string, text: string): string {
  if (text === "") return "";
  const { ids, ctx } = s.host;
  return `${openRevision(w, "ins", ids, ctx.stamp)}${newRun(w, rPr, text)}${closeRevision(w, "ins")}`;
}

function placeholderGone(n: Named, props: ControlProps): XmlSplice[] {
  return props.showing < 0 ? [] : [{ ...elementRange(n.t, props.showing), text: "" }];
}

/** A date picker stores the date it shows in w:fullDate, as Word writes one picked: its value replaced, or added. */
function fullDate(n: Named, props: ControlProps, full: string | null): XmlSplice[] {
  const at = props.date?.at ?? -1;
  if (full === null || at < 0) return [];
  const old = attributesOf(n.t, at).find((a) => localName(a.name) === "fullDate");
  if (old !== undefined) return [{ from: old.valueStart, to: old.valueEnd, text: full }];
  const end = n.t.nameEnd[at] ?? 0;
  return [{ from: end, to: end, text: ` ${wAt(n.t, at).el("fullDate")}="${full}"` }];
}

/** The match range of an atom in its paragraph's layout, by its first element. */
function atomRange(
  s: ConstructState,
  n: Named,
  para: WPara,
  first: number,
): { from: number; to: number } | null {
  const layout = layoutOf(para, s.host.wdoc, (el) => n.name[el] === "w:t");
  const seg = layout?.segments.find((x) => x.k === "atom" && x.first === first);
  return seg === undefined ? null : { from: seg.from, to: seg.to };
}

function writeInline(
  s: ConstructState,
  item: Extract<FillItem, { k: "inline" }>,
  op: OpId,
  out: XmlSplice[],
): void {
  const { n, layout, slot } = item;
  const props = slot.control.props;
  const w = wAt(n.t, props.content < 0 ? slot.control.at : props.content);
  const shown = layout.segments.filter(
    (x): x is TextSeg | CharSeg => x.k === "text" || x.k === "char",
  );
  const segs = new Map(shown.map((x) => [x.leaf.el, x]));
  const rPr = valueProps(n, shown[0]?.leaf.run ?? (props.pr < 0 ? undefined : props.pr));
  const xml = inserted(s, w, rPr, item.text);
  const works = new Map<number, RunWork>();
  for (const x of shown) {
    const work = works.get(x.leaf.run) ?? { run: x.leaf.run, dels: [], inserts: [] };
    work.dels.push({ from: x.from, to: x.to });
    works.set(x.leaf.run, work);
  }
  const last = shown.at(-1);
  if (last !== undefined && xml !== "")
    works.get(last.leaf.run)?.inserts.push({ at: last.to, side: "after", xml });
  for (const work of works.values())
    out.push({
      ...elementRange(n.t, work.run),
      text: rewriteRun(n, w, work, segs, s.host.ids, s.host.ctx.stamp),
    });
  if (last === undefined && xml !== "") {
    const c = props.content;
    if (n.t.kind[c] === TOKEN.empty) {
      const tag = tokenText(n.t, c);
      out.push({
        ...elementRange(n.t, c),
        text: `${tag.slice(0, -2).trimEnd()}>${xml}</${w.el("sdtContent")}>`,
      });
    } else out.push({ from: n.t.start[c + 1] ?? 0, to: n.t.start[c + 1] ?? 0, text: xml });
  }
  out.push(...placeholderGone(n, props), ...fullDate(n, props, item.full));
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

function writeBlock(
  s: ConstructState,
  item: Extract<FillItem, { k: "block" }>,
  op: OpId,
  part: PartName,
  out: XmlSplice[],
): void {
  const { n, slot } = item;
  const { ids, ctx } = s.host;
  const paras = slot.sdt.blocks.flatMap((b) => (b.k === "p" ? [b.at] : []));
  for (const p of paras) {
    out.push(...deletedRuns(n, p, ids, ctx.stamp));
    s.host.mark(part, p, "del", op);
  }
  const last = paras.at(-1);
  const texts = item.blocks.map((b) => b.text);
  if (last !== undefined) {
    s.host.mark(part, last, "ins", op);
    const at = elementRange(n.t, last).to;
    out.push({
      from: at,
      to: at,
      text: newParagraphs(
        n,
        last,
        texts.map(() => last),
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
    else writeBlock(s, item, plan.op, part, splices);
    const after = item.k === "block" ? item.blocks.map((b) => b.text).join("\n") : item.text;
    s.declare({ op: plan.op, kind: "fill", on: item.target.anchor, key: plan.name, before, after });
  }
}
