// A WrapPlan written: a link's or a control's tags placed at the words' edges, a link's target or a control's tag
// rewritten in place, or the wrapper's tags removed with its content kept. No revision records these (wrap.ts).
import type { PartName } from "@agentic-office/types";
import { HexIds } from "../comments/ids.ts";
import { atomToken, quote } from "../projection/coverage.ts";
import { present } from "../projection/present.ts";
import { child, type ControlProps, type Named, type WDoc } from "../wml/index.ts";
import { elementRange, tokenText, type XmlSplice } from "../xml/index.ts";
import { wrappersIn, type Edge } from "./edges.ts";
import type { ConstructState } from "./host.ts";
import type { WrapPlan } from "./wrap.ts";
import {
  controlClose,
  controlNames,
  controlOpen,
  HYPERLINK_REL,
  linkClose,
  linkOpen,
  markupAt,
  type Markup,
} from "./xml.ts";

/** Places markup at an edge: in its run's work, or as a splice at its offset. `rank` orders inserts at one place. */
export function placeAt(
  s: ConstructState,
  part: PartName,
  edge: Edge,
  xml: string,
  rank: number,
): void {
  if (edge.k === "run") s.insertInRun(part, edge.run, { at: edge.at, side: edge.side, xml }, rank);
  else {
    const list = s.offsets.get(part) ?? [];
    list.push({ offset: edge.offset, xml, rank });
    s.offsets.set(part, list);
  }
}

const tokenRange = (n: Named, i: number): { from: number; to: number } => ({
  from: n.t.start[i] ?? 0,
  to: n.t.start[i + 1] ?? n.t.source.length,
});

/** A link's start and end tags removed, what it holds kept. */
function unlinkSplices(n: Named, el: number): XmlSplice[] {
  return [
    { ...tokenRange(n, el), text: "" },
    { ...tokenRange(n, n.t.pair[el] ?? el), text: "" },
  ];
}

/** A control's properties and content tags removed, what it holds kept. */
function unwrapSplices(n: Named, el: number, content: number): XmlSplice[] {
  if (content < 0) return [{ ...elementRange(n.t, el), text: "" }];
  const contentEnd = n.t.pair[content] ?? content;
  return [
    { from: n.t.start[el] ?? 0, to: tokenRange(n, content).to, text: "" },
    { from: n.t.start[contentEnd] ?? 0, to: tokenRange(n, n.t.pair[el] ?? el).to, text: "" },
  ];
}

/** The link's start tag with its target attributes replaced and its other attributes kept. */
function retargetSplice(n: Named, el: number, xml: string): XmlSplice {
  const tag = tokenText(n.t, el);
  const kept = tag
    .replace(/^<[^\s/>]+/u, "")
    .replace(/\s+[\w.-]*:?(?:id|anchor|history|docLocation)\s*=\s*(["'])[^"']*\1/gu, "")
    .replace(/\/?>$/u, "");
  const from = n.t.start[el] ?? 0;
  return { from, to: from + tag.length, text: `${xml.slice(0, -1)}${kept}>` };
}

/** A control's w:alias and w:tag rewritten, the rest of its properties kept. */
function retagSplices(
  m: Markup,
  n: Named,
  props: ControlProps,
  tag: string,
  title: string | null,
): XmlSplice[] {
  const out: XmlSplice[] = [];
  for (const name of ["w:alias", "w:tag"]) {
    const el = props.pr < 0 ? -1 : child(n, props.pr, name);
    if (el >= 0) out.push({ ...elementRange(n.t, el), text: "" });
  }
  const rPr = props.pr < 0 ? -1 : child(n, props.pr, "w:rPr");
  const at = rPr >= 0 ? elementRange(n.t, rPr).to : tokenRange(n, props.pr).to;
  out.push({ from: at, to: at, text: controlNames(m, tag, title) });
  return out;
}

function controlId(s: ConstructState, plan: WrapPlan): number {
  const hex = new HexIds(new Set(), 0x7fffffff).next(`${s.host.ctx.proposal}:${plan.op}:sdt`);
  return Number.parseInt(hex, 16);
}

/** How the plan changes the block's match text, as the projection will show it: null when it does not. */
function regionOf(plan: WrapPlan, wdoc: WDoc): { from: number; to: number; text: string } | null {
  const w = plan.words;
  const a = plan.action;
  const span = { from: w.span.from, to: w.span.to };
  if (a.do === "wrap_control")
    return {
      ...span,
      text: atomToken(`control ${quote(w.layout.text.slice(span.from, span.to))}`),
    };
  if (a.do !== "unwrap_control") return null;
  const control = wrappersIn(w.para.pieces).find((p) => p.at === a.el);
  return { ...span, text: control === undefined ? "" : present(control.children, wdoc).text };
}

export function writeWrap(s: ConstructState, plan: WrapPlan, rank: number): void {
  const w = plan.words;
  const part = w.target.story.story.part;
  const n = w.n;
  const m = markupAt(n, w.para.at);
  const a = plan.action;
  const splices = s.host.part(part).splices;
  s.laidOut(part, w.layout);
  switch (a.do) {
    case "wrap_link": {
      const rel =
        "url" in a.target ? s.relate(part, { type: HYPERLINK_REL, url: a.target.url }) : null;
      placeAt(s, part, a.open, linkOpen(m, a.target, rel), rank);
      placeAt(s, part, a.close, linkClose(m), -rank);
      break;
    }
    case "wrap_control":
      placeAt(s, part, a.open, controlOpen(m, a.tag, a.title, controlId(s, plan)), rank);
      placeAt(s, part, a.close, controlClose(m), -rank);
      break;
    case "retarget": {
      const rel =
        "url" in a.target ? s.relate(part, { type: HYPERLINK_REL, url: a.target.url }) : null;
      splices.push(retargetSplice(n, a.el, linkOpen(m, a.target, rel)));
      break;
    }
    case "unlink":
      splices.push(...unlinkSplices(n, a.el));
      break;
    case "retag":
      splices.push(...retagSplices(m, n, a.props, a.tag, a.title));
      break;
    case "unwrap_control":
      splices.push(...unwrapSplices(n, a.el, a.props.content));
      break;
  }
  const link = a.do === "wrap_link" || a.do === "retarget" || a.do === "unlink";
  s.declare({
    op: plan.op,
    kind: link ? "link" : "control",
    on: w.target.anchor,
    key: "",
    before: plan.before,
    after: plan.after,
  });
  s.region(w.target.anchor, plan.op, w.layout.text, regionOf(plan, s.host.wdoc));
}
