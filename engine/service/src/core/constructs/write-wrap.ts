// A WrapPlan written: a link's or a control's tags placed at the words' edges, a link's target or a control's tag
// rewritten in place, or the wrapper's tags removed with its content kept. No revision records these (wrap.ts).
import type { PartName } from "@agentic-office/types";
import { HexIds } from "../comments/ids.ts";
import { atomToken, quote } from "../projection/coverage.ts";
import { present } from "../projection/present.ts";
import { child, type ControlProps, type Named, type WDoc } from "../wml/index.ts";
import { elementRange, type XmlSplice } from "../xml/index.ts";
import { wrappersIn } from "./edges.ts";
import type { ConstructState } from "./host.ts";
import { retargetSplices, untagSplices } from "./link-tags.ts";
import type { WrapPlan } from "./wrap.ts";
import { linkWords } from "./write-link.ts";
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

const tokenRange = (n: Named, i: number): { from: number; to: number } => ({
  from: n.t.start[i] ?? 0,
  to: n.t.start[i + 1] ?? n.t.source.length,
});

/** A control's properties and content tags removed, what it holds kept. */
function unwrapSplices(n: Named, el: number, content: number): XmlSplice[] {
  if (content < 0) return [{ ...elementRange(n.t, el), text: "" }];
  const contentEnd = n.t.pair[content] ?? content;
  return [
    { from: n.t.start[el] ?? 0, to: tokenRange(n, content).to, text: "" },
    { from: n.t.start[contentEnd] ?? 0, to: tokenRange(n, n.t.pair[el] ?? el).to, text: "" },
  ];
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

const related = (s: ConstructState, part: PartName, url: string): string =>
  s.relate(part, { type: HYPERLINK_REL, url });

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
      const rel = "url" in a.target ? related(s, part, a.target.url) : null;
      s.place(part, a.open, linkOpen(m, a.target, rel), rank);
      s.place(part, a.close, linkClose(m), -rank);
      break;
    }
    case "link_words": {
      const to = a.target;
      const rel = to !== null && "url" in to ? related(s, part, to.url) : null;
      const tags = to === null ? null : { open: linkOpen(m, to, rel), close: linkClose(m) };
      linkWords(s, w, a, a.over, tags);
      break;
    }
    case "wrap_control":
      s.place(part, a.open, controlOpen(m, a.tag, a.title, controlId(s, plan)), rank);
      s.place(part, a.close, controlClose(m), -rank);
      break;
    case "retarget": {
      // A field's address stands in its code, not in a relationship.
      const rel =
        "url" in a.target && a.link.field === undefined ? related(s, part, a.target.url) : null;
      splices.push(...retargetSplices(n, m, a.link, a.target, rel));
      break;
    }
    case "unlink":
      splices.push(...untagSplices(n, a.link));
      break;
    case "retag":
      splices.push(...retagSplices(m, n, a.props, a.tag, a.title));
      break;
    case "unwrap_control":
      splices.push(...unwrapSplices(n, a.el, a.props.content));
      break;
  }
  const link =
    a.do === "wrap_link" || a.do === "link_words" || a.do === "retarget" || a.do === "unlink";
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
