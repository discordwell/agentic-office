// An EquationPlan written: each m:t whose text changed takes its new text, every other element of the equation as it
// was. Tracked, the equation goes whole in a w:del and its rewritten copy in a w:ins right after it, as a deleted
// equation is written (revisions/write/runs.ts): the line reads an equation as one atom, so its change is reviewed
// whole. In the turn's own insertion it is rewritten in place. The block's text takes the equation's new token.
import { equationLabel } from "@agentic-office/contracts/marks";
import { layoutOf } from "../ops/layout.ts";
import { atomToken } from "../projection/coverage.ts";
import { closeRevision, openRevision, wAt } from "../revisions/write/xml.ts";
import { formOf } from "../wml/math.ts";
import { elementRange, escapeText, spliceXml, tagName, type XmlSplice } from "../xml/index.ts";
import type { EquationPlan } from "./equation.ts";
import type { ConstructState } from "./host.ts";

/** The splices that give each changed m:t of the plan its new text. */
function textSplices(plan: EquationPlan): XmlSplice[] {
  const { n, parts, texts } = plan;
  return parts.flatMap((p, k) => {
    const text = texts[k] ?? p.text;
    if (p.sign || text === p.text) return [];
    const tag = tagName(n.t, p.el);
    return [
      {
        ...elementRange(n.t, p.el),
        text: `<${tag} xml:space="preserve">${escapeText(text)}</${tag}>`,
      },
    ];
  });
}

export function writeEquation(s: ConstructState, plan: EquationPlan): void {
  const { n, piece, para, target } = plan;
  const part = target.story.story.part;
  const edits = textSplices(plan);
  if (s.host.ctx.mode !== "tracked" || plan.own) s.host.part(part).splices.push(...edits);
  else {
    const range = elementRange(n.t, piece.el);
    const was = n.t.source.slice(range.from, range.to);
    const now = spliceXml(
      was,
      edits.map((e) => ({ from: e.from - range.from, to: e.to - range.from, text: e.text })),
    );
    const w = wAt(n.t, para.at);
    const { ids, ctx } = s.host;
    const del = `${openRevision(w, "del", ids, ctx.stamp)}${was}${closeRevision(w, "del")}`;
    const ins = `${openRevision(w, "ins", ids, ctx.stamp)}${now}${closeRevision(w, "ins")}`;
    s.host.part(part).splices.push({ ...range, text: `${del}${ins}` });
  }
  const layout = layoutOf(para, s.host.wdoc, (el) => n.name[el] === "w:t");
  const seg = layout?.segments.find((x) => x.k === "atom" && x.first === piece.run);
  const before = target.block.body.k === "text" ? target.block.body.text : "";
  const form = formOf(plan.parts.map((p, k) => ({ ...p, text: plan.texts[k] ?? p.text })));
  s.region(
    target.anchor,
    plan.op,
    before,
    seg === undefined ? null : { from: seg.from, to: seg.to, text: atomToken(equationLabel(form)) },
  );
}
