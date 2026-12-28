// A CheckPlan written: a content control's w14:checked set and the glyph it shows made the state's
// (w14:checkedState, w14:uncheckedState), or a form field's w:checked set in its w:ffData. Direct in either mode:
// Word does not track a tick. The block's text takes the box's new token, and the write is a declared construct.
import { boxLabel } from "@agentic-office/contracts/marks";
import { layoutOf } from "../ops/layout.ts";
import { atomToken } from "../projection/coverage.ts";
import { removes } from "../revisions/read/shape.ts";
import { child, type ControlProps, type Named, type Piece } from "../wml/index.ts";
import { descendant } from "../wml/objects.ts";
import { elementRange, tagName, TOKEN, type XmlSplice } from "../xml/index.ts";
import { boxChecked, type CheckPlan } from "./check.ts";
import type { ConstructState } from "./host.ts";

/** The prefix element `el` is written with in the part, "" when it has none. */
const prefixOf = (n: Named, el: number): string => {
  const name = tagName(n.t, el);
  const colon = name.indexOf(":");
  return colon < 0 ? "" : `${name.slice(0, colon)}:`;
};

/** A content control's state element, and each of the texts it shows, by its w:t: the first the state's glyph, the rest emptied. */
export function tickedControl(n: Named, props: ControlProps, texts: readonly number[], checked: boolean): XmlSplice[] {
  const state = props.box;
  const holder = props.pr < 0 ? -1 : child(n, props.pr, "w14:checkbox");
  if (state === null || holder < 0) return [];
  const p = prefixOf(n, holder);
  const element = `<${p}checked ${p}val="${checked ? "1" : "0"}"/>`;
  const out: XmlSplice[] =
    state.at >= 0
      ? [{ ...elementRange(n.t, state.at), text: element }]
      : [{ from: n.t.start[holder + 1] ?? 0, to: n.t.start[holder + 1] ?? 0, text: element }];
  texts.forEach((el, k) => {
    const tag = tagName(n.t, el);
    const glyph = k === 0 ? (checked ? state.on : state.off) : "";
    out.push({ ...elementRange(n.t, el), text: `<${tag}>${glyph}</${tag}>` });
  });
  return out;
}

/** The w:t elements of these pieces that a pending deletion does not take. */
function textsOf(pieces: readonly Piece[]): number[] {
  return pieces.flatMap((p) => {
    if (p.k === "text") return removes(p.revs) ? [] : [p.el];
    if (p.k === "control" || p.k === "link") return textsOf(p.children);
    return p.k === "field" ? textsOf(p.result) : [];
  });
}

/** A form field's w:checked, last in its w:checkBox (CT_FFCheckBox), written or replaced. */
export function tickedField(n: Named, holder: number, checked: boolean): XmlSplice[] {
  if (holder < 0) return [];
  const p = prefixOf(n, holder);
  const element = `<${p}checked ${p}val="${checked ? "1" : "0"}"/>`;
  const set = child(n, holder, "w:checked");
  if (set >= 0) return [{ ...elementRange(n.t, set), text: element }];
  if (n.t.kind[holder] === TOKEN.empty)
    return [{ ...elementRange(n.t, holder), text: `<${p}checkBox>${element}</${p}checkBox>` }];
  const end = n.t.start[n.t.pair[holder] ?? holder] ?? 0;
  return [{ from: end, to: end, text: element }];
}

/** The splices that tick a check box, or clear it. */
export const tickSplices = (n: Named, box: BoxPiece, checked: boolean): XmlSplice[] =>
  box.k === "control" ? controlSplices(n, box, checked) : fieldSplices(n, box, checked);

export function writeCheck(s: ConstructState, plan: CheckPlan): void {
  const { n, box, para, target } = plan;
  const part = target.story.story.part;
<<<<<<< HEAD
  const splices =
    box.k === "control"
      ? tickedControl(n, box.props, textsOf(box.children), plan.checked)
      : tickedField(n, descendant(n, box.at, "w:checkBox"), plan.checked);
  s.host.part(part).splices.push(...splices);
=======
  s.host.part(part).splices.push(...tickSplices(n, box, plan.checked));
>>>>>>> next
  const layout = layoutOf(para, s.host.wdoc, (el) => n.name[el] === "w:t");
  const seg = layout?.segments.find((x) => x.k === "atom" && x.first === box.at);
  const before = target.block.body.k === "text" ? target.block.body.text : "";
  const was = atomToken(boxLabel(boxChecked(box)));
  const now = atomToken(boxLabel(plan.checked));
  s.region(
    target.anchor,
    plan.op,
    before,
    seg === undefined ? null : { from: seg.from, to: seg.to, text: now },
  );
  s.declare({ op: plan.op, kind: "control", on: target.anchor, key: "", before: was, after: now });
}
