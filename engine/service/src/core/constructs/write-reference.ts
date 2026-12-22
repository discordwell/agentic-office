// A RefPlan written: the bookmark its place lacks, once however many references a batch leads there, and the field
// with its new result, or the whole field where its code changes too (ops/ref-written.ts). The block's text takes the
// reference's new token.
import { layoutOf } from "../ops/layout.ts";
import { fieldSplices, resultSplices } from "../ops/ref-written.ts";
import { fieldToken } from "../projection/field-code.ts";
import type { ConstructState } from "./host.ts";
import type { RefPlan } from "./reference.ts";
import { writeBookmark } from "./write-bookmark.ts";

export function writeRef(s: ConstructState, plan: RefPlan): void {
  const { n, field, target, write } = plan;
  if (write === null) return;
  const { mark, code, text } = write;
  if (mark !== null && !s.marked.has(mark.name)) {
    s.marked.add(mark.name);
    writeBookmark(s, mark, plan.index);
  }
  const { ids, ctx } = s.host;
  const splices =
    code === null
      ? resultSplices(n, field, text, ids, ctx.stamp)
      : fieldSplices(n, field, ` ${code} `, text, ids, ctx.stamp, plan.inPlace);
  s.host.part(target.story.story.part).splices.push(...splices);
  const para = target.block.source.k === "p" ? target.block.source.para : null;
  const layout = para === null ? null : layoutOf(para, s.host.wdoc, (el) => n.name[el] === "w:t");
  const seg = layout?.segments.find((x) => x.k === "atom" && x.first <= field.at && field.at <= x.last);
  s.region(
    target.anchor,
    plan.op,
    layout?.text ?? "",
    seg === undefined ? null : { from: seg.from, to: seg.to, text: fieldToken(code ?? field.instr, text) },
  );
}
