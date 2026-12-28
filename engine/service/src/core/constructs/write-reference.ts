// A RefPlan written: the bookmark its place lacks, once however many references a batch leads there, and the field
// with its new result, or the whole field where its code changes too (ops/ref-written.ts). The block's text takes the
// reference's new token.
import { layoutOf } from "../ops/layout.ts";
import { fieldSplices, resultSplices } from "../ops/ref-written.ts";
import { closeRevision, newRun, openRevision, wAt } from "../revisions/write/xml.ts";
import { mark as fieldMark, opened } from "../ops/contents-runs.ts";
import { fieldToken } from "../projection/field-code.ts";
import type { ConstructState } from "./host.ts";
import type { RefPlan } from "./reference.ts";
import type { Words } from "./words.ts";
import { writeBookmark } from "./write-bookmark.ts";
import { valueProps } from "./write-fill.ts";

export function writeRef(s: ConstructState, plan: RefPlan): void {
  const { n, field, target, write } = plan;
  if (write === null) return;
  const { mark, code, text } = write;
  if (mark !== null && !s.marked.has(mark.name)) {
    s.marked.add(mark.name);
    writeBookmark(s, mark, plan.index);
  }
  if ("span" in field) {
    fieldInWords(s, plan, field, ` ${code ?? ""} `, text);
    return;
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

/** The words taken out and the field put in their place, in the look of their first run: in the turn's own insertion as
 * they stood in it, else each half a tracked change, as a fill's are (write-fill.ts). */
function fieldInWords(s: ConstructState, plan: RefPlan, words: Words, code: string, text: string): void {
  const { n, layout, span } = words;
  const part = plan.target.story.story.part;
  const held = layout.segments.flatMap((x) =>
    (x.k === "text" || x.k === "char") && x.from < span.to && x.to > span.from ? [x] : [],
  );
  const [first, last] = [held[0], held.at(-1)];
  if (first === undefined || last === undefined) return;
  s.laidOut(part, layout);
  for (const x of held) {
    const cut = { from: Math.max(x.from, span.from), to: Math.min(x.to, span.to) };
    s.cutInRun(part, x.leaf.run, cut, x.leaf.revs.length > 0);
  }
  const w = wAt(n.t, last.leaf.run);
  const look = valueProps(s.host.wdoc.sheet, n, first.leaf.run);
  const field = `${opened(w, code)}${newRun(w, look, text)}${fieldMark(w, "end")}`;
  const { ids, ctx } = s.host;
  const xml =
    last.leaf.revs.length > 0
      ? field
      : `${openRevision(w, "ins", ids, ctx.stamp)}${field}${closeRevision(w, "ins")}`;
  s.insertInRun(part, last.leaf.run, { at: span.to, side: "after", xml }, plan.index);
  const token = fieldToken(code.trim(), text);
  s.region(plan.target.anchor, plan.op, layout.text, { ...span, text: token });
}
