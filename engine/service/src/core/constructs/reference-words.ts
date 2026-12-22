// set_ref on words of a block: a number, or a heading's words, that name one clause or heading of the body become a live
// reference to it, with the code the document's own references have. Only words that the turn typed itself, or that no
// pending change holds, in the paragraph itself: a field inside a link or another author's insertion is none of ours.
import type { ReceiptNote } from "@agentic-office/contracts";
import { wordPlaces } from "@agentic-office/contracts/marks";
import type { AnchorId, OpId, SetRef } from "@agentic-office/types";
import type { Segment } from "../ops/layout.ts";
import { captionAt, doubted, onLineOf, placesNamed } from "../ops/ref-named.ts";
import { targets } from "../ops/refs.ts";
import { found, locateTarget, ownBy, refuse, textParagraph, type Context, type Found } from "../ops/targets.ts";
import { unsafeShape } from "../revisions/read/refusal.ts";
import { allPieces, fieldName, type Named } from "../wml/index.ts";
import { coded, leadTo, NUMBER, plain, switchFor, unnamed, type RefPlan } from "./reference.ts";
import { issue, layoutAt, type Words } from "./words.ts";

/** The number switch the body's references have, the first that has one; none where no reference shows a number. */
function usualSwitch(c: Context): string | undefined {
  const body = c.wdoc.stories.find((s) => s.scope === "body");
  for (const p of body === undefined ? [] : allPieces(body.blocks)) {
    if (p.k !== "field" || fieldName(p.instr) !== "REF") continue;
    const words = p.instr.toLowerCase().split(/\s+/u);
    const own = NUMBER.find((x) => words.includes(x));
    if (own !== undefined) return own;
  }
  return undefined;
}

/** Whether a field can stand in the place of these words. */
function writable(c: Context, n: Named, para: number, held: readonly Segment[]): boolean {
  const own = ownBy(c.stamp);
  return held.every((s) => {
    if (s.k !== "text" && s.k !== "char") return false;
    const revs = s.leaf.revs;
    if (revs.some((r) => r.kind !== "ins" || !own(r))) return false;
    const parent = n.t.parent[s.leaf.run] ?? -1;
    return (revs.length > 0 ? (n.t.parent[parent] ?? -1) : parent) === para;
  });
}

export function resolveRefWords(
  c: Context,
  op: SetRef & { readonly occurrence: number },
  index: number,
  id: OpId,
): Found<RefPlan> {
  const path = `ops[${index}]`;
  const located = locateTarget(c, op.anchor);
  if (!located.ok) return located;
  const target = located.value;
  const para = textParagraph(c, target);
  if (!para.ok) return para;
  const shape = unsafeShape(c.state, target.anchor);
  if (shape !== null) return refuse(shape);
  const laid = layoutAt(c, target, para.value);
  if (!laid.ok) return laid;
  const { n, layout } = laid.value;
  const from = wordPlaces(layout.text, op.shown)[op.occurrence - 1];
  if (from === undefined)
    return refuse(issue(`${path}.occurrence`, `{${op.anchor}} does not read "${op.shown}" so often`, "one it reads"));
  const span = { from, to: from + op.shown.length };
  const held = layout.segments.filter((s) => s.k !== "gone" && s.from < span.to && s.to > span.from);
  const typed = plain(op.shown);
  const field: Words = { target, para: para.value, n, layout, span, notes: [] };
  const plan = (write: RefPlan["write"], notes: readonly ReceiptNote[] = []): Found<RefPlan> =>
    found({ k: "ref", index, op: id, notes, target, n, field, write, inPlace: false });
  const caption = op.caption === undefined ? undefined : captionAt(c.state, typed, op.caption);
  const places =
    caption === undefined ? placesNamed(c.state, typed, { from: para.value.at }) : caption === null ? [] : [caption];
  const [place] = places;
  const no = (why: number | string): Found<RefPlan> =>
    op.was === undefined ? refuse(unnamed(path, typed, why, `"${op.shown}" stands there as words`)) : plan(null);
  const { was = [] } = op;
  if (places.length < 2 && was.length > 0 && !was.some((a) => a === place?.anchor)) {
    const doubt = doubted(c.state, was, place, { from: para.value.at });
    const on = onLineOf(c.state, para.value.at) ?? target.anchor;
    return plan(null, [{ note: "ref_doubt", anchor: on, shown: typed, ...doubt }]);
  }
  if (place === undefined || places.length > 1) return no(places.length);
  // A line that names its own number is no reference.
  if (op.was !== undefined && place.para === para.value.at) return no("");
  if (!writable(c, n, para.value.at, held)) return no("a link or a pending change of another holds it");
  const lead = leadTo(c, place, targets(c.state), "", index, id);
  if (!lead.ok) return lead;
  const { name, mark } = lead.value;
  const how = place.form === null ? null : switchFor(usualSwitch(c), place.form, null);
  const to: AnchorId = place.anchor;
  const text = caption?.words ?? op.shown;
  const note: ReceiptNote = { note: "ref_led", anchor: op.anchor, was: null, shown: plain(text), to, words: place.text };
  return plan({ text, code: `${coded([], name, how)} \\h`, mark }, [note]);
}
