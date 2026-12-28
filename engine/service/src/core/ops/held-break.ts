// New blocks under a paragraph that ends a section: the paragraph holds the section break itself (w:sectPr in its
// w:pPr), so what goes after its words and before the break takes the break on, as in Word when Enter is pressed at the
// paragraph's end. The last new paragraph then holds it, or one of its own after a new table, a new section break or an
// empty paragraph, which show no words for it to stand after.
import type { AnchorId, InsertBlocks } from "@agentic-office/types";
import { newParagraphs } from "../revisions/write/index.ts";
import type { ParagraphLike } from "../revisions/write/blocks.ts";
import { wAt, type W } from "../revisions/write/xml.ts";
import { child, type Named } from "../wml/index.ts";
import { elementRange, type XmlSplice } from "../xml/index.ts";
import type { Plan } from "./plan.ts";
import type { Context, Target } from "./targets.ts";
import { markFor, type Writer } from "./writer.ts";

/** The section properties a paragraph holds, and the anchor of the break they are. */
export interface HeldBreak {
  readonly sect: number;
  readonly mark: AnchorId;
}

/**
 * The break that the paragraph of `t` holds, which what operation `index` puts after its words, or after an object in
 * it, takes on; none where the operation names the break itself, nor where the batch has put blocks after it already,
 * which these follow.
 */
export function heldBreak(
  c: Context,
  t: Target,
  op: InsertBlocks,
  index: number,
): HeldBreak | undefined {
  const s = t.block.source;
  const n = c.wdoc.stories.find((x) => x.scope === "body")?.named;
  if (n === undefined || op.where !== "after" || t.block.scope !== "body" || !("para" in s))
    return undefined;
  const pPr = child(n, s.para.at, "w:pPr");
  const sect = pPr < 0 ? -1 : child(n, pPr, "w:sectPr");
  const { blocks } = t.story.story;
  const k = blocks.findIndex((b) => b.source.k === "sect" && b.source.para.sect === sect);
  const mark = t.story.anchors[k];
  if (sect < 0 || mark === undefined || op.anchor === mark) return undefined;
  const behind = (c.batch ?? [])
    .slice(0, index)
    .some((o) => o.op === "insert_blocks" && o.where === "after" && o.anchor === mark);
  return behind ? undefined : { sect, mark };
}

/** Whether a last new block leaves the break to a paragraph of its own: one that shows no words, or a break itself. */
export const showsAlone = (
  b: { readonly text: string; readonly section?: unknown; readonly alone?: true } | undefined,
): boolean => b === undefined || b.section !== undefined || b.text === "" || b.alone === true;

type Placed = Extract<Plan, { readonly k: "insert" | "table" | "tablemove" }>;
const isPlaced = (p: Plan): p is Placed =>
  p.k === "insert" || p.k === "table" || p.k === "tablemove";

/** Whether two inserts go to one place: beside one block, and on one side of the break it holds. */
export const samePlace = (p: Placed, q: Plan): q is Placed =>
  isPlaced(q) &&
  q.where === p.where &&
  q.target.anchor === p.target.anchor &&
  (q.holds === undefined) === (p.holds === undefined);

/** The plans with each held break on the last insert at its place, which takes it; a table, in a paragraph after it. */
export const lastTakes = (plans: readonly Plan[]): Plan[] =>
  plans.map((p, k) => {
    if (!isPlaced(p) || p.holds === undefined) return p;
    const { holds, ...rest } = p;
    if (plans.slice(k + 1).some((q) => samePlace(p, q))) return rest;
    return p.k === "insert" ? p : { ...p, gap: "split" as const };
  });

/** The break's section properties, as the batch has them by now, taken out of the paragraph `at` that holds them. */
function taken(n: Named, splices: XmlSplice[], held: HeldBreak): string {
  const { from, to } = elementRange(n.t, held.sect);
  const k = splices.findIndex((s) => s.from === from && s.to === to);
  const text = splices[k]?.text ?? n.t.source.slice(from, to);
  const gone: XmlSplice = { from, to, text: "" };
  if (k < 0) splices.push(gone);
  else splices[k] = gone;
  return text;
}

/** A paragraph's markup with these section properties, where w:pPr has them: before a w:pPrChange. */
export function withSectPr(paragraph: string, sectPr: string, w: W): string {
  const [p, pPr] = [`<${w.el("p")}>`, w.el("pPr")];
  const at = paragraph.indexOf(p) + p.length;
  const [head, rest] = [paragraph.slice(0, at), paragraph.slice(at)];
  if (!rest.startsWith(`<${pPr}>`)) return `${head}<${pPr}>${sectPr}</${pPr}>${rest}`;
  const ends = [`<${w.el("pPrChange")}`, `</${pPr}>`].map((x) => rest.indexOf(x));
  const end = Math.min(...ends.filter((x) => x >= 0));
  return `${head}${rest.slice(0, end)}${sectPr}${rest.slice(end)}`;
}

/**
 * The look of an empty paragraph a save needs and no line asks for, 1 pt high with no space around it, so that it
 * starts no page of its own where what stands before it fills one. `hidden`: its mark is hidden, which takes no room.
 */
export function smallest(w: W, hidden: boolean): ParagraphLike {
  const val = (local: string, v: string): string => `<${w.el(local)} ${w.el("val")}="${v}"/>`;
  const none = `${w.el("before")}="0" ${w.el("after")}="0"`;
  const pPr = `<${w.el("spacing")} ${none} ${w.el("line")}="240" ${w.el("lineRule")}="auto"/>`;
  const run = [
    ...(hidden ? [{ name: "w:vanish", xml: `<${w.el("vanish")}/>` }] : []),
    { name: "w:sz", xml: val("sz", "2") },
    { name: "w:szCs", xml: val("szCs", "2") },
  ];
  return { style: null, look: { pPr, run } };
}

/**
 * New blocks' markup with the break that paragraph `at` holds taken on: by the last of `blocks`, the last new paragraph
 * alone, written as the paragraph split (blocks.ts `endOf`), or, `alone`, by a paragraph of its own after them. `to`:
 * the last new block.
 */
export function withBreak(
  w: Writer,
  part: { readonly n: Named; readonly splices: XmlSplice[] },
  plan: Placed & { readonly holds: HeldBreak },
  blocks: readonly string[],
  to: AnchorId,
  alone: boolean,
): string {
  const { n, splices } = part;
  const { element: at, op } = plan;
  const { mark } = plan.holds;
  const el = wAt(n.t, at);
  const own = (): string => newParagraphs(n, at, [smallest(el, false)], [""], w.ids, w.ctx.stamp, at);
  const all = alone ? [...blocks, own()] : blocks;
  // The scope check sees the break's paragraph change, too.
  w.effect.breaks.push({ op, mark, to, alone });
  w.effect.changed.push({ op, anchor: mark, before: "", after: "" });
  markFor(w, plan.part, at, "ins", op);
  const last = withSectPr(all.at(-1) ?? "", taken(n, splices, plan.holds), el);
  return [...all.slice(0, -1), last].join("");
}
