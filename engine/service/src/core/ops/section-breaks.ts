// A batch's new section breaks: each insert_blocks block with `section` is an empty paragraph whose w:sectPr ends the
// section it goes into, as Word's Insert > Break > Section does. Every new break starts from that section's page
// setup; the first one in a section takes its header and footer references, which the section's own properties then
// drop, so each later part follows the one before (Word's Link to Previous) and no part is copied, tracked or not. No
// tracked change records a reference: rejecting a break's inserted mark carries its references on to the section
// after it (revisions/write/merges.ts), which gives the section back. The section after a break starts as the break
// says (w:type). A different first page and a restart of page numbering stay with the part where the section began
// (section-markup.ts).
import type { AnchorId } from "@agentic-office/types";
import { wAt, type W } from "../revisions/write/xml.ts";
import { referencesOf, setupOf, type Named, type WDoc } from "../wml/index.ts";
import { elementRange } from "../xml/index.ts";
import type { InsertPlan } from "./insert.ts";
import { pageOf, setupChildren, startsOwnPages } from "./section-markup.ts";
import { sectionSplice } from "./section.ts";
import { partOf, type Writer } from "./writer.ts";

/** One new break: its plan, its block's place in the plan, and the side of an element it goes on. */
interface NewBreak {
  readonly plan: InsertPlan;
  readonly k: number;
  readonly at: number;
}

const keyOf = (plan: InsertPlan, k: number): string => `${plan.index}|${k}`;

const sourceOf = (n: Named, el: number): string => {
  const r = elementRange(n.t, el);
  return n.t.source.slice(r.from, r.to);
};

/**
 * Each section's new breaks in document order, by the section properties that end it. Plans at one place, as the lines
 * before a new table and those after it are, go in as they come.
 */
function bySection(plans: readonly InsertPlan[]): Map<number, NewBreak[]> {
  const out = new Map<number, NewBreak[]>();
  for (const plan of plans) {
    const ends = plan.section;
    if (ends === undefined) continue;
    plan.blocks.forEach((b, k) => {
      if (b.section === undefined) return;
      const at = plan.element + (plan.where === "after" ? 0.5 : -0.5);
      out.set(ends.sect, [...(out.get(ends.sect) ?? []), { plan, k, at }]);
    });
  }
  for (const list of out.values())
    list.sort((a, b) => a.at - b.at || a.plan.index - b.plan.index || a.k - b.k);
  return out;
}

/**
 * The new breaks' section properties, by "plan index|block", and the splices that change the sections they split:
 * written into the writer's parts. Called once a batch, before its inserts are written.
 */
export function writeSectionBreaks(
  w: Writer,
  wdoc: WDoc,
  plans: readonly InsertPlan[],
): Map<string, string> {
  const out = new Map<string, string>();
  for (const [sect, breaks] of bySection(plans)) {
    const first = breaks[0];
    if (first === undefined) continue;
    const part = partOf(w, wdoc, first.plan.part);
    const n = part.n;
    const was = setupOf(n, sect);
    const refs = referencesOf(n, sect).map((r) => sourceOf(n, r));
    const el = wAt(n.t, sect);
    // The part before the first break starts as the section did; each later part as the break before it says.
    const sections = breaks.map((b) => b.plan.blocks[b.k]?.section);
    const starts = [was.start, ...sections.map((s) => s?.start ?? "nextPage")];
    breaks.forEach((b, i) => {
      const page = pageOf(was, sections[i]?.setup ?? {});
      const own = i === 0 ? refs.join("") : "";
      const inner = `${own}${setupChildren(n, sect, page, starts[i] ?? was.start, el, i > 0)}`;
      out.set(keyOf(b.plan, b.k), `<${el.el("sectPr")}>${inner}</${el.el("sectPr")}>`);
    });
    // The section's own properties now end its last part, which starts as the last break says.
    const next = starts.at(-1) ?? was.start;
    const drop = referencesOf(n, sect);
    const props =
      next === was.start && !startsOwnPages(n, sect)
        ? null
        : setupChildren(n, sect, pageOf(was, {}), next, el, true);
    if (props === null && drop.length === 0) continue;
    part.splices.push(sectionSplice(w, n, sect, props, drop));
    // The section's break changed, also when it only lost its references: the scope check sees that too.
    const mark: AnchorId | null = first.plan.section?.mark ?? null;
    if (mark !== null)
      w.effect.changed.push({ op: first.plan.op, anchor: mark, before: "", after: "" });
  }
  return out;
}

/** A new empty paragraph's markup with its section properties put last in its paragraph properties. */
export function withSectPr(paragraph: string, sectPr: string, w: W): string {
  const close = `</${w.el("pPr")}>`;
  const at = paragraph.lastIndexOf(close);
  if (at >= 0) return `${paragraph.slice(0, at)}${sectPr}${paragraph.slice(at)}`;
  const open = `<${w.el("p")}>`;
  return paragraph.replace(open, `${open}<${w.el("pPr")}>${sectPr}${close}`);
}
