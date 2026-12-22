// header-footer.md's lines of a header or footer their section draws none of (placements.ts newPlace): one insert
// change "into" the story set_section makes, its first line's words going into the made paragraph and the rest after
// it (plan/ops.ts madeOps). Its look is the file's Header or Footer style, not a nearby line's, as Word gives a new
// header; each line's own look words go on its paragraph as on any new line.
import { tokensMatchText } from "@agentic-office/contracts/marks";
import type { AnchorId, DocOp, NewBlock } from "@agentic-office/types";
import type { BaseView } from "./base.ts";
import type { Collect } from "./collect.ts";
import { madeIn, type Makes } from "./copies.ts";
import { blockText } from "./line.ts";
import { newLookOps } from "./looks.ts";
import { markSpans } from "./marks.ts";
import { newProblems, refusedNew } from "./new-refusal.ts";
import { problem, spacer } from "./problems.ts";
import type { Entry, NewPlace, Seq } from "./seq.ts";

/**
 * What names section `n` (from 1) to set_section: the mark of the break that ends it, else a block of the last, or the
 * break it follows (`next`) where it holds none.
 */
function sectionNamed(
  view: BaseView,
  n: number,
): { readonly section: AnchorId; readonly next?: true } | null {
  const body = view.groups.get("body") ?? [];
  const marks = body.filter((e) => e.block.kind === "section_mark");
  const mark = marks[n - 1];
  if (mark !== undefined) return { section: mark.anchor };
  const last = marks.at(-1);
  const held = body.find((e) => e.order > (last?.order ?? -1) && e.block.kind !== "section_mark");
  if (held !== undefined) return { section: held.anchor };
  return last === undefined ? null : { section: last.anchor, next: true };
}

const key = (p: NewPlace): string => `${p.section} ${p.story.which} ${p.story.pages}`;

/** One made line's block and the formats its paragraph takes once made, "@j"; null when it is refused. */
function madeBlock(
  e: Entry,
  j: number,
  copies: Makes,
  out: Collect,
): { readonly block: NewBlock; readonly formats: readonly DocOp[] } | null {
  if (e.line.kind !== "block") return null;
  const line = e.line;
  const empty = line.text.every((t) => t.t === "text" && t.text.trim() === "");
  if (empty && j > 0) {
    out.problems.push(problem(spacer(null), line.at, blockText(null, line), null));
    return null;
  }
  const refused = newProblems(line, copies);
  if (refused.length > 0) {
    out.problems.push(...refusedNew(line, refused, false));
    return null;
  }
  const marks = markSpans(line.text);
  const words = tokensMatchText(line.text);
  const fields = madeIn(copies, words);
  return {
    block: {
      text: words,
      ...(marks.length === 0 ? {} : { marks }),
      ...(fields.length === 0 ? {} : { fields }),
    },
    formats: newLookOps(e, j),
  };
}

/** Each header and footer a section is given, as one insert change into it. */
export function madeStories(view: BaseView, seq: Seq, copies: Makes, out: Collect): void {
  const groups = new Map<string, Entry[]>();
  for (const e of seq.entries)
    if (e.made !== undefined && !e.refused)
      groups.set(key(e.made), [...(groups.get(key(e.made)) ?? []), e]);
  for (const entries of groups.values()) {
    const place = entries[0]?.made;
    if (place === undefined) continue;
    const named = sectionNamed(view, place.section);
    const blocks: NewBlock[] = [];
    const formats: DocOp[] = [];
    const at = [];
    for (const e of entries) {
      const made = madeBlock(e, blocks.length, copies, out);
      if (made === null) continue;
      blocks.push(made.block);
      formats.push(...made.formats);
      at.push(e.line.at);
    }
    if (named === null || blocks.length === 0) continue;
    out.change(out.key(at[0] ?? null), {
      c: "inserted",
      at,
      after: null,
      before: null,
      blocks,
      ...(formats.length === 0 ? {} : { formats }),
      into: { ...named, story: place.story },
    });
  }
}
