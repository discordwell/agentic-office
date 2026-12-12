// Where changes close together may be retyped as one tracked phrase: only over plain text of one look that holds
// nothing else, so the phrase's deletion and insertion lose no anchor, link, field, note, look or other change.
import type { MarkSpan } from "@agentic-office/types";
import { child, type Named } from "../wml/index.ts";
import { elementRange, TOKEN } from "../xml/index.ts";
import type { Joinable } from "./diff.ts";
import type { Layout } from "./layout.ts";
import type { Context, Target } from "./targets.ts";

/** What a stretch of plain text may hold besides its runs' looks: anything else is a construct a phrase would cross. */
const PLAIN = new Set(["w:r", "w:t", "w:proofErr", "w:lastRenderedPageBreak"]);

/** A run's look: its w:rPr as written, "" for none. */
function lookOf(n: Named, run: number): string {
  const rPr = child(n, run, "w:rPr");
  if (rPr < 0) return "";
  const r = elementRange(n.t, rPr);
  return n.t.source.slice(r.from, r.to);
}

/** Whether the tokens from run `first` through the end of run `last` hold only PLAIN elements and run looks. */
function onlyPlain(n: Named, first: number, last: number): boolean {
  const end = n.t.pair[last] ?? last;
  for (let j = first; j <= end; j++) {
    const kind = n.t.kind[j];
    if (kind !== TOKEN.start && kind !== TOKEN.empty) continue;
    const name = n.name[j] ?? "";
    if (name === "w:rPr") j = Math.max(j, n.t.pair[j] ?? j);
    else if (!PLAIN.has(name)) return false;
  }
  return true;
}

/**
 * The test a tracked replacement's phrases take (diff.ts Joinable): the document's text over the span is plain text
 * of one look in runs of a paragraph itself, with no tracked change, link, field, control, comment anchor or bookmark
 * among them, and the agent marked none of the kept words; else its changes go word by word.
 */
export function phraseJoinable(
  c: Context,
  t: Target,
  layout: Layout,
  marks: readonly MarkSpan[] | undefined,
): Joinable {
  const n = c.wdoc.stories.find((x) => x.scope === t.block.scope)?.named;
  return (doc, given) => {
    if (n === undefined || (marks ?? []).some((m) => m.to > given.from && m.from < given.to))
      return false;
    const runs: number[] = [];
    const looks = new Set<string>();
    for (const s of layout.segments) {
      const touches =
        s.k === "gone"
          ? s.from >= doc.from && s.from <= doc.to
          : s.to > doc.from && s.from < doc.to;
      if (!touches) continue;
      if (s.k !== "text" || s.leaf.revs.length > 0 || s.leaf.format !== null) return false;
      if (n.name[n.t.parent[s.leaf.run] ?? -1] !== "w:p") return false;
      runs.push(s.leaf.run);
      looks.add(lookOf(n, s.leaf.run));
    }
    return (
      runs.length > 0 && looks.size === 1 && onlyPlain(n, Math.min(...runs), Math.max(...runs))
    );
  };
}
