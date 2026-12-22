// The pieces of a run under a pending format change that an edit split (revisions/write/split-formats.ts): each keeps
// the change with its author, date and saved look, the first under the change's own w:id and the others under new
// ones, which are no changes of the turn that split it. So does the copy of it on words typed among them.
import type { RevisionKey } from "@agentic-office/types";
import { children, type Named } from "../../wml/index.ts";
import { elementRange, textContent } from "../../xml/index.ts";
import type { RawEntry, RawRegistry } from "./registry.ts";

/** The run whose format change an entry is, or -1. */
function runOf(n: Named, e: RawEntry): number {
  const f = e.elements[0];
  const run = n.t.parent[n.t.parent[f?.el ?? -1] ?? -1] ?? -1;
  return f?.name === "w:rPrChange" && n.name[run] === "w:r" ? run : -1;
}

/** A run's own words, struck ones too. */
const wordsOf = (n: Named, run: number): string =>
  children(n, run)
    .filter((c) => n.name[c] === "w:t" || n.name[c] === "w:delText")
    .map((c) => textContent(n.t, c))
    .join("");

/** Changes of one part, author, date and saved look, with how often each letter stands in the runs under them. */
interface Alike {
  readonly entries: RawEntry[];
  readonly letters: Map<string, number>;
}

function alike(r: RawRegistry): Map<string, Alike> {
  const out = new Map<string, Alike>();
  for (const e of r.entries) {
    const n = r.named.get(e.part);
    const run = n === undefined ? -1 : runOf(n, e);
    if (n === undefined || run < 0) continue;
    const range = elementRange(n.t, e.elements[0]?.el ?? -1);
    const saved = n.t.source.slice(range.from, range.to).replace(/^<[^>]*>/u, "");
    const key = [e.part, e.author, e.date, saved].join("\u0000");
    const of = out.get(key) ?? { entries: [], letters: new Map<string, number>() };
    of.entries.push(e);
    for (const c of wordsOf(n, run)) of.letters.set(c, (of.letters.get(c) ?? 0) + 1);
    out.set(key, of);
  }
  return out;
}

/**
 * The run format changes of `draft` that are pieces of one `base` holds: alike it, beside it under its own w:id, and,
 * unless they are `others`', no work of the author whose turn wrote `draft`, all on no words but those it stood on.
 */
export function splitFormats(
  base: RawRegistry,
  draft: RawRegistry,
  others: (e: RawEntry) => boolean,
): Set<RevisionKey> {
  const was = alike(base);
  const out = new Set<RevisionKey>();
  for (const [key, now] of alike(draft)) {
    const fresh = now.entries.filter((e) => !base.byKey.has(e.key));
    const had = was.get(key)?.letters;
    if (fresh.length === 0 || fresh.length === now.entries.length || had === undefined) continue;
    if (fresh.every(others) || [...now.letters].every(([c, k]) => k <= (had.get(c) ?? 0)))
      for (const e of fresh) out.add(e.key);
  }
  return out;
}
