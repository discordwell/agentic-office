// A comment whose words a deletion strikes in part, or a move takes away, its end among them, stays on the words that live. Accept takes a
// comment with its reference, as Word does (revisions/write/notes.ts), so the reference must not lie in the deletion:
// tracked, the deletion is split round it, the marks staying where they were for a rejection; written direct, the end and
// the reference go to the last living words, since what held them may go whole, as a table's row.
import type { ApplyContext, OpenDocument } from "@agentic-office/contracts";
import { ownStamp, type PartName } from "@agentic-office/types";
import { replaceParts } from "../opc/index.ts";
import { idFloor, RevisionIds } from "../revisions/write/ids.ts";
import { reopenTags } from "../revisions/write/xml.ts";
import { attr, readDocument, type Named } from "../wml/index.ts";
import { childElements, elementRange, spliceXml, tagName, TOKEN, type XmlSplice } from "../xml/index.ts";
import { takenBy } from "./visible.ts";

const GONE: ReadonlySet<string> = new Set(["w:del", "w:moveFrom"]);

interface Marks {
  start: number;
  end: number;
  ref: number;
}

/** Each comment's marks in a story, by its w:id, where it has one of each. */
function marksOf(n: Named): Map<string, Marks> {
  const out = new Map<string, Marks>();
  const twice = new Set<string>();
  const SLOT: Readonly<Record<string, keyof Marks>> = { "w:commentRangeStart": "start", "w:commentRangeEnd": "end", "w:commentReference": "ref" };
  for (let i = 0; i < n.t.count; i++) {
    const slot = SLOT[n.name[i] ?? ""];
    if (slot === undefined) continue;
    const id = attr(n, i, "w", "id") ?? "";
    const m = out.get(id) ?? { start: -1, end: -1, ref: -1 };
    if (m[slot] >= 0) twice.add(id);
    m[slot] = i;
    out.set(id, m);
  }
  for (const [id, m] of out) if (twice.has(id) || Math.min(m.start, m.end, m.ref) < 0) out.delete(id);
  return out;
}

const holdsWords = (n: Named, i: number): boolean =>
  n.name[i] === "w:t" && n.t.kind[i] === TOKEN.start && n.t.source.slice(n.t.start[i + 1], n.t.start[n.t.pair[i] ?? i]).trim() !== "";
/** The child of its paragraph that a token stands in. */
function childOfParagraph(n: Named, i: number): number {
  let at = i;
  while (n.name[n.t.parent[at] ?? -1] !== "w:p" && (n.t.parent[at] ?? -1) >= 0) at = n.t.parent[at] ?? -1;
  return at;
}

function splicesIn(n: Named, ctx: Pick<ApplyContext, "mode" | "stamp" | "floor">, fresh: () => number): XmlSplice[] {
  const out: XmlSplice[] = [];
  const t = n.t;
  for (const { start, end, ref } of marksOf(n).values()) {
    const run = t.parent[ref] ?? -1;
    if (n.name[run] !== "w:r" || end < start || !takenBy(n, ref, GONE)) continue;
    let last = -1;
    for (let i = start + 1; i < end; i++) if (holdsWords(n, i) && !takenBy(n, i, GONE)) last = i;
    if (last < 0) continue;
    const range = elementRange(t, run);
    const xml = t.source.slice(range.from, range.to);
    if (ctx.mode === "direct") {
      const behind = elementRange(t, childOfParagraph(n, last)).to;
      const mark = elementRange(t, end);
      out.push({ ...range, text: "" }, { ...mark, text: "" }, { from: behind, to: behind, text: `${t.source.slice(mark.from, mark.to)}${xml}` });
      continue;
    }
    const del = t.parent[run] ?? -1;
    if (!GONE.has(n.name[del] ?? "") || !ownStamp(ctx.stamp, attr(n, del, "w", "author"), attr(n, del, "w", "date"))) continue;
    if (childElements(t, del).length === 1) out.push({ ...elementRange(t, del), text: xml });
    else out.push({ ...range, text: `</${tagName(t, del)}>${xml}${reopenTags(t, [del], fresh)}` });
  }
  return out;
}

/** `doc`, a batch's tracked writing, with the reference of every comment that keeps living words out of its deletions. */
export function referencesKept(doc: OpenDocument, ctx: Pick<ApplyContext, "mode" | "stamp" | "floor">): { readonly doc: OpenDocument; readonly parts: PartName[] } {
  const now = readDocument(doc);
  if (now.comments.size === 0) return { doc, parts: [] };
  const ids = new RevisionIds(idFloor(doc, ctx.floor));
  const edits = now.stories.flatMap(({ part, named: n, scope }) => {
    const splices = scope === "cmt" ? [] : splicesIn(n, ctx, () => ids.unrecorded());
    return splices.length === 0 ? [] : [{ part, text: spliceXml(n.t.source, splices) }];
  });
  const r = edits.length === 0 ? null : replaceParts(doc, edits);
  return r?.ok === true ? { doc: r.doc, parts: edits.map((e) => e.part) } : { doc, parts: [] };
}
