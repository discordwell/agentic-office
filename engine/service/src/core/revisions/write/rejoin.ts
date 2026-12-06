// The halves of a revision split in two (read/halves.ts) that a decision left side by side, such as another author's
// insertion once the turn's insertion between them is rejected, are one element again under the first half's id: the
// change reads as it was before the split.
import type { RawEntry } from "../registry/index.ts";
import { attr, type Named } from "../../wml/index.ts";
import { TOKEN, tokenText, type XmlSplice } from "../../xml/index.ts";

const HALVES = new Set(["w:ins", "w:del"]);

/** The start tags of every w:ins and w:del of the part, by w:id. */
function startsById(n: Named): Map<string, number[]> {
  const out = new Map<string, number[]>();
  for (let i = 0; i < n.t.count; i++)
    if (n.t.kind[i] === TOKEN.start && HALVES.has(n.name[i] ?? "")) {
      const id = attr(n, i, "w", "id") ?? "";
      out.set(id, [...(out.get(id) ?? []), i]);
    }
  return out;
}

/** The splice that joins element `a` to its next sibling `b`, when only white space lies between them. */
function joined(n: Named, a: number, b: number): XmlSplice | null {
  const t = n.t;
  const end = t.pair[a] ?? -1;
  if (end < 0 || t.parent[b] !== t.parent[a]) return null;
  for (let i = end + 1; i < b; i++)
    if (t.kind[i] !== TOKEN.text || tokenText(t, i).trim() !== "") return null;
  return { from: t.start[end] ?? 0, to: t.start[b + 1] ?? 0, text: "" };
}

/** The splices that join each pair of an entry's halves with nothing but white space between them. */
export function rejoinSplices(n: Named, entries: readonly RawEntry[]): XmlSplice[] {
  const byId = startsById(n);
  const out: XmlSplice[] = [];
  for (const e of entries) {
    const name = e.elements[0]?.name ?? "";
    if (e.elements.length < 2 || !HALVES.has(name)) continue;
    const els = [...new Set(e.elements.map((f) => f.id))]
      .flatMap((id) => byId.get(id) ?? [])
      .filter((i) => n.name[i] === name)
      .sort((a, b) => a - b);
    for (let k = 0; k + 1 < els.length; k++) {
      const s = joined(n, els[k] ?? -1, els[k + 1] ?? -1);
      if (s !== null) out.push(s);
    }
  }
  return out;
}
