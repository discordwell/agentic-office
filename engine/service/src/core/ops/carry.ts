// A section break's header and footer references, carried to the next section when the break goes: by a deletion
// of its line (drop.ts), or by a review that takes its paragraph mark away (revisions/write/merges.ts).
import { attr, child, children, type Named } from "../wml/index.ts";
import { elementRange, TOKEN } from "../xml/index.ts";

/** Markup a deletion puts in the next section's properties (`into`, a token), at a source offset. */
export interface Carry {
  readonly into: number;
  readonly at: number;
  readonly xml: string;
}

const REFERENCES: ReadonlySet<string> = new Set(["w:headerReference", "w:footerReference"]);

/** The section properties after paragraph p's: the next paragraph's that holds them, or the body's own; -1 for none. */
export function nextSection(n: Named, p: number): number {
  for (const x of children(n, n.t.parent[p] ?? -1)) {
    if (x <= p) continue;
    if (n.name[x] === "w:sectPr") return x;
    const pPr = n.name[x] === "w:p" ? child(n, x, "w:pPr") : -1;
    const s = pPr < 0 ? -1 : child(n, pPr, "w:sectPr");
    if (s >= 0) return s;
  }
  return -1;
}

/**
 * A deleted break's header and footer references go to the next section, where it has none of their kind: a section
 * with none shows the one before it, so the joined pages show what they showed. Null for a break with none; "lost"
 * when the next section has its own of that kind.
 */
export function carried(n: Named, sect: number, p: number): Carry | null | "lost" {
  const next = nextSection(n, p);
  const refs = children(n, sect).filter((r) => REFERENCES.has(n.name[r] ?? ""));
  if (refs.length === 0) return null;
  if (next < 0 || n.t.kind[next] !== TOKEN.start) return "lost";
  const key = (r: number): string => `${n.name[r]}|${attr(n, r, "w", "type") ?? "default"}`;
  const has = new Set(
    children(n, next)
      .filter((r) => REFERENCES.has(n.name[r] ?? ""))
      .map(key),
  );
  if (refs.some((r) => has.has(key(r)))) return "lost";
  const xml = refs.map((r) => n.t.source.slice(elementRange(n.t, r).from, elementRange(n.t, r).to));
  return { into: next, at: n.t.start[next + 1] ?? 0, xml: xml.join("") };
}
