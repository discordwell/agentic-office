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

/** The sections a deletion joins, each by its properties' token. */
export interface Joining {
  /** Whether the break that holds these properties goes too. */
  readonly gone: (sect: number) => boolean;
  /** Whether the section these properties end holds something once the breaks are gone. */
  readonly holds: (sect: number) => boolean;
}
/** What pages that hold something would show the next section's own of, in place of theirs. */
interface Lost {
  readonly lost: "next_header" | "next_footer" | "next_header_footer";
}
const ALONE: Joining = { gone: () => false, holds: () => true };

const referencesIn = (n: Named, sect: number): number[] =>
  children(n, sect).filter((r) => REFERENCES.has(n.name[r] ?? ""));
const kindOf = (n: Named, r: number): string =>
  `${n.name[r]}|${attr(n, r, "w", "type") ?? "default"}`;

/**
 * Where reference r of a deleted break goes: the first section after it whose break stays; "dropped" where a section
 * on the way names the same part, or has its own of that kind and the pages before it hold nothing; "lost" where they
 * hold something.
 */
function placeOf(n: Named, sect: number, r: number, joining: Joining): number | "dropped" | "lost" {
  const kind = kindOf(n, r);
  const part = (x: number): string | null => attr(n, x, "r", "id") ?? null;
  let held = joining.holds(sect);
  let named = false;
  let next = sect;
  for (;;) {
    next = nextSection(n, n.t.parent[n.t.parent[next] ?? -1] ?? -1);
    if (next < 0) return "lost";
    const own = referencesIn(n, next).find((x) => kindOf(n, x) === kind);
    if (own !== undefined && part(own) !== part(r)) return held ? "lost" : "dropped";
    named ||= own !== undefined;
    if (!joining.gone(next)) return named ? "dropped" : n.t.kind[next] === TOKEN.start ? next : "lost";
    held ||= joining.holds(next);
  }
}

/** The references of a deleted break that go no further. */
export const droppedOf = (n: Named, sect: number, joining: Joining): number[] =>
  referencesIn(n, sect).filter((r) => placeOf(n, sect, r, joining) === "dropped");

/**
 * A deleted break's header and footer references go to the next section whose break stays, where it has none of their
 * kind: a section with none shows the one before it, so the joined pages show what they showed. Null when none has to
 * go on; `lost` when pages that hold something would show the next section's own instead.
 */
export function carried(n: Named, sect: number, joining: Joining = ALONE): Carry | null | Lost {
  const on: number[] = [];
  const lost = new Set<string>();
  let into = -1;
  for (const r of referencesIn(n, sect)) {
    const place = placeOf(n, sect, r, joining);
    if (place === "lost") lost.add(n.name[r] ?? "");
    else if (place !== "dropped") {
      into = place;
      on.push(r);
    }
  }
  if (lost.size === 2) return { lost: "next_header_footer" };
  if (lost.size === 1) return { lost: lost.has("w:headerReference") ? "next_header" : "next_footer" };
  if (on.length === 0) return null;
  const xml = on.map((r) => n.t.source.slice(elementRange(n.t, r).from, elementRange(n.t, r).to));
  return { into, at: n.t.start[into + 1] ?? 0, xml: xml.join("") };
}
