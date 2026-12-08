// A header-footer.md line's [section 1 · footer] says where its header or footer shows; it is no style. A new line
// with the placement of the lines it stands among goes among them, like them (like.ts reads the placement as their
// tag). Another placement is another header's or footer's, so the line is refused with where it goes: beside that
// one's lines, or, where the section shows the one before it, the section line in body.md that gives the section its
// own. A section that shows none of that kind gets none: a new empty one is not built.
import { HEADER_FOOTER_FILE } from "../parse/file.ts";
import { lineText } from "./line.ts";
import { problem, type Refusal } from "./problems.ts";
import type { Entry, Seq, Sink } from "./seq.ts";

const PLACE = /^sections? (\d+)(?:, \d+)*$/u;

/** A line's placement, "section 2 · footer", from its first two [ ] words; null when it names none. */
function placementOf(meta: readonly string[]): string | null {
  const [where, kind] = meta;
  return where !== undefined && kind !== undefined && PLACE.test(where)
    ? `${where} · ${kind}`
    : null;
}

const baseOf = (e: Entry | undefined): string | null =>
  e?.base?.line.kind === "block" ? placementOf(e.base.line.meta) : null;

/** The placement of the lines entry k stands among: the nearest base line's above it, else below. */
function among(seq: Seq, k: number): string | null {
  for (let j = k - 1; j >= 0; j--) if (seq.entries[j]?.base !== null) return baseOf(seq.entries[j]);
  for (let j = k + 1; j < seq.entries.length; j++)
    if (seq.entries[j]?.base !== null) return baseOf(seq.entries[j]);
  return null;
}

const elsewhere = (place: string, last: string): Refusal => ({
  code: "not_expressible",
  capability: "format_change",
  said: `[${place}] names other lines' header or footer: write this line among them, after {${last}}.`,
});

/**
 * Whether a story of `kind` shows on section `section`: a base line's placement names it there or on a section before,
 * which a section the base does not hold (one this save's new breaks make) shows until it has its own.
 */
function showsOn(seq: Seq, section: string, kind: string): boolean {
  return seq.entries.some((e) => {
    const meta: readonly string[] = e.base?.line.kind === "block" ? e.base.line.meta : [];
    const [where = "", kinds = ""] = meta;
    const sections: readonly string[] = PLACE.test(where) ? (where.match(/\d+/gu) ?? []) : [];
    return sections.some((s) => Number(s) <= Number(section)) && kinds.split(", ").includes(kind);
  });
}

function unshown(seq: Seq, place: string): Refusal {
  const [where = "", kind = ""] = place.split(" · ");
  const words = kind.includes("header") ? "own header" : "own footer";
  const section = /\d+/u.exec(where)?.[0] ?? "";
  if (!showsOn(seq, section, kind))
    return {
      code: "not_expressible",
      capability: "format_change",
      said: `Section ${section} shows no ${kind}, and a save cannot make one where none shows: leave this line out.`,
    };
  return {
    code: "not_expressible",
    capability: "format_change",
    said: `No line of header-footer.md is the ${kind} of ${where}: it shows the one before it. To give it its own, write ${words} in the [ ] of the line in body.md where ${where} ends, its ⟦section break⟧ or ⟦end of the document⟧, and save; header-footer.md then shows its lines, a copy to edit.`,
  };
}

/** Each new line whose placement is not that of the lines it stands among, refused (see above). */
export function readPlacements(seq: Seq, out: Sink): void {
  if (seq.group !== HEADER_FOOTER_FILE) return;
  seq.entries.forEach((e, k) => {
    if (e.base !== null || e.refused || e.line.kind !== "block") return;
    const place = placementOf(e.line.meta);
    if (place === null || place === among(seq, k)) return;
    const last = seq.entries.findLast((x) => baseOf(x) === place)?.base?.anchor;
    const said = last === undefined ? unshown(seq, place) : elsewhere(place, last);
    out.problems.push(problem(said, e.line.at, lineText(e.line), null));
    e.refused = true;
  });
}
