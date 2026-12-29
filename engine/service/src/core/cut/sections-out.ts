// The ends of sections that a change of a cut takes out of the long file, and that come back. A cut shows a section without
// the headers and footers that it has no line of, and then without a first page of its own (sections.ts). So more goes with a
// section's end than the small file said: what the section after it shows only by going on from it stays, and all of the
// section is kept for the end that comes back.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { namedXml } from "../join/parts.ts";
import { SECT_ORDER } from "../join/sections.ts";
import { placed } from "../join/source.ts";
import { relationshipsOf, type Relationship } from "../opc/index.ts";
import { attr, child, children, namedPart, placesOf, referencesOf, relTypeIs, sectionProps, type Named } from "../wml/index.ts";
import { elementRange, spliceXml } from "../xml/index.ts";
import { markupOf, wordsOf } from "./align.ts";

/** A section's end that went, with its line or from it. */
export interface SectionOut {
  /** The line that ended the section, by its key (found.ts). */
  readonly line: string;
  /** The section's properties as the long file had them. */
  readonly section: string;
  /** The headers and footers that the section after it names since, as "w:headerReference default". */
  readonly on: readonly string[];
  /** The line is none of the cut's, which had the end in a paragraph of its own: the line stays, and the end comes back to it. */
  readonly beside?: true | undefined;
}

/** What a header or footer reference is of: "w:headerReference default". */
export const kindOf = (n: Named, ref: number): string => `${n.name[ref] ?? ""} ${attr(n, ref, "w", "type") ?? "default"}`;

/**
 * The references that go on with the ends of the sections `out`, by the section after them, which has none of the kind: a
 * section without one shows that of the section before it, and Word gives it to the next when the end between them goes.
 */
export function goingOn(n: Named, out: ReadonlySet<number>): Map<number, number[]> {
  const on = new Map<number, number[]>();
  let from = new Map<string, number>();
  for (const sect of sectionProps(n)) {
    const own = referencesOf(n, sect);
    if (out.has(sect)) {
      for (const ref of own) from.set(kindOf(n, ref), ref);
      continue;
    }
    const has = new Set(own.map((ref) => kindOf(n, ref)));
    const refs = [...from].flatMap(([kind, ref]) => (has.has(kind) ? [] : [ref]));
    if (refs.length > 0) on.set(sect, refs);
    from = new Map();
  }
  return on;
}

/** What the cut may show another way than the long file, or not at all. */
const OWN_WAY = /^w:(?:(?:header|footer)Reference|titlePg|printerSettings|(?:foot|end)notePr)$/u;

/**
 * The properties `sect` that come back with a line, as the long file `n` had them before: all of `had`, and what somebody
 * made another since. `lacks`: without a header or footer that it had, which is out of the file. Null where these are none
 * that can be read there.
 */
export function asBefore(n: Named, rels: readonly Relationship[], had: string, j: Named, sect: number): { readonly text: string; readonly lacks: boolean } | null {
  const root = n.t.source.slice(n.t.start[n.t.root] ?? 0, n.t.start[n.t.root + 1] ?? 0);
  const name = /^<([^\s/>]+)/u.exec(root)?.[1] ?? "";
  let was: Named;
  try {
    was = namedXml(`${root}${had}</${name}>`);
  } catch {
    return null;
  }
  const own = child(was, was.t.root, "w:sectPr");
  if (own < 0) return null;
  const { from } = elementRange(was.t, own);
  const leads = (ref: number): boolean => rels.some((r) => r.id === attr(was, ref, "r", "id") && r.part !== null && (relTypeIs(r.type, "header") || relTypeIs(r.type, "footer")));
  const kids = children(was, own);
  const now = children(j, sect).filter((x) => !OWN_WAY.test(j.name[x] ?? ""));
  const lacks = referencesOf(was, own).some((ref) => !leads(ref));
  const isSame = now.every((x) => kids.some((k) => markupOf(was, k) === markupOf(j, x)));
  const refs = referencesOf(was, own);
  if (isSame) {
    const lost = refs.filter((ref) => !leads(ref)).map((ref) => { const r = elementRange(was.t, ref); return { from: r.from - from, to: r.to - from, text: "" }; });
    return { text: spliceXml(markupOf(was, own), lost), lacks };
  }
  // Another paper or the like, given to it on the way: that, and what the cut had not shown.
  const has = new Set(referencesOf(j, sect).map((ref) => kindOf(j, ref)));
  const isLeftOut = (k: number): boolean => (was.name[k] === "w:titlePg" ? child(j, sect, "w:titlePg") < 0 : refs.includes(k) && leads(k) && !has.has(kindOf(was, k)));
  const more = kids.filter(isLeftOut).map((k) => ({ name: was.name[k] ?? "", xml: markupOf(was, k) }));
  const { from: start } = elementRange(j.t, sect);
  return { text: spliceXml(markupOf(j, sect), placed(j, sect, children(j, sect), more, SECT_ORDER).map((s) => ({ ...s, from: s.from - start, to: s.to - start }))), lacks };
}

/** The words of each header and footer that sections named in the part `was` and none does in `now`. */
export function unshownIn(long: OpenDocument, part: PartName, was: Named | undefined, now: Named | undefined): string[] {
  if (was === undefined || now === undefined) return [];
  const named = (n: Named): Set<string | undefined> => new Set(["w:headerReference", "w:footerReference"].flatMap((name) => placesOf(n, name).map((ref) => attr(n, ref, "r", "id"))));
  const still = named(now);
  const gone = relationshipsOf(long, part).filter((r) => named(was).has(r.id) && !still.has(r.id));
  return gone.flatMap((r) => {
    const n = namedPart(long, r.part);
    const words = n === null ? "" : wordsOf(n, n.t.root).trim();
    return words === "" ? [] : [words];
  });
}
