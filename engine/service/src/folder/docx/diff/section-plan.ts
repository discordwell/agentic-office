// What a save's section lines are read against once its new breaks are made. A new break ends the first part of the
// section it goes into, which keeps the section's own headers and footers; each part after it follows the one before,
// as Word's Insert > Break > Section and python-docx's add_section_break leave it (core/ops/section-breaks.ts). So each
// line's link words are read against what its part would show, and own words ask for a copy wherever the part would
// follow the one before: the line where a section ends decides what it shows.
import type { FolderSwitches } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import type { Anchored, BaseView } from "./base.ts";
import { readSetupWords, type SetupWords } from "./section-words.ts";
import { endOfBase, isSectionLine, newSection } from "./sections.ts";
import type { Entry, Seq } from "./seq.ts";

export type Links = Pick<SetupWords, "header" | "footer">;
const OWN: Links = { header: "own", footer: "own" };
const LINKED: Links = { header: "linked", footer: "linked" };

/** The end line's place in SectionPlan.links. */
export const END = -1;

export interface SectionPlan {
  /**
   * What a section line's part shows once the save's breaks are made, before its words: each new break's, and each
   * kept line's whose section a new break splits, by the line's entry; the end line's at END.
   */
  readonly links: ReadonlyMap<number, Links>;
  /**
   * A block of the last part, which the end line's set_section names: a kept one, else the entry of the first new line
   * after the last section line; where the last part keeps or makes none, the break it follows (`after`), null for none.
   */
  readonly last:
    | { readonly anchor: AnchorId; readonly after?: true }
    | { readonly entry: number }
    | null;
}

const real = (e: Entry | undefined): e is Entry => e !== undefined && !e.refused;
/** A kept block where its line stands: not a refused move's, nor a table moved whole. */
const kept = (e: Entry): boolean =>
  e.base !== null && !e.refused && e.away !== true && e.relocated === undefined;

/** Why a new break at entry k leaves a section with nothing in it, which Word prints as a blank page; null: none. */
export function emptySection(seq: Seq, k: number): string | null {
  let above: Entry | undefined;
  for (let j = k - 1; j >= 0 && above === undefined; j--)
    if (real(seq.entries[j])) above = seq.entries[j];
  if (above === undefined)
    return "A section break ends the lines above it, and no line is above it.";
  if (isSectionLine(above.line))
    return "A section break right after another leaves a section with nothing in it, which Word prints as a blank page.";
  const next = seq.entries.slice(k + 1).find(real);
  if (next !== undefined && next.base !== null && isSectionLine(next.line))
    return "A section break right before another leaves a section with nothing in it, which Word prints as a blank page.";
  const below = seq.entries.slice(k + 1).some((e) => real(e) && !isSectionLine(e.line));
  return below
    ? null
    : "A section break needs lines after it: the body's last section is what follows it.";
}

function linksOf(line: Anchored | undefined): Links {
  if (line?.kind !== "fixed") return {};
  const { header, footer } = readSetupWords(line.meta ?? []).words;
  return {
    ...(header === undefined ? {} : { header }),
    ...(footer === undefined ? {} : { footer }),
  };
}

/** What names the last part, which entry `start` ends the one before: SectionPlan.last. */
function lastPart(seq: Seq, start: number): SectionPlan["last"] {
  const at = (is: (e: Entry) => boolean): number => seq.entries.findIndex((e, k) => k > start && real(e) && !isSectionLine(e.line) && is(e));
  const keep = seq.entries[at(kept)]?.base;
  if (keep !== undefined && keep !== null) return { anchor: keep.anchor };
  const made = at((e) => e.base === null);
  if (made >= 0) return { entry: made };
  const mark = seq.entries[start]?.base;
  return mark === undefined || mark === null ? null : { anchor: mark.anchor, after: true };
}

export function sectionPlan(view: BaseView, seq: Seq, sw: FolderSwitches): SectionPlan {
  const links = new Map<number, Links>();
  if (seq.group !== "body") return { links, last: null };
  // With no new break among the lines every link word stays as it is.
  if (!seq.entries.some((e) => e.base === null && isSectionLine(e.line)))
    return { links, last: lastPart(seq, seq.entries.findLastIndex((e) => kept(e) && e.base?.block.kind === "section_mark")) };
  const of = new Map<AnchorId, number>();
  const said: Links[] = [];
  for (const b of view.groups.get("body") ?? []) {
    of.set(b.anchor, said.length);
    if (b.block.kind === "section_mark") said.push(linksOf(b.line));
  }
  said.push(linksOf(endOfBase(view)?.line));
  const split = new Set<number>();
  // What a new break's part shows: the first section's own, as no section is before it; the section's as it was; or,
  // after another new break in its section, the one before's.
  const shows = (i: number): Links => (split.has(i) ? LINKED : i === 0 ? OWN : (said[i] ?? {}));
  let at = 0;
  let start = -1;
  seq.entries.forEach((e, k) => {
    const b = e.base;
    if (!real(e) || (b !== null && !kept(e))) return;
    if (b === null) {
      if (!isSectionLine(e.line)) return;
      if ("refused" in newSection(e.line, sw, {}) || emptySection(seq, k) !== null) return;
      links.set(k, shows(at));
      split.add(at);
      start = k;
      return;
    }
    const i = of.get(b.anchor) ?? at;
    at = i;
    if (b.block.kind !== "section_mark") return;
    if (split.has(i)) links.set(k, LINKED);
    start = k;
    at = i + 1;
  });
  if (split.has(said.length - 1)) links.set(END, LINKED);
  return { links, last: lastPart(seq, start) };
}
