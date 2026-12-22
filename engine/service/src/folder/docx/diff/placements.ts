// A header-footer.md line's [section 1 · footer] says where its header or footer shows; it is no style. A new line
// with the placement of the lines it stands among goes among them, like them (like.ts reads the placement as their
// tag). Another placement is another header's or footer's, so the line is refused with where it goes: beside that
// one's lines, or, where the section shows the one before it, the section line in body.md that gives the section its
// own. A section that draws none of that kind, or no first page of its own, or whose line in body.md asks its own in
// the same save (own-made.ts), is given one with the line's words (made.ts). Even pages that draw no header and
// footer of their own show the kind every page shows. A word after a line's placement that is no look is refused: a
// header's or footer's line sets no style, and its section's page numbers restart on the section's line.
import type { FolderLine, OwnPages } from "@agentic-office/contracts/folder";
import { HEADER_FOOTER_FILE } from "../parse/file.ts";
import type { BaseView } from "./base.ts";
import { tagOf } from "./block.ts";
import { lineText } from "./line.ts";
import { problem, type Refusal } from "./problems.ts";
import type { Entry, NewPlace, Seq, Sink } from "./seq.ts";

const PLACE = /^sections? (\d+)(?:, \d+)*$/u;

/** A line's placement, "section 2 · footer", from its first two [ ] words; null when it names none. */
export function placementOf(meta: readonly string[]): string | null {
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

/** The sections a line's placement names, from 1, when its story is of `kind`. */
export function shownOn(line: FolderLine | undefined, kind: string): number[] {
  const meta: readonly string[] = line?.kind === "block" ? line.meta : [];
  const [where = "", kinds = ""] = meta;
  if (!PLACE.test(where) || !kinds.split(", ").includes(kind)) return [];
  return (where.match(/\d+/gu) ?? []).map(Number);
}
const sectionsOf = (e: Entry, kind: string): number[] => shownOn(e.base?.line, kind);

/**
 * Whether a story of `kind` shows on section `section`: a base line's placement names it there or on a section before,
 * which a section the base does not hold (one this save's new breaks make) shows until it has its own.
 */
const showsOn = (seq: Seq, section: number, kind: string): boolean =>
  seq.entries.some((e) => sectionsOf(e, kind).some((s) => s <= section));

const refusal = (said: string): Refusal => ({
  code: "not_expressible",
  capability: "format_change",
  said,
});

/**
 * Why a first page or even pages draw no header or footer of their own: Word draws a first-page one only in a
 * section with Different First Page (w:titlePg), an even-page one only under Different Odd & Even Pages
 * (w:evenAndOddHeaders), ISO 29500 §17.10.5 and §17.10.1; null where they do. A section the base does not hold has
 * no different first page, as a new break leaves the part after it (core/ops/section-breaks.ts).
 */
function noOwnPage(own: OwnPages | undefined, section: number, page: string): string | null {
  if (own === undefined) return null;
  if (page === "first-page " && !own.first.includes(section))
    return `Section ${section} has no different first page, which a line of one section's first-page header gives it, so its first page shows`;
  if (page === "even-page " && !own.even)
    return `The document does not set even pages apart, and a save cannot, so section ${section}'s even pages show`;
  return null;
}

/** Where words for the pages of section `section` that show its `story` go, as a way that works. */
function everyPage(seq: Seq, section: number, story: string): string {
  const own = seq.entries.find((e) => sectionsOf(e, story)[0] === section)?.base?.line;
  if (own?.kind === "block")
    return `Write the words on the lines of its ${story}, [${own.meta.slice(0, 2).join(" · ")}].`;
  if (!showsOn(seq, section, story))
    return `It shows no ${story} either, and a save cannot make one where none shows: leave this line out.`;
  return `To change what it shows, give section ${section} its own ${story}: write own ${story} in the [ ] of the line in body.md where section ${section} ends, and save; header-footer.md then shows its lines, a copy to edit.`;
}

function unshown(view: BaseView, seq: Seq, place: string): Refusal {
  const [where = "", kind = ""] = place.split(" · ");
  const [, page = "", story = kind] = /^(first-page |even-page )?(.*)$/u.exec(kind) ?? [];
  const section = Number(/\d+/u.exec(where)?.[0] ?? "0");
  const none = noOwnPage(view.base.ownPages, section, page);
  if (none !== null)
    return refusal(`${none} the ${story} its other pages show. ${everyPage(seq, section, story)}`);
  if (!showsOn(seq, section, kind))
    return refusal(
      `Section ${section} shows no ${kind}, and a save cannot make one where none shows: leave this line out.`,
    );
  return refusal(
    `No line of header-footer.md is the ${kind} of ${where}: it shows the one before it. To give it its own, write own ${story} in the [ ] of the line in body.md where ${where} ends, its ⟦section break⟧ or ⟦end of the document⟧, and save; header-footer.md then shows its lines, a copy to edit.`,
  );
}

/**
 * The header or footer a new line's placement names, which its section draws none of, or shows from the section
 * before and asks its own of in this save (`owning`, own-made.ts), and the save makes; null where the section draws
 * one, or the placement names no one section or an even-page one.
 */
function newPlace(
  view: BaseView,
  seq: Seq,
  place: string,
  owning: ReadonlySet<string>,
): NewPlace | null {
  const [where = "", kind = ""] = place.split(" · ");
  const m = /^section (\d+)$/u.exec(where);
  const k = /^(first-page )?(header|footer)$/u.exec(kind);
  const marks = [...view.base.blocks.values()].filter(
    (b) => b.block.scope === "body" && b.block.kind === "section_mark",
  );
  const section = Number(m?.[1] ?? "0");
  if (k === null || section < 1 || section > marks.length + 1) return null;
  const which = k[2] === "footer" ? "footer" : "header";
  const shows = showsOn(seq, section, which) && !owning.has(`${section} ${which}`);
  if (k[1] === undefined) return shows ? null : { section, story: { which, pages: "every" } };
  const drawn = seq.entries.some((e) => sectionsOf(e, kind).includes(section));
  return drawn ? null : { section, story: { which, pages: "first" } };
}

/** A word that means a restart of the page numbers, and the number it starts from, "page numbers restart at 5". */
const RESTARTS = /\brestart|\bpage numbers?\b.*\d/iu;

/** The refusal of `word`, typed after a line's placement [`where` · `kind`] and no look of it. */
function noLook(word: string, where: string, kind: string): Refusal {
  const tag = `[${where} · ${kind}]`;
  if (!RESTARTS.test(word))
    return refusal(
      `[${word}] is no word a header's or footer's line takes: after ${tag} its [ ] holds a look, as 9 pt or right-aligned, and no style.`,
    );
  const from = /\d+/u.exec(word)?.[0] ?? "1";
  const ends = where.startsWith("sections") ? "the section you mean" : where;
  return refusal(
    `[${word}]: page numbers restart on the section's line, not on its ${kind}: write page numbers from ${from} in the [ ] of the line in body.md where ${ends} ends, its ⟦section break⟧ or ⟦end of the document⟧, and leave this line's [ ] as ${tag}.`,
  );
}

/** Whether the line's words after its placement hold one that is no look and that its base line has not: refused. */
function wordRefused(e: Entry, out: Sink): boolean {
  if (e.line.kind !== "block" || placementOf(e.line.meta) === null) return false;
  const had: readonly string[] = e.base?.line.kind === "block" ? e.base.line.meta : [];
  const [where = "", kind = "", ...rest] = e.line.meta;
  const word = tagOf(rest.filter((w) => !had.includes(w)));
  if (word === null) return false;
  const without = { ...e.line, meta: e.line.meta.filter((w) => w !== word) };
  const said = noLook(word, where, kind);
  out.problems.push(problem(said, e.line.at, lineText(e.line), lineText(without)));
  e.refused = true;
  return true;
}

const NO_PLACE = refusal("The file has no header or footer yet, so a line here says which it is and of what section.");

/** The line as the footer's where it holds a page's number, else the header's. */
function placedAs(line: FolderLine & { readonly kind: "block" }): string {
  const paged = line.text.some((t) => t.t === "atom" && /^⟦field (?:PAGE|NUMPAGES)\b/u.test(t.token));
  return lineText({ ...line, meta: ["section 1", paged ? "footer" : "header", ...line.meta] });
}

/**
 * Each new line whose placement is not that of the lines it stands among: a header or footer its section draws none
 * of, or asks its own of in this save (`owning`), is made (made.ts), any other line refused (see above), as is a line
 * with a word after its placement that is no look.
 */
export function readPlacements(
  view: BaseView,
  seq: Seq,
  out: Sink,
  owning: ReadonlySet<string> = new Set(),
): void {
  if (seq.group !== HEADER_FOOTER_FILE) return;
  seq.entries.forEach((e, k) => {
    if (e.refused || e.line.kind !== "block" || wordRefused(e, out) || e.base !== null) return;
    const place = placementOf(e.line.meta);
    if (place === null && among(seq, k) === null) {
      out.problems.push(problem(NO_PLACE, e.line.at, lineText(e.line), placedAs(e.line)));
      e.refused = true;
    }
    if (place === null || place === among(seq, k)) return;
    const last = seq.entries.findLast((x) => baseOf(x) === place)?.base?.anchor;
    const made = last === undefined ? newPlace(view, seq, place, owning) : null;
    if (made !== null) {
      e.made = made;
      return;
    }
    const said = last === undefined ? unshown(view, seq, place) : elsewhere(place, last);
    out.problems.push(problem(said, e.line.at, lineText(e.line), null));
    e.refused = true;
  });
}
