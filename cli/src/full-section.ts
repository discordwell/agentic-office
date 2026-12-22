// A page whose text ends a section that began on an earlier one, with a line or two of room left: what ao look says of
// it, with how little makes room, and never by a style's space, which is the whole document's.
import { plural } from "@agentic-office/contracts/view";
import { breaksPage, norm, type BodyLine, type PageSpan } from "./page-lines.ts";
import type { Laid } from "./page-note.ts";
import { givesBack } from "./page-tails.ts";

/** What takes space off a page, of these lines on it; none where no line has any of its own to give back. */
export function takesSpace(lines: readonly BodyLine[]): string[] {
  const spaced = lines.find((l) => l.space !== undefined);
  return spaced === undefined
    ? []
    : [`take space off lines there that have their own, as {${spaced.anchor}} has ${spaced.space ?? ""}`];
}

/** A page whose text ends a section with at most this many lines of room left in ao's layout is named. */
const SPARE = 2;

/** Whether the line at `k` opens a page: its page break before, a page break line before it, or the body's start. */
function opensPage(lines: readonly BodyLine[], k: number): boolean {
  if (lines[k]?.pageBreak === true) return true;
  const before = lines.slice(0, k).findLast((l) => l.words !== "");
  return before === undefined || breaksPage(before);
}

/** What the text after the line at `k` ends at, a new page after it; null where the text runs on. */
function endAfter(lines: readonly BodyLine[], k: number): string | null {
  const next = lines.slice(k + 1).find((l) => l.words !== "");
  if (next === undefined) return "the document's end";
  if (next.heading !== undefined && next.pageBreak === true)
    return "the next heading, which starts a new page";
  return breaksPage(next) || next.pageBreak === true ? "a page break" : null;
}

/**
 * Each page whose text ends a section run on from an earlier page, before the document's end, a page break or a
 * heading that starts a new page, with at most SPARE lines of room left: Word sets text a little longer than ao's
 * layout and can carry the section's last entry onto a page of its own. `laid`: the pages as drawn, none where only
 * their words are known; `ends`: each page's last body line; `feet` and
 * `steps`: how far down each page its text runs and its step from line to line; `named`: pages a note names already.
 */
export function fullEnds(
  laid: Laid,
  pages: readonly number[],
  spans: readonly (PageSpan | null)[],
  ends: readonly string[],
  room: { readonly feet: readonly (number | null)[]; readonly steps: readonly (number | null)[] },
  named: ReadonlySet<number>,
): string[] {
  const { lines } = laid;
  return spans.flatMap((s, i) => {
    const prev = spans[i - 1];
    const page = pages[i] ?? 0;
    const foot = room.feet[i] ?? null;
    const step = room.steps[i] ?? null;
    if (s === null || prev === null || prev === undefined || pages[i - 1] !== page - 1) return [];
    if (foot === null || step === null || named.has(page) || opensPage(lines, s.first)) return [];
    // The page's last drawn line ends its folder line: the paragraph does not run on.
    const last = lines[s.last];
    const tail = norm(ends[i] ?? "")
      .split(" ")
      .slice(-5)
      .join(" ");
    if (last === undefined || tail === "" || !last.words.endsWith(tail)) return [];
    const after = endAfter(lines, s.last);
    const text = lines.slice(s.last).find((l) => l.foot !== undefined)?.foot;
    if (after === null || text === undefined) return [];
    const left = (text - foot) / step;
    if (left > SPARE) return [];
    const head = lines.findLast((l, k) => k <= s.last && l.heading !== undefined);
    // As much less as leaves more room than is named.
    const less = `${plural(Math.floor(SPARE - Math.max(left, 0)) + 1, "line")} less on page ${page} leaves it room${laid.pages[i] === undefined ? "" : givesBack(laid, i, s.last)}`;
    const ways = [less, ...takesSpace(lines.slice(s.first, s.last + 1))].join(", or ");
    return [
      `page ${page}: ${head === undefined ? `its text runs to ${after}` : `it ends the section {${head.anchor}} before ${after}`}, with ${left < 1 ? "less than a line" : `about ${plural(Math.round(left), "line")}`} of room left in ao's layout; Word sets text a little longer and may carry its last entry, {${last.anchor}}, onto a page of its own: where the words are yours to cut, ${ways}.`,
    ];
  });
}
