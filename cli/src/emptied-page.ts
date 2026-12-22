// A page that the text before runs onto and that a page break then leaves mostly empty: what is said of it, with the
// line or the words that make the break. Fewer lines alone there have a note of their own (page-tails.ts).
import { asked, nameOf, type Laid, type PageNote } from "./page-note.ts";
import { breaksPage, type BodyLine } from "./page-lines.ts";
import { tails, type Tail } from "./page-tails.ts";

/** A page whose text ends above this share of its height is mostly empty. */
const EMPTY = 0.5;

/** Whether the file starts its parts on pages of their own: another heading than the one at `at` follows a page break. */
const inParts = (lines: readonly BodyLine[], at: number): boolean =>
  lines[at]?.heading !== undefined &&
  lines.some((l, next) => {
    if (l.heading === undefined || next === at) return false;
    const last = lines.slice(0, next).findLastIndex((x) => x.draws.words.length > 0);
    return last >= 0 && asked(lines, { page: 0, last, next, within: false });
  });

/** How far down its page a tail's last line ends, as a share of the height; null where the drawing gives no places. */
function footOf({ pages, placing }: Laid, t: Tail): number | null {
  const feet = (pages[t.at]?.feet ?? []).filter((_, k) => placing.body[t.at]?.[k] === true);
  return feet.length === 0 ? null : Math.max(...feet);
}

/** What makes the break after a tail and what is left without it, for a break one line of the folder writes. */
function breakOf(lines: readonly BodyLine[], t: Tail, then: number): Pick<PageNote, "seen" | "fix"> | null {
  const line = lines.slice(t.on.at(-1), then).findIndex((l) => breaksPage(l) && l.words.startsWith("page break"));
  const goes = "goes on under it, where it need not start on a page of its own";
  if (line >= 0)
    return {
      seen: `the ⟦page break⟧ line ${nameOf(lines, line + (t.on.at(-1) ?? 0))}`,
      fix: `Without that line, what follows ${goes}`,
    };
  return lines[then]?.ownBreak === true
    ? { seen: `[page break before] on ${nameOf(lines, then)}`, fix: `Without those words, that line ${goes}` }
    : null;
}

/** Each such page, for ao look; not where each part of the file starts a page, as chapters do. */
export function emptiedNotes(laid: Laid): PageNote[] {
  const { lines, pages } = laid;
  return tails(laid).flatMap((t): PageNote[] => {
    const foot = footOf(laid, t);
    if (t.then === undefined || t.blank || t.count <= t.few || foot === null || foot >= EMPTY) return [];
    const by = inParts(lines, t.then) ? null : breakOf(lines, t, t.then);
    if (by === null) return [];
    const page = pages[t.at]?.page ?? 0;
    return [
      {
        key: `emptied before ${nameOf(lines, t.then)}`,
        page,
        at: `page ${page}`,
        seen: `its text ends ${Math.round(foot * 100)}% of the way down, and ${by.seen} leaves the rest of the page empty`,
        fix: by.fix,
      },
    ];
  });
}
