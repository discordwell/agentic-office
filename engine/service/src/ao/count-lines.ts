// The receipt's line on the tracked changes and comments a saved file holds, which a count in the reply quotes; and
// that line once the save's turns of its own, as the one that brings a table of contents to the headings, wrote more.
import { plural } from "@agentic-office/contracts/view";
import type { ReviewCount } from "./track.ts";

/** At most this many authors of the file's tracked changes are named; the rest are counted. */
const AUTHORS = 3;

/** Whose the counted changes are: " by A", ", all by A" after two kinds, or "; 2 by A, 1 by B", the most first. */
function whose(authors: ReadonlyMap<string, number>, kinds: number): string {
  const by = [...authors]
    .sort((a, b) => b[1] - a[1])
    .map(([who, n]) => ({ n, who: who === "" ? "no name" : who }));
  const [one] = by;
  if (one !== undefined && by.length === 1) return `${kinds > 1 ? ", all" : ""} by ${one.who}`;
  const rest = by.slice(AUTHORS);
  const more = rest.reduce((sum, x) => sum + x.n, 0);
  return `; ${[
    ...by.slice(0, AUTHORS).map((x) => `${x.n} by ${x.who}`),
    ...(rest.length === 0 ? [] : [`${more} by ${plural(rest.length, "other")}`]),
  ].join(", ")}`;
}

/**
 * The saved file's tracked changes and comments as the file holds them, which a count in the reply quotes: the
 * receipt's changes are changed lines, not those. Whose they are is said too: a change that was there before the
 * session is another person's to answer for.
 */
export function countLines(c: ReviewCount | null): string[] {
  if (c === null) return [];
  const kinds = [
    c.insertions > 0 ? plural(c.insertions, "insertion") : "",
    c.deletions > 0 ? plural(c.deletions, "deletion") : "",
    c.moves > 0 ? `${c.moves} moved` : "",
    c.formats > 0 ? plural(c.formats, "format change") : "",
  ].filter((k) => k !== "");
  const tracked = c.insertions + c.deletions + c.moves + c.formats;
  const parts = [
    tracked > 0
      ? `${plural(tracked, "tracked change")} (${kinds.join(", ")}${whose(c.authors, kinds.length)})`
      : "",
    c.comments > 0 ? plural(c.comments, "comment") : "",
    c.replies > 0 ? plural(c.replies, "reply", "replies") : "",
  ].filter((k) => k !== "");
  const last = parts.pop();
  const all = parts.length === 0 ? last : `${parts.join(", ")} and ${last}`;
  return last === undefined
    ? []
    : [`The saved file holds ${all}: a count of them in your reply takes these.`];
}

/** `receipt`, whose count is `was`, with the count `now` the file holds after what the save wrote since. */
export function recounted(receipt: string, was: ReviewCount | null, now: ReviewCount | null): string {
  const [old] = countLines(was);
  const [line] = countLines(now);
  if (line === undefined || line === old) return receipt;
  if (old !== undefined) return receipt.replace(old, () => line);
  const [saved = "", ...rest] = receipt.split("\n");
  return [saved, line, ...rest].join("\n");
}
