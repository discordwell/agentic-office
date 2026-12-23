// A deck's faults in words for a file whatever wrote it: the fixes of a save name lines and pieces of the folder, which
// a deck changed by a script has none of, so each names the piece by its words, and its place in inches.
import type { Finding } from "@agentic-office/service/ao/check";
import type { StillFault } from "../still-faults.ts";
import { findingOf, upper } from "./say.ts";

/** What a piece is called by its anchor: `the rectangle "Team"`. */
export type Named = (anchor: string) => string;

const SIDES: Readonly<Record<string, string>> = { x: "left edge", y: "top", h: "height", w: "width" };

/** Each form of a fix of left-faults.ts with what it asks for, in words that hold without the folder: smaller words last. */
const FORMS: readonly (readonly [RegExp, (m: readonly string[], named: Named) => string])[] = [
  [/^write `([xy]) (\S+)` for `[xy] (\S+)`(?: and `h (\S+)` for `h (\S+)`)?/iu, ([, side = "", to, was, h, wasH]) =>
    `Set its ${SIDES[side] ?? side} at ${to} in, not ${was} in${h === undefined ? "" : `, and its height at ${h} in, not ${wasH} in`}`],
  [/^write `text (\S+) pt` for `text (\S+) pt` on the `[^`]*` line, or (.*), (to keep .*)$/iu, ([, to, was, or = "", keep]) => `${upper(or)}, or set its text at ${to} pt, not ${was} pt, ${keep}`],
  [/^add `· text (\S+) pt` at its end, or (.*), (to keep .*)$/iu, ([, to, or = "", keep]) => `${upper(or)}, or set its text at ${to} pt, ${keep}`],
  [/^a smaller size keeps them on it, (as .*)$/iu, ([, as]) => `Set its text smaller, or move part of its words to another slide, ${as}`],
  [/^set its words smaller there, (as .*)$/iu, ([, as]) => `Set those words smaller, or move part of them to another slide, ${as}`],
  [/^it is (clear .*?) at `x (\S+) y (\S+) w (\S+) h (\S+)` \((.*)\)$/iu, ([, clear, x, y, w, h, corner]) => `Move it on the slide master to the ${corner}, with its left edge at ${x} in and its top at ${y} in, ${w} in wide and ${h} in high, where it is ${clear}`],
  [/^set its columns to `widths (.+?) in` on the `[^`]*` line (.*)$/iu, ([, widths, rest]) => `Set its column widths to ${widths} in ${rest}`],
  [/^write its line as `[^`]*elbow`, which goes round$/iu, () => "Lead it round the words, as an elbow connector"],
  [/^move its line above \{(\w+)\}'s, which draws it behind$/iu, ([, a = ""], named) => `Send it behind ${named(a)}`],
  [/^delete `[^`]*` from its line$/iu, () => "Take the size set on it off, so it takes its placeholder's"],
  [/^write `([wh]) (\S+)` for `[wh] (\S+)`, which keeps it whole/iu, ([, side = "", to, was]) => `Set its ${SIDES[side] ?? side} at ${to} in, not ${was} in, which keeps the word whole, or its text smaller`],
  [/^write `w (\S+)` for `w (\S+)`, which narrows its columns/iu, ([, to, was]) => `Narrow its columns to ${to} in together, from ${was} in`],
  [/^write `([wh]) (\S+)` for `[wh] (\S+)`, which keeps it on/iu, ([, side = "", to, was]) => `Set its ${SIDES[side] ?? side} at ${to} in, not ${was} in`],
  [/^write its words, (or say in your reply that it waits) for them$/iu, ([, or]) => `Fill it, ${or} to be filled`],
];

/** A place in a file of the folder, whose names are in letters, figures and hyphens. */
const IN_FOLDER = /^In (?:deck|names|master|slides\/\S+)\.md (?:lines? [\d, and]+ )?/u;

/** What any other fix comes to where its words name the folder's lines still. */
const ELSE = "Give its words more room, or a smaller size";
const WHOLE = "Make its box or its column wider, or its text smaller, until the word stands whole";
/** A piece that is words: made smaller, it holds them no better. */
const WORDED = /, (?:text box|title|subtitle|content|body|text)\b/u;

export function deckSaid(f: StillFault, named: Named): Finding {
  const out = findingOf({ ...f, fix: f.fix.replace(IN_FOLDER, "") });
  const form = FORMS.flatMap(([is, say]) => {
    const m = is.exec(out.fix);
    return m === null ? [] : [say(m, named)];
  })[0];
  const plain = (t: string): string => t.replace(/\{(\w+)\}/gu, (_, a: string) => named(a)).replace(/¶ */gu, "");
  const [at, seen, said] = [plain(out.at), plain(out.seen), plain(form ?? out.fix)];
  const whole = /^its word ".*" is broken/u.test(seen) ? WHOLE : ELSE;
  const fix = /`|\bline\b/u.test(said) ? whole : said;
  return { ...out, at, seen, fix: WORDED.test(at) ? fix.replace(/, or make it smaller$/u, "") : fix };
}
