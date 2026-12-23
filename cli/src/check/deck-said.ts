// A deck's faults in words for a file whatever wrote it: the fixes of a save name lines and pieces of the folder, which
// a deck changed by a script has none of, so each names the piece by its words, and its place in inches.
import type { Finding } from "@agentic-office/service/ao/check";
import type { StillFault } from "../still-faults.ts";
import { findingOf, upper } from "./say.ts";

/** What a piece is called by its anchor: `the rectangle "Team"`. */
export type Named = (anchor: string) => string;

const SIDES: Readonly<Record<string, string>> = { x: "left edge", y: "top", h: "height", w: "width" };

/** The size that holds the words, and what else would: "write `text 16 pt` for `text 18 pt` on the `{a} content ·` line, or …, to keep …". */
const SIZE = /^(?:write `text (\S+) pt` for `text (\S+) pt` on the `[^`]*` line|add `· text (\S+) pt` (?:at its end|to the `[^`]*` line, before the `: ` of its words))(?:, or (.*),)? (to keep .*)$/iu;
function sizeSaid([, to, was, own, or, keep]: readonly string[]): string {
  const size = own === undefined ? `set its text at ${to} pt, not ${was} pt` : `set its text at ${own} pt`;
  return or === undefined ? `${upper(size)}, ${keep}` : `${upper(or)}, or ${size}, ${keep}`;
}

/** The taller box, or row of them, that holds the words at their size (taller.ts), and what else would. */
function tallerSaid([, to, was, on = "", tops = "", or = "", rest = ""]: readonly string[]): string {
  const beside = (on.match(/\d+/gu) ?? []).length - 1;
  const [, top = "0", from = "0"] = /`y (\S+)` for `y (\S+)`/u.exec(tops) ?? [];
  const down = Number(top) - Number(from);
  const row = beside === 0 ? "" : `, and that of the ${beside === 1 ? "box" : `${beside} boxes`} beside it,`;
  const lower = down < 0.005 ? "" : `, and move all that stands lower on the slide, but a footer, down ${down.toFixed(2)} in`;
  const size = SIZE.exec(rest);
  const said = size === null ? rest : sizeSaid(size);
  return `Set its height${row} at ${to} in, not ${was} in${lower}, which keeps its words at their size; ${or} ${said.charAt(0).toLowerCase()}${said.slice(1)}`;
}

/** Each form of a fix of left-faults.ts with what it asks for, in words that hold without the folder: smaller words last. */
const FORMS: readonly (readonly [RegExp, (m: readonly string[], named: Named) => string])[] = [
  [/^write `([xy]) (\S+)` for `[xy] (\S+)`(?: and `h (\S+)` for `h (\S+)`)?/iu, ([, side = "", to, was, h, wasH]) =>
    `Set its ${SIDES[side] ?? side} at ${to} in, not ${was} in${h === undefined ? "" : `, and its height at ${h} in, not ${wasH} in`}`],
  [SIZE, sizeSaid],
  [/^write `h (\S+)` for `h (\S+)` on lines? ([\d, and]+?)(?:, and (`y .+?))?, which keeps its words and their size; (or|else, as no text size down to \d+ pt fits,) (.*)$/iu, tallerSaid],
  [/^delete its (?:(\d+) )?empty last lines? (to keep .*)$/iu, ([, n, keep]) => `Take out its ${n === undefined ? "empty last paragraph" : `${n} empty last paragraphs`} ${keep}`],
  [/^a smaller size keeps them on it, (as .*)$/iu, ([, as]) => `Set its text smaller, or move part of its words to another slide, ${as}`],
  [/^set its words smaller there, (as .*)$/iu, ([, as]) => `Set those words smaller, or move part of them to another slide, ${as}`],
  [/^it is (clear .*?) at `x (\S+) y (\S+) w (\S+) h (\S+)` \((.*)\)$/iu, ([, clear, x, y, w, h, corner]) => `Move it on the slide master to the ${corner}, with its left edge at ${x} in and its top at ${y} in, ${w} in wide and ${h} in high, where it is ${clear}`],
  [/^set its columns to `widths (.+?) in` on the `[^`]*` line (.*)$/iu, ([, widths, rest]) => `Set its column widths to ${widths} in ${rest}`],
  [/^write its line as `[^`]*elbow`, which goes round$/iu, () => "Lead it round the words, as an elbow connector"],
  [/^clear it: .*\bmoving (\{\w+\}|another piece) (\w+) ([\d.]+) in clears it$/iu, ([, piece = "", side, by]) => `Move ${piece} ${side} ${by} in, clear of its words`],
  [/^move its line above \{(\w+)\}'s, which draws it behind$/iu, ([, a = ""], named) => `Send it behind ${named(a)}`],
  [/^delete `[^`]*` from its line$/iu, () => "Take the size set on it off, so it takes its placeholder's"],
  [/^write `([wh]) (\S+)` for `[wh] (\S+)`, which keeps it whole/iu, ([, side = "", to, was]) => `Set its ${SIDES[side] ?? side} at ${to} in, not ${was} in, which keeps the word whole, or its text smaller`],
  [/^write `w (\S+)` for `w (\S+)`, which narrows its columns/iu, ([, to, was]) => `Narrow its columns to ${to} in together, from ${was} in`],
  [/^write `([wh]) (\S+)` for `[wh] (\S+)`, which keeps it on/iu, ([, side = "", to, was]) => `Set its ${SIDES[side] ?? side} at ${to} in, not ${was} in`],
  [/^write its words, (or say in your reply that it waits) for them$/iu, ([, or]) => `Fill it, ${or} to be filled`],
];

/** A place in a file of the folder, whose names are in letters, figures and hyphens. */
const IN_FOLDER = /^In (?:deck|names|master|slides\/\S+)\.md (?:lines? \d+(?:(?:, | and )\d+)* )?/u;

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
