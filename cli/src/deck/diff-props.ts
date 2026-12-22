// deck.md's lines compared with the base: the three properties, the slide size, the footer and the slide numbers, each a
// change of the deck's own; any other changed line is named, since a save reads no other.
import {
  FOOTER_KEY,
  footerSaid,
  lineTail,
  NUMBERS_KEY,
  numbersAsked,
  oneLine,
  plainOf,
  PROPS,
  SIZE_KEY,
  sizeOf,
  type SlideDoc,
} from "@agentic-office/service/ao/deck";
import type { DeckNumbers } from "@agentic-office/types";
import { change, q, sameInch, type Change, type Problem } from "./change.ts";
import { isFlagLine } from "./line-says.ts";
import { pictureTyped } from "./picture-elsewhere.ts";
import { isSection, sectionsAstray } from "./sections-listed.ts";

/** A line of deck.md a save reads: the slide size, the three properties, the footer, the slide numbers and the look. */
const PROP_LINE = /^(title|author|language|slide size|footer|slide numbers|look):/u;

/** What a language line ends in to mark every word in it, those marked in another language too: `, all words`. */
export const ALL_WORDS: RegExp = /,\s*all words$/iu;

/** The line of deck.md that heads its list of slides. */
const SLIDE_LIST = /^The slides in order\b/u;

/** A slide's line of deck.md's list as a save writes it: its file, its title and the title its file gives it now. */
export interface Titled {
  readonly file: string;
  readonly was: string | null;
  readonly now: string;
}

/**
 * deck.md's lines other than its properties, which a save does not read: a changed one named, but a slide's whose title
 * there reads as its own file now has it, which the save writes (`titled`), a section's named as the slides' head lines
 * have it (`heads`, each slide's in order), and a picture typed there with its lines in master.md (`master`, as the
 * folder laid it out).
 */
export function readOnlyLines(
  base: string,
  now: string | undefined,
  {
    titled,
    heads,
    master,
  }: { readonly titled: readonly Titled[]; readonly heads: readonly (string | null)[]; readonly master: string },
  problems: Problem[],
): void {
  if (now === undefined) return;
  const other = (t: string): string[] => t.split("\n").filter((l) => !PROP_LINE.test(l));
  const same = other(base);
  const listed = titled.flatMap((s) => {
    const { was } = s;
    const line = was === null ? undefined : same.find((l) => l.startsWith(`${s.file} · `));
    return line === undefined || was === null ? [] : [line.replace(oneLine(was), () => oneLine(s.now))];
  });
  const had = new Set([...same, ...listed]);
  const lines = now.split("\n");
  const astray = sectionsAstray(base, now, heads);
  const changed = (l: string): boolean => !PROP_LINE.test(l) && !isFlagLine(l) && !isSection(l) && !had.has(l);
  const picture = pictureTyped(lines, changed, master);
  if (picture !== null) problems.push({ at: { file: "deck.md", line: picture.line }, why: picture.why, back: true });
  const line = lines.findIndex(
    (l, i) => astray.has(i) || (changed(l) && !(picture?.lines.includes(i + 1) ?? false)),
  );
  if (line < 0) return;
  const list = lines.findIndex((l) => SLIDE_LIST.test(l));
  problems.push({
    at: { file: "deck.md", line: line + 1 },
    why:
      list >= 0 && line > list
        ? "deck.md's slide list is read only: it is back as the slides' files have it; change a slide in its own file in slides/, move it by renaming that file, and its section on its file's first line"
        : "this line is ao's own and is back as ao writes it: a save reads only deck.md's slide size, title, author, language, footer, slide numbers and look lines",
    back: true,
  });
}

export const readProps = (t: string): Map<string, string> =>
  new Map(
    t.split("\n").flatMap((l) => {
      const m = /^(title|author|language|slide size|footer|slide numbers|look): ?(.*)$/u.exec(l);
      return m === null ? [] : [[m[1] ?? "", lineTail((m[2] ?? "").trim())] as const];
    }),
  );

/** A changed slide size line: the deck's new size, which the masters and layouts follow. */
export function sizeChange(base: string, now: string | undefined, problems: Problem[]): Change[] {
  if (now === undefined) return [];
  const [was, is] = [readProps(base).get(SIZE_KEY), readProps(now).get(SIZE_KEY)];
  if (is === undefined || is === was) return [];
  const at = {
    file: "deck.md",
    line: now.split("\n").findIndex((l) => l.startsWith(`${SIZE_KEY}:`)) + 1,
  };
  const [b, n] = [sizeOf(was ?? ""), sizeOf(is)];
  if (n === null) {
    problems.push({
      at,
      why: `${q(is)} is no slide size: write its width and height in inches, as \`${SIZE_KEY}: ${was ?? ""}\` did`,
    });
    return [];
  }
  if (b !== null && sameInch(b.w, n.w) && sameInch(b.h, n.h)) return [];
  const what = `slide size set to ${n.w.toFixed(2)} × ${n.h.toFixed(2)} in`;
  return [change(at, what, "deck.style", { file: { size: { w: n.w, h: n.h } } }, [], null)];
}

export function propChanges(base: string, now: string | undefined, problems: Problem[]): Change[] {
  if (now === undefined) return [];
  const [b, n] = [readProps(base), readProps(now)];
  const changed = (k: string): string | undefined => {
    const v = n.get(k);
    return v !== undefined && v !== (b.get(k) ?? "") ? plainOf(v) : undefined;
  };
  const lineOf = (k: string): number => now.split("\n").findIndex((l) => l.startsWith(`${k}:`)) + 1;
  const file: Record<string, string | true> = {};
  for (const k of PROPS) {
    const v = changed(k);
    if (v !== undefined) file[k] = k === "language" ? v.replace(ALL_WORDS, "") : v;
  }
  const keys = Object.keys(file);
  const all = file.language !== undefined && ALL_WORDS.test(n.get("language") ?? "");
  if (all) file.allWords = true;
  const out =
    keys.length === 0
      ? []
      : [
          change(
            { file: "deck.md", line: lineOf(keys[0] ?? "") },
            `${keys.map((k) => `${k} set to "${file[k] ?? ""}"`).join(", ")}${all ? " on all words" : ""}`,
            "deck.style",
            { file },
            [],
            null,
          ),
        ];
  out.push(...footChanges(b, n, lineOf, problems));
  return out;
}

/** The footer's and the slide numbers' lines, each an op of its own, so a deck with no place for one refuses it alone. */
function footChanges(
  b: ReadonlyMap<string, string>,
  n: ReadonlyMap<string, string>,
  lineOf: (k: string) => number,
  problems: Problem[],
): Change[] {
  const out: Change[] = [];
  const asks = (k: string): string | undefined => (n.get(k) === (b.get(k) ?? "") ? undefined : n.get(k));
  const line = (k: string): { file: string; line: number } => ({ file: "deck.md", line: lineOf(k) });
  const footer = asks(FOOTER_KEY);
  if (footer === "")
    problems.push({
      at: line(FOOTER_KEY),
      why: "a save writes a footer's words, and takes none away: delete a slide's footer line in its file to take its footer out",
    });
  else if (footer?.includes("⟦slide number⟧") === true)
    problems.push({
      at: line(FOOTER_KEY),
      why: "a number is a field in the deck's number place, beside the footer's: write `slide numbers: on` on the line under this one, and the words alone here",
    });
  else if (footer !== undefined) {
    const words = plainOf(footerSaid(footer));
    const op = { footers: { footer: words } };
    out.push(change(line(FOOTER_KEY), `footer set to "${words}"`, "deck.style", op, [], null));
  }
  const numbers = asks(NUMBERS_KEY);
  if (numbers === undefined) return out;
  const asked = numbersAsked(numbers, b.get(NUMBERS_KEY) ?? "");
  if (asked === null)
    problems.push({
      at: line(NUMBERS_KEY),
      why: `${q(numbers)} is none of this line's three forms: write \`${NUMBERS_KEY}: on\`, \`${NUMBERS_KEY}: off\` or \`${NUMBERS_KEY}: on, title slides too\` (the brackets say what the slides show now); for one slide write or delete the \`slide number\` line in its own file`,
    });
  else {
    const op = { footers: { numbers: asked } };
    out.push(change(line(NUMBERS_KEY), `slide numbers ${asked}`, "deck.style", op, [], null));
  }
  return out;
}

/** The footer deck.md's line sets in this save, as the line writes it; null when it sets none. */
export function footerSet(base: string, now: string | undefined): string | null {
  const is = now === undefined ? undefined : readProps(now).get(FOOTER_KEY);
  const was = readProps(base).get(FOOTER_KEY) ?? "";
  return is === undefined || is === "" || is === was ? null : footerSaid(is);
}

/** What deck.md's `slide numbers:` line asks in this save; null where it is as it was, or none of its forms. */
export function numbersSet(base: string, now: string | undefined): DeckNumbers | null {
  const [was, is] = [readProps(base).get(NUMBERS_KEY) ?? "", readProps(now ?? "").get(NUMBERS_KEY)];
  return is === undefined || is === was ? null : numbersAsked(is, was);
}

/** The footer and the slide number deck.md's lines put on the slides in this save, by a slide's line of each. */
export function footSet(base: string, now: string | undefined): ReadonlySet<string> {
  const numbers = numbersSet(base, now);
  return new Set([
    ...(footerSet(base, now) === null ? [] : ["footer"]),
    ...(numbers === null || numbers === "off" ? [] : ["slide number"]),
  ]);
}

/** The words a new slide's footer shows: what deck.md's line sets in this save, else what it says. */
export const footerWords = (base: string, now: string | undefined): string =>
  footerSet(base, now) ?? footerSaid(readProps(base).get(FOOTER_KEY) ?? "");

/**
 * A slide as the save's word edits find it once deck.md's footer is written (its op goes before them): each footer of
 * one paragraph whose line the save changes holds the footer's words, so a line that says them is no change of its
 * own, and other words replace them. A footer line left as it was stays out of the save.
 */
export function withFooter(base: SlideDoc, now: SlideDoc, footer: string): SlideDoc {
  const said = new Map(now.pieces.map((p) => [p.anchor, p.text] as const));
  return {
    ...base,
    pieces: base.pieces.map((p) =>
      /^footer\b/u.test(p.label) && p.text !== null && (said.get(p.anchor) ?? p.text) !== p.text
        ? { ...p, text: footer }
        : p,
    ),
  };
}
