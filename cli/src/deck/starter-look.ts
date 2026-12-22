// The look of a deck made from the starter, its colours, its title slide's picture and its fonts, as deck.md's one line
// for it: a changed line as the op that draws it, the line held against the file after the save, and the word of a new
// deck's first save that still has the look every new deck starts with.
import {
  isFirstLook,
  LOOK_CHOICES,
  LOOK_KEY,
  LOOK_WORDS,
  lookAsked,
  lookHeld,
  lookRead,
  lookSaid,
} from "@agentic-office/service/ao/deck";
import type { DeckLook } from "@agentic-office/types";
import { change, q, type Change, type Problem } from "./change.ts";
import { readProps } from "./diff-props.ts";
import type { DeckBase, Layout } from "./folder.ts";

const lineOf = (text: string): number => text.split("\n").findIndex((l) => l.startsWith(`${LOOK_KEY}:`)) + 1;

/** theme.md's colours the same save sets, by slot: they stand, and accent1 and accent2 are the look's main and second one. */
function themedOf(themed: readonly Change[]): Pick<DeckLook, "keeps"> & Partial<DeckLook> {
  const to: unknown = themed[0]?.op.theme;
  const set = new Map<string, string>(typeof to === "object" && to !== null ? Object.entries(to) : []);
  const [main, second] = [set.get("accent1"), set.get("accent2")];
  return {
    ...(main === undefined ? {} : { main }),
    ...(second === undefined ? {} : { second }),
    ...(set.size === 0 ? {} : { keeps: [...set.keys()] }),
  };
}

/**
 * A changed look line: the starter deck's colours, title slide picture and fonts. `themed`: the save's changes of
 * theme.md's colours, sent before it, each of which stands over the look's own.
 */
export function lookChange(base: string, now: string | undefined, themed: readonly Change[], problems: Problem[]): Change[] {
  const [was, is] = [readProps(base).get(LOOK_KEY), readProps(now ?? "").get(LOOK_KEY)];
  if (now === undefined || is === undefined || is === was) return [];
  const at = { file: "deck.md", line: lineOf(now) };
  const had = lookRead(was);
  if (had === null) {
    problems.push({
      at,
      why: "this deck did not start from ao's own starter, so its look is not chosen by a word: change its colours on theme.md's `colours:` line",
    });
    return [];
  }
  const asked = lookAsked(is, had);
  if ("unknown" in asked) {
    problems.push({
      at,
      why: `${q(asked.unknown)} is no colour, picture or font of this line, so the look stays as it was: write \`${asked.write}\`, or others of these: ${LOOK_WORDS}`,
    });
    return [];
  }
  const own = themedOf(themed);
  const look = { ...asked.look, ...own };
  const [darker, lost] = [own.main === undefined ? asked.darker : null, own.second === undefined ? asked.lost : null];
  const said = lookSaid(look);
  if (said === was) return [];
  const drawn = darker === null ? "" : `; ${look.main} is drawn as ${darker}, on which the title slide's white words can be read`;
  const then =
    lost === null
      ? {}
      : {
          then: `${look.second} is hard to see ${lost.on === "field" ? "as the small words over the title on the title slide's dark ground" : "as a rule or a card on a white slide"}, at ${lost.contrast.toFixed(1)} to 1: write \`${LOOK_KEY}: ${lookSaid({ ...look, second: lost.better })}\` on that line`,
        };
  return [{ ...change(at, `look set to ${said}${drawn}`, "deck.style", { file: { look } }, [], null), ...then }];
}

const isLook = (x: unknown): x is DeckLook => typeof x === "object" && x !== null && "motif" in x;

/** Whether the file has the look a change sets, by deck.md's line of it as the file now lays it out. */
export function lookIsHeld(c: Change, now: string | null): boolean {
  const file = c.op.file;
  const asked = typeof file === "object" && file !== null && "look" in file ? file.look : null;
  const is = lookRead(now?.slice(LOOK_KEY.length + 1).trim());
  return is !== null && isLook(asked) && lookHeld(is, asked);
}

/**
 * Said once, by the save that adds the first slides to a new deck of ao's starter: its title slide still draws what
 * every new deck's does, with looks to write in its place.
 */
export function firstLookLines(base: DeckBase, disk: Layout): string[] {
  const text = disk.files.get("deck.md")?.text ?? "";
  const look = lookRead(readProps(text).get(LOOK_KEY));
  if (base.slides.length > 1 || disk.base.slides.length < 2 || look === null || !isFirstLook(look)) return [];
  return [
    `deck.md line ${lineOf(text)}: this deck has the colours, the title slide and the fonts every new deck starts with, so it looks like any other. Write on that line the look that suits its subject, one of these or your own mix:`,
    ...LOOK_CHOICES,
  ];
}
