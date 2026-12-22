// deck.md's `look:` line of a deck made from the starter: its main and second colour, the picture its title slide
// draws, and the fonts of its headings and its text. In a deck of one slide that still has the look every new deck
// starts with, the lines under it give one for each kind of subject. A changed line is read as it is meant: its parts
// in any order, one left out as it was, and a colour by another word for it.
import type { DeckLook } from "@agentic-office/types";
import { MOTIFS } from "../../core/starters/cover-art.ts";
import {
  asMain,
  asSecond,
  coloursOf,
  colourWord,
  MAINS,
  marksOnly,
  SECONDS,
  secondOf,
  type Lost,
} from "../../core/starters/look-colours.ts";
import { FIRST_LOOK, LOOK_FACES, sameLook, type StarterLook } from "../../core/starters/look.ts";

export const LOOK_KEY = "look";

/** The look as its line says it: `navy and orange · tiles · Cambria and Calibri`, or `… · Calibri` for one font. */
export const lookSaid = (l: DeckLook): string =>
  `${l.main} and ${l.second} · ${l.motif} · ${l.heading === l.body ? l.body : `${l.heading} and ${l.body}`}`;

/** The look a line deck.md wrote says; null for any other text. */
export function lookRead(value: string | undefined): DeckLook | null {
  const [, main, second, motif, heading, body] = /^(\w+) and (\w+) · (\w+) · (.+?)(?: and (.+))?$/u.exec(value ?? "") ?? [];
  return main === undefined || second === undefined || motif === undefined || heading === undefined
    ? null
    : { main, second, motif, heading, body: body ?? heading };
}

const isLook = (l: DeckLook): l is StarterLook => MOTIFS.some((m) => m === l.motif);

/** Whether a deck still has the look every new deck starts with. */
export const isFirstLook = (l: DeckLook | undefined): boolean =>
  l !== undefined && isLook(l) && sameLook(l, FIRST_LOOK);

/** Whether the file's look is the one asked for, a main colour drawn darker where white words need it. */
export const lookHeld = (now: DeckLook, asked: DeckLook): boolean => isLook(now) && isLook(asked) && sameLook(now, asked);

const list = (xs: readonly string[]): string => xs.join(", ");
/** The fonts the line offers: those drawn here as Office draws them. */
const FONTS = LOOK_FACES.filter((f) => f !== "Georgia");
const PICTURES = "tiles, rings, hills, leaves, columns, dots, peaks or panel";

/** A look for each kind of subject, a line each. */
export const LOOK_CHOICES: readonly string[] = [
  "- health, care, people: teal and coral · rings · Calibri",
  "- money, results: navy and gold · columns · Cambria and Calibri",
  "- gardens, food, nature: green and gold · leaves · Cambria and Calibri",
  "- places, travel, weather: olive and copper · hills · Arial Narrow and Arial",
  "- history, art, law: plum and sand · panel · Times New Roman and Calibri",
  "- music, an event: red and gold · dots · Cambria and Calibri",
  "- children, school, clubs: blue and yellow · rings · Arial",
  "- building, craft: clay and sand · tiles · Cambria and Calibri",
  "- goals, sport, change: violet and coral · peaks · Arial",
  "- machines, data, energy: grey and yellow · dots · Arial Narrow and Arial",
];

/** deck.md's lines of the look; none for a deck that is not the starter's. */
export function lookLines(look: DeckLook | undefined, slides: number): string[] {
  if (look === undefined) return [];
  const line = `${LOOK_KEY}: ${lookSaid(look)}`;
  return isFirstLook(look) && slides === 1
    ? [
        "",
        "The deck's look, colours, title slide's picture and fonts: every new deck starts with this one. Write on its line the one that suits the subject, from these or your own mix (a colour may be six hex digits):",
        line,
        ...LOOK_CHOICES,
      ]
    : ["", "The deck's look, colours, title slide's picture and fonts (a save writes a change to this line):", line];
}

const FACES: Readonly<Record<string, string>> = {
  helvetica: "Arial",
  times: "Times New Roman",
  "calibri light": "Calibri",
  ...Object.fromEntries(LOOK_FACES.map((f) => [f.toLowerCase(), f])),
};

export interface LookAsked {
  readonly look: DeckLook;
  /** What the main colour given in hex digits is drawn as, where white words could not be read on it. */
  readonly darker: string | null;
  readonly lost: Lost | null;
}

/** What a changed look line asks, `was` the look the deck has; or the first of its words that names nothing. */
export function lookAsked(value: string, was: DeckLook): LookAsked | { readonly unknown: string; readonly write: string } {
  const [colours, faces]: [string[], string[]] = [[], []];
  let motif = was.motif;
  let unknown: string | null = null;
  for (const word of value.split(/\s*(?:[·,;/+&]|\band\b|\bwith\b)\s*/iu).filter((w) => w !== "")) {
    const w = word.toLowerCase();
    const own = [was.heading, was.body].find((f) => f.toLowerCase() === w);
    const [face, picture, colour] = [own ?? FACES[w], MOTIFS.find((m) => m === w), colourWord(word)];
    if (picture !== undefined) motif = picture;
    else if (face !== undefined) faces.push(face);
    else if (colour !== null) colours.push(colour);
    else unknown ??= word;
  }
  const [a, b] = colours;
  const swapped = a !== undefined && b !== undefined && marksOnly(a) && !marksOnly(b);
  const [first, second] = swapped ? [b, a] : [a, b];
  const alone = first !== undefined && second === undefined && marksOnly(first);
  const main = first === undefined || alone ? was.main : asMain(first);
  const look = {
    main,
    second: alone ? asSecond(first) : second !== undefined ? asSecond(second) : first === undefined ? was.second : secondOf(main),
    motif,
    heading: faces[0] ?? was.heading,
    body: faces[1] ?? faces[0] ?? was.body,
  };
  if (unknown !== null) return { unknown, write: `${LOOK_KEY}: ${lookSaid(look)}` };
  const drawn = coloursOf(look.main, look.second);
  const slots = new Map(drawn?.colours);
  const given = /^[0-9A-F]{6}$/u.test(look.main) && ![slots.get("dk2"), slots.get("accent1")].includes(look.main);
  return { look, darker: given ? (slots.get("accent1") ?? null) : null, lost: drawn?.lost ?? null };
}

/** What may stand on the line, for a refusal. */
export const LOOK_WORDS: string = `colours ${list(Object.keys(MAINS))}, a second one of ${list(Object.keys(SECONDS))}, or six hex digits; ${PICTURES}; ${list(FONTS)}`;
