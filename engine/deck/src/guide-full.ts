// The full form's example and checks for a deck: a line of the deck changed in the commonest ways, or the empty title
// of its first slide filled, and a new slide of cards that fill it.
import type { DeckProjection } from "@agentic-office/contracts";
import {
  firstBold,
  NEW_WORDS,
  wordsChanged,
  type GuideFull,
  type Shown,
} from "@agentic-office/contracts/folder";
import { slidePath, slideText } from "@agentic-office/service/ao/deck";

/** A piece's paragraph of plain words at the first level, a bullet or not, no mark or sign in them. */
const PLAIN = /^( {2}\{[0-9a-z]{6}\}( •)?) (\p{L}+,? [\p{L}\p{N} ⍽,.;:'’"“”()%&/–—-]*)$/u;
const EMPTY_TITLE = /^\{[0-9a-z]{6}\} title · [^:]*: $/u;
/** A piece's line whose facts leave its words room for one more line. */
const ROOM = /^\{.* · fits, (?!0\.[0-5])[\d.]+ in free( ·|$)/u;
/** Enough words to change two in their middle, and few enough characters to show the line three times. */
const [WORDS, CHARS] = [4, 80];

interface Lines {
  readonly file: string;
  readonly lines: readonly string[];
}

function onLine(slides: readonly Lines[]): Shown[] {
  for (const s of slides) {
    let room = false;
    for (const [k, line] of s.lines.entries()) {
      if (line.startsWith("{")) room = ROOM.test(line);
      const [, head, mark = "", words] = PLAIN.exec(line) ?? [];
      if (head === undefined || words === undefined) continue;
      const fits = words.length <= CHARS && words.split(" ").length >= WORDS;
      // A line put in after one that has points of its own would take them.
      if (!room || !fits || /^ {4}/u.test(s.lines[k + 1] ?? "")) continue;
      return [
        { says: `${s.file} has this line`, lines: [line] },
        { says: "Its words changed, the {anchor} kept", lines: [`${head} ${wordsChanged(words)}`] },
        {
          says: "A line put in on the line after it, with no anchor",
          lines: [` ${mark} ${NEW_WORDS} for a line of its own`],
        },
        { says: "A look set, its first words bold", lines: [`${head} ${firstBold(words)}`] },
      ];
    }
  }
  return [];
}

function onTitle(slides: readonly Lines[]): Shown[] {
  for (const s of slides) {
    const line = s.lines.find((l) => EMPTY_TITLE.test(l));
    if (line !== undefined)
      return [
        {
          says: `The empty title of ${s.file} filled, its words after the colon`,
          lines: [`${line}${NEW_WORDS}`],
        },
      ];
  }
  return [];
}

/** Layouts whose content placeholder takes a line or two, by their names in the decks most programs make. */
const NO_CARDS = /section|clos|header|title slide|divider/iu;
const ICONS = ["clock", "users", "calendar", "check"] as const;

/**
 * A slide of cards after the last one, on the layout of a title and one content placeholder the deck uses most; of a
 * deck with several masters only on the last slide's own, since a new slide takes its neighbour's master.
 */
function cards(x: DeckProjection): Shown[] {
  const last = x.slides.at(-1);
  const [layout] = x.header.layouts
    .filter((l) => l.placeholders.join(" ") === "title content" && !NO_CARDS.test(l.name))
    .filter((l) => x.header.themes.length === 1 || l.name === last?.layout)
    .toSorted((a, b) => b.slides - a.slides);
  if (last === undefined || layout === undefined) return [];
  const file = slidePath(last, x.slides.length).replace(/-[^/]*$/u, "a.md");
  return [
    {
      says: `A new slide of cards that fill it, in a new file ${file}`,
      lines: [
        `# slide · layout "${layout.name}"`,
        `title: ${NEW_WORDS}, its one point`,
        "content: pieces · column",
        ...ICONS.flatMap((icon, k) => [
          `  - heading: ${NEW_WORDS}`,
          `    text: ${NEW_WORDS} in one short sentence`,
          `    icon: ${icon}`,
          ...(k === ICONS.length - 1 ? ["    tone: accent"] : []),
        ]),
        `notes: ${NEW_WORDS} to say aloud`,
      ],
    },
  ];
}

export function deckFull(x: DeckProjection): GuideFull {
  const slides = x.slides.map((s) => ({
    file: slidePath(s, x.slides.length),
    lines: slideText(s).split("\n"),
  }));
  const line = onLine(slides);
  return {
    example: [...(line.length > 0 ? line : onTitle(slides)), ...cards(x)],
    read: "read deck.md, theme.md and every slide's file before you change any.",
    edit: "change the lines the request asks for, put new ones in where they go, and leave every other line as it is.",
    look: "open each slide's picture the save names.",
    answer: [
      'It ends "No fault new since ao open is left in the file.": until it does, mend each ⚑ and fill each band with no ink it names, or say in your reply why it stays.',
    ],
    page: "slide",
    check: [
      "A slide is not bullets if it can be a figure, a chart, a timeline or cards.",
      "No two slides in a row in the same form.",
      "Each title says its slide's point, not only its subject.",
      "Each slide's content fills its area: none ends half way down.",
      "No words cut off, over other words or past the slide's edge.",
    ],
  };
}
