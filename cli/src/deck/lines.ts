// What a deck's open prints: the guide, deck.md and theme.md, then each slide file in order while they fit in one answer
// (open-print.ts), then the list of the rest, so one read is the whole start of most decks.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import type { Paths } from "@agentic-office/host/state";
import { numbered, openedSaid, size, within, type Shown } from "../open-print.ts";
import type { Said } from "../verbs.ts";
import { workingLine } from "../working.ts";
import type { Layout } from "@agentic-office/deck/folder";
import { mastersNamed } from "./master-named.ts";
import { deckSums } from "./left-untrue.ts";

/** The title a slide file's deck.md line gives it. */
function titled(deck: string, path: string): string {
  const line = deck.split("\n").find((l) => l.startsWith(`${path} · `));
  return line === undefined ? path : line;
}

/** deck.md, theme.md and each slide's file in order while they fit in `room`, then the names of the other slide files. */
function shownIn(p: Paths, layout: Layout, room: number): Shown {
  const text = (path: string): string => readFileSync(join(p.folder, path), "utf8");
  const deck = text("deck.md");
  const head = [
    "deck.md:",
    ...numbered(deck),
    "",
    "theme.md:",
    ...numbered(text("theme.md")),
    ...mastersNamed(layout.masters),
  ];
  const slides = [...layout.files.keys()].filter((path) => path.startsWith("slides/"));
  const tailOf = (rest: readonly string[]): string[] =>
    rest.length === 0
      ? []
      : [
          "",
          `The other ${rest.length} slide files, to read when you need them:`,
          ...rest.map((path) => `  ${titled(deck, path)}`),
        ];
  const body: string[] = [];
  let shown = 0;
  for (const path of slides) {
    const part = ["", `${path}:`, ...numbered(text(path))];
    if (size([...head, ...body, ...part, ...tailOf(slides.slice(shown + 1))]) > room) break;
    body.push(...part);
    shown++;
  }
  const rest = slides.slice(shown);
  const then =
    rest.length === 0
      ? "deck.md, theme.md and every slide's file"
      : shown === 0
        ? "deck.md and theme.md"
        : `deck.md, theme.md and the files of slides 1 to ${shown}`;
  const lines = [...head, ...body, ...tailOf(rest)];
  return { then: `, then ${then}`, lines: within(lines, room, p.folder, ["deck.md", "theme.md", ...slides]) };
}

export const deckOpened = (p: Paths, layout: Layout, ...first: readonly string[]): Said =>
  openedSaid({
    kind: "pptx",
    name: p.name,
    folder: p.folder,
    first,
    holds: `${p.folder}/ holds the deck as text.`,
    working: workingLine(p),
    guide: readFileSync(join(p.folder, "README.md"), "utf8").trimEnd(),
    text: (room) => shownIn(p, layout, room),
    last: deckSums(layout.base),
  });
