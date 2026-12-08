// What a deck's open prints, and the agent's lines a new layout keeps. Open prints the guide, deck.md and theme.md,
// then each slide file in order while the whole stays under PRINTED, then lists the rest, so one read is the whole
// start of most decks. A save's layout keeps each line it did not write as the agent wrote it.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import type { Paths } from "@agentic-office/host/state";
import { workingLine } from "../working.ts";
import type { At } from "./change.ts";
import type { Layout } from "./folder.ts";

/**
 * Claude Code saves a command's output to a file past about 30,000 bytes and shows 2 KB of it: open prints at most
 * this many bytes, its first line and its list of the rest included, so a command run beside it still fits.
 */
const PRINTED = 26_000;
/** Room for the first line, which names what was printed. */
const FIRST = 400;

const numbered = (text: string): string =>
  text
    .replace(/\n$/u, "")
    .split("\n")
    .map((l, i) => `${String(i + 1).padStart(6)}\t${l}`)
    .join("\n");

const size = (lines: readonly string[]): number =>
  lines.reduce((n, l) => n + Buffer.byteLength(l, "utf8") + 1, 0);

/** The title a slide file's deck.md line gives it. */
function titled(deck: string, path: string): string {
  const line = deck.split("\n").find((l) => l.startsWith(`${path} · `));
  return line === undefined ? path : line;
}

export function openedLines(p: Paths, layout: Layout): string[] {
  const text = (path: string): string => readFileSync(join(p.folder, path), "utf8");
  const deck = text("deck.md");
  const head = [
    "",
    text("README.md").trimEnd(),
    "",
    "deck.md:",
    numbered(deck),
    "",
    "theme.md:",
    numbered(text("theme.md")),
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
    const part = ["", `${path}:`, numbered(text(path))];
    const after = tailOf(slides.slice(shown + 1));
    if (FIRST + size([...head, ...body, ...part, ...after]) > PRINTED) break;
    body.push(...part);
    shown++;
  }
  const rest = slides.slice(shown);
  const tail = tailOf(rest);
  const printed =
    rest.length === 0
      ? "deck.md, theme.md and every slide's file"
      : shown === 0
        ? "deck.md and theme.md"
        : `deck.md, theme.md and the files of slides 1 to ${shown}`;
  return [
    `${p.folder}/ holds the deck as text. Its guide, README.md, follows, then ${printed}.`,
    workingLine(p),
    ...head,
    ...body,
    ...tail,
  ];
}

/** The text of a fresh file with the agent's lines that were not written put back: an anchored line in place of the
 * fresh line with its anchor, any other after the fresh line holding the anchor nearest above it in the agent's file. */
export function withKept(fresh: string, mine: string, lines: readonly number[]): string {
  const anchorOf = (l: string): string | null => /^\s*#?\s*\{([a-z0-9]+)\}/u.exec(l)?.[1] ?? null;
  const out = fresh.replace(/\n$/u, "").split("\n");
  const agent = mine.split("\n");
  for (const n of [...new Set(lines)].sort((a, b) => a - b)) {
    const l = agent[n - 1];
    if (l === undefined) continue;
    const a = anchorOf(l);
    const at = a === null ? -1 : out.findIndex((x) => anchorOf(x) === a);
    if (at >= 0) {
      out[at] = l;
      continue;
    }
    const above = agent
      .slice(0, n - 1)
      .reverse()
      .map(anchorOf)
      .find((x) => x !== null && out.some((y) => anchorOf(y) === x));
    const k = above === undefined ? 0 : out.findIndex((y) => anchorOf(y) === above);
    let end = k + 1;
    const depth = (s: string): number => s.length - s.trimStart().length;
    while (above !== undefined && end < out.length && depth(out[end] ?? "") > depth(out[k] ?? ""))
      end++;
    out.splice(end, 0, l);
  }
  return `${out.join("\n")}\n`;
}

/** The lines of each agent's file that a save named as not written. */
export function keptLinesOf(ats: readonly At[]): Map<string, number[]> {
  const out = new Map<string, number[]>();
  for (const at of ats) {
    if (at.line === null) continue;
    out.set(at.file, [...(out.get(at.file) ?? []), at.line]);
  }
  return out;
}
