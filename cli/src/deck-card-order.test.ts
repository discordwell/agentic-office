// A new piece draws its words in the order its lines give them: a card's label, heading, stat and text lines, and a
// timeline step's words under its date. Expected values are the lines as written; the folder reads each piece back as
// its paragraphs, top to bottom.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** Each piece's paragraphs on slide n, as the folder reads them back, its marks taken off. */
function paragraphsOn(file: string, n: number): string[][] {
  const out: string[][] = [];
  let depth = -1;
  for (const l of readFileSync(slidePath(file, n), "utf8").split("\n")) {
    const indent = l.length - l.trimStart().length;
    const m = /^\{[a-z0-9]+\} (.*)$/u.exec(l.trim());
    if (m !== null && / · x [\d.]+ y /u.test(l)) {
      out.push([]);
      depth = indent;
    } else if (m !== null && indent === depth + 2)
      out.at(-1)?.push((m[1] ?? "").replace(/\*/gu, ""));
  }
  return out.filter((p) => p.length > 0);
}

/** A new deck from the starter with `slides` after its cover, saved. */
async function newDeck(slides: readonly string[]): Promise<string> {
  const file = written("New.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  slides.forEach((s, i) => writeFileSync(join(`${file}.ao`, `slides/01${"abc"[i] ?? "z"}.md`), s));
  const saved = await ao("save", file);
  if (saved.exit !== 0) throw new Error(saved.text);
  return file;
}

const CARDS = [
  { lines: ["stat: 6.8%", "label: of checks missing or late", "text: Internal audit, Q4"] },
  { lines: ["label: Volunteers who return", "stat: 71%", "text: Up from 64% in 2025"] },
  { lines: ["text: Before the figure", "stat: 42", "text: After the figure"] },
];
const words = (lines: readonly string[]): string[] => lines.map((l) => l.replace(/^\w+: /u, ""));

describe("a new card", () => {
  it("draws its words in the order its lines give them", async () => {
    const items = CARDS.map((c) => `- ${c.lines.join("\n  ")}`).join("\n");
    const file = await newDeck([
      `# slide · layout "Title and Content"\ntitle: Three figures\ncontent: pieces · row\n${items}\n`,
    ]);
    const drawn = paragraphsOn(file, 2);
    expect(CARDS.map((c) => drawn.find((p) => p.includes(words(c.lines)[1] ?? "")))).toEqual(
      CARDS.map((c) => words(c.lines)),
    );
  });
});

describe("a new timeline", () => {
  it("draws each step's date first, then every other word in the order written", async () => {
    const file = await newDeck([
      [
        '# slide · layout "Title Only"',
        "title: The plan",
        "pieces · timeline",
        "  - label: Phase 1",
        "    heading: March 2027",
        "    text: Pilot at one plant",
        "  - heading: June 2027",
        "    text: Both plants",
        "",
      ].join("\n"),
    ]);
    const drawn = paragraphsOn(file, 2);
    expect([
      drawn.find((p) => p.includes("March 2027")),
      drawn.find((p) => p.includes("June 2027")),
    ]).toEqual([
      ["March 2027", "Phase 1", "Pilot at one plant"],
      ["June 2027", "Both plants"],
    ]);
  });
});
