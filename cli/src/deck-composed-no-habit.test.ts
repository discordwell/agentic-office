// The pieces ao composes, a timeline's and a row of cards' words, set their own looks: they make no habit of the
// deck's for text boxes, so a new text box whose line names no look is written plain, as its line shows it, and one
// with a size alone takes no ⚑ for being plain. A habit of the author's own text boxes is still the deck's.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** The first layout whose placeholders are `places`, by theme.md. */
function layoutWith(file: string, places: string): string {
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const name = new RegExp(`^- "([^"]+)": ${places} · `, "mu").exec(theme)?.[1];
  if (name === undefined) throw new Error(`no layout's placeholders are ${places}`);
  return name;
}

const timeline = (
  title: string,
  steps: readonly (readonly [string, string])[],
): [string, string[]] => [
  "title, content",
  [
    `title: ${title}`,
    "content: pieces · timeline",
    ...steps.flatMap(([heading, text]) => [`  - heading: ${heading}`, `    text: ${text}`]),
  ],
];

/** A deck of `slides`, each its layout's placeholders and its lines after the head, then a slide of a title alone. */
async function dyeDeck(slides: readonly (readonly [string, readonly string[]])[]): Promise<string> {
  const file = written("Teasels.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  [...slides, ["title", ["title: Dye vats in short"]] as const].forEach(([places, lines], i) =>
    writeFileSync(
      join(`${file}.ao`, `slides/01${"abcdefgh"[i] ?? ""}.md`),
      [`# slide · layout "${layoutWith(file, places)}"`, ...lines, ""].join("\n"),
    ),
  );
  const s = await ao("save", file);
  if (s.exit !== 0) throw new Error(`the slides were not added: ${s.text}`);
  return file;
}

const NEW = [
  "text box · x 0.92 y 2.20 w 11.50 h 0.90 · text 20 pt: Woad skeins rose by two this season.",
  "text box · x 0.92 y 3.40 w 11.50 h 0.90: Madder skeins rose by two as well.",
];

/** Slide n's text box that draws `words`, from its paragraph to its text. */
function boxOf(file: string, n: number, words: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const read = partXml(opened.doc, `/ppt/slides/slide${n}.xml`);
  const xml = read?.ok === true ? read.xml.text : "";
  const at = xml.indexOf(`<a:t>${words}</a:t>`);
  return at < 0 ? "" : xml.slice(xml.lastIndexOf("<a:p>", at), at);
}

/** The new boxes added to the deck's last slide, saved: the receipt and the boxes' paragraphs as the file holds them. */
async function boxesAdded(file: string, n: number): Promise<{ text: string; boxes: string[] }> {
  const path = slidePath(file, n);
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${NEW.join("\n")}\n`);
  const s = await ao("save", file);
  expect(s.exit).toBe(0);
  return {
    text: s.text,
    boxes: [
      boxOf(file, n, "Woad skeins rose by two this season."),
      boxOf(file, n, "Madder skeins rose by two as well."),
    ],
  };
}

it("writes a new text box plain beside two timelines and a row of cards ao composed", async () => {
  const file = await dyeDeck([
    [
      "title, content",
      ["title: Dye vats by bath", "content: table", "  | Bath | Woad | Madder |", "  | Soak | 12 | 9 |"],
    ],
    timeline("Dye baths", [
      ["Woad bath", "Skeins soaked"],
      ["Madder bath", "Skeins wrung"],
      ["Weld bath", "Skeins hung"],
    ]),
    timeline("Fleece baths", [
      ["Soak", "Fleeces washed"],
      ["Wring", "Fleeces dried"],
      ["Mordanting", "Fleeces dyed"],
    ]),
    [
      "title, content",
      [
        "title: Dye figures",
        "content: pieces · row",
        "  - stat: 41",
        "    label: Skeins of woad",
        "  - stat: 30",
        "    label: Skeins of madder",
      ],
    ],
  ]);
  const { text, boxes } = await boxesAdded(file, 6);
  expect(text).not.toMatch(/⚑ not bold/u);
  expect(boxes.map((b) => b.startsWith("<a:p>"))).toEqual([true, true]);
  for (const b of boxes) expect(b).not.toMatch(/ b="1"| algn="ctr"| algn="r"|schemeClr val="bg1"/u);
  expect(readFileSync(join(`${file}.ao`, "theme.md"), "utf8")).not.toMatch(/^- text: .*bold/mu);
});

it("writes a new text box bold where the author's own text boxes on three slides are bold", async () => {
  const own = (title: string, words: string): [string, string[]] => [
    "title",
    [`title: ${title}`, `text box · x 0.92 y 2.20 w 11.50 h 0.90: **${words}**`],
  ];
  const file = await dyeDeck([
    own("Woad", "Woad skeins soak a day."),
    own("Madder", "Madder skeins soak a week."),
    own("Weld", "Weld skeins soak an hour."),
  ]);
  const { boxes } = await boxesAdded(file, 5);
  expect(boxes[1]).toMatch(/ b="1"/u);
});
