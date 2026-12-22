// Marks on words a line keeps, bold, italic, `<u>`, `~~`, `<sup>` and `<sub>`, set or taken off by adding or deleting
// them in the folder: on a paragraph, on a one-paragraph piece's line, and beside words the same line changes. The receipt says which marks
// went on or came off, the saved slide draws them so, and a save after it finds nothing to write.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { ao, edit, reread } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const SLIDE = [
  '# slide · layout "Title and Content"',
  "title: The ferry this summer",
  "content:",
  "  **Boats leave every hour**",
  "  A new slip opens in May",
  "  Fares rise on *Sundays* only",
  "text box · x 1.00 y 6.40 w 4.00 h 0.50: **Quay office**",
  "",
].join("\n");

async function deckWith(name: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), SLIDE);
  if ((await ao("save", file)).exit !== 0) throw new Error("the slide was not added");
  return file;
}

/** The run of slide 2's XML that draws `words`, from its start to its text; null when no run draws them alone. */
function runOf(file: string, words: string): string | null {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const read = partXml(opened.doc, "/ppt/slides/slide2.xml");
  const xml = read?.ok === true ? read.xml.text : "";
  const at = xml.indexOf(`<a:t>${words}</a:t>`);
  return at < 0 ? null : xml.slice(xml.lastIndexOf("<a:r>", at), at);
}

it("sets and takes off bold and italic on words that stay, as the line's marks say", async () => {
  const file = await deckWith("Ferry summer.pptx");
  edit(file, 2, /\*\*Boats leave every hour\*\*$/u, (l) => l.replace(/\*\*/gu, ""));
  edit(file, 2, /A new slip opens in May$/u, (l) => l.replace("new", "*new*"));
  edit(file, 2, /Fares rise on \*Sundays\* only$/u, (l) =>
    l.replace("*Sundays* only", "Sundays and holidays"),
  );
  edit(file, 2, /: \*\*Quay office\*\*$/u, (l) => l.replace(/\*\*/gu, ""));
  const saved = await ao("save", file);
  const lines = (await reread(file, 2)).split("\n").map((l) => l.trim());
  expect({
    exit: saved.exit,
    said: [
      /bold taken off "Boats leave every hour"/u,
      /italic set on "new"/u,
      /italic taken off "Sundays"/u,
      /bold taken off "Quay office"/u,
    ].map((re) => re.test(saved.text)),
    lines: [
      lines.some((l) => l.endsWith("• Boats leave every hour")),
      lines.some((l) => l.endsWith("• A *new* slip opens in May")),
      lines.some((l) => l.endsWith("• Fares rise on Sundays and holidays")),
      lines.some((l) => l.endsWith(": Quay office")),
    ],
    runs: [
      runOf(file, "Boats leave every hour")?.includes(' b="1"'),
      runOf(file, "new")?.includes(' i="1"'),
      runOf(file, "Quay office")?.includes(' b="1"'),
    ],
    again: (await ao("save", file)).text,
  }).toEqual({
    exit: 0,
    said: [true, true, true, true],
    lines: [true, true, true, true],
    runs: [false, true, false],
    again: expect.stringMatching(/Nothing to save/u),
  });
});

it.each([
  ["<u>A new slip</u> opens in May", "A new slip", ' u="sng"'],
  ["A new slip ~~opens~~ in May", "opens", ' strike="sngStrike"'],
  ["A new slip<sup>2</sup> opens in May", "2", " baseline="],
  ["**<u>A</u>** new slip opens in May", "A", ' u="sng"'],
])("sets on words that stand, and takes off, the marks of %s", async (typed, words, drawn) => {
  const file = await deckWith("Ferry marks.pptx");
  const plain = typed.replace(/<[^>]+>|\*\*|~~/gu, "");
  edit(file, 2, /A new slip opens in May$/u, (l) => l.replace("A new slip opens in May", plain));
  await ao("save", file);
  edit(file, 2, /A new slip/u, (l) => l.replace(plain, typed));
  const set = await ao("save", file);
  expect(set.exit, set.text).toBe(0);
  expect(await reread(file, 2)).toContain(`• ${typed}\n`);
  expect(runOf(file, words)).toContain(drawn);
  edit(file, 2, /opens/u, (l) => l.replace(typed, plain));
  const off = await ao("save", file);
  expect(off.exit, off.text).toBe(0);
  expect(await reread(file, 2)).toContain(`• ${plain}\n`);
});
