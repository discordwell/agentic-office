// A paragraph's rule typed with a width, [top rule 1 pt], names no typeface: it is refused, where the line's words were
// set in a typeface called "top rule" at 1 pt.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

it.each([
  "top rule 1 pt",
  "bottom rule 0.5 pt",
  "rule above 1 pt",
  "boxed 1 pt",
  "centered bold boxed 1 pt",
  "boxed in 2F5496 1.5 pt",
  "left bar 3 pt",
  "border bottom 1 pt",
  "bold border red 2 pt",
  "line below 0.5pt centered",
])(
  "[%s] on a line sets no typeface and no size",
  async (word) => {
    const file = wordFile("Quay.docx", "<w:p><w:r><w:t>The quay opens at six.</w:t></w:r></w:p>");
    await runAo(["open", file], {});
    editBody(file, (lines) => lines.map((l) => l.replace("The quay", `[${word}] The quay`)));
    const out = await runAo(["save", file], {});
    const xml = mainXml(file);
    expect({ exit: out.exit, named: out.text.includes(word), face: /<w:rFonts|<w:sz /u.test(xml) }).toEqual({
      exit: 1,
      named: true,
      face: false,
    });
  },
);

it("[boxed, 1 pt] sets no words 1 pt small", async () => {
  const file = wordFile("Quay.docx", "<w:p><w:r><w:t>The quay opens at six.</w:t></w:r></w:p>");
  await runAo(["open", file], {});
  editBody(file, (lines) => lines.map((l) => l.replace("The quay", "[boxed, 1 pt] The quay")));
  const out = await runAo(["save", file], {});
  expect(out.exit).toBe(1);
  expect(mainXml(file)).not.toContain("<w:sz ");
});

it("[boxed, 14 pt], parted by a comma, sets the box and the words' size", async () => {
  const file = wordFile("Quay.docx", "<w:p><w:r><w:t>The quay opens at six.</w:t></w:r></w:p>");
  await runAo(["open", file], {});
  editBody(file, (lines) => lines.map((l) => l.replace("The quay", "[boxed, 14 pt] The quay")));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  expect(mainXml(file)).toContain("<w:pBdr>");
  expect(mainXml(file)).toContain('<w:sz w:val="28"/>');
});
