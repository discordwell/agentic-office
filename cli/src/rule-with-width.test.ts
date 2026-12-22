// A paragraph's rule typed with a width, [top rule 1 pt], names no typeface: it is refused, where the line's words were
// set in a typeface called "top rule" at 1 pt.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

it.each(["top rule 1 pt", "bottom rule 0.5 pt", "rule above 1 pt", "boxed 1 pt"])(
  "[%s] on a line sets no typeface",
  async (word) => {
    const file = wordFile("Quay.docx", "<w:p><w:r><w:t>The quay opens at six.</w:t></w:r></w:p>");
    await runAo(["open", file], {});
    editBody(file, (lines) => lines.map((l) => l.replace("The quay", `[${word}] The quay`)));
    const out = await runAo(["save", file], {});
    expect({ exit: out.exit, named: out.text.includes(word), face: mainXml(file).includes("<w:rFonts") }).toEqual({
      exit: 1,
      named: true,
      face: false,
    });
  },
);
