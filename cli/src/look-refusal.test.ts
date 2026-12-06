// ao look on a file the converter cannot turn into a PDF: the refusal is load_failed, the render contract's code for a
// file the converter could not load, not a bad answer. A soffice that writes nothing stands in for one that cannot
// convert the file.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

describe("ao look on a file that does not convert", () => {
  it("is refused as a file that did not load", async () => {
    const file = wordFile("Memo.docx", "<w:p><w:r><w:t>One line.</w:t></w:r></w:p>");
    const said = await runAo(["look", file], { SOFFICE: "/usr/bin/true" });
    expect({ exit: said.exit, code: /^ao look: ([a-z_]+):/u.exec(said.text)?.[1] }).toEqual({
      exit: 2,
      code: "load_failed",
    });
  });
});
