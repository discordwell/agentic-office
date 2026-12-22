// A size no Word file holds, typed on a style's line for a new file, is refused on that line with the most it takes, and
// the lines the look would go in with are saved; and of new lines that go in together, the refusal of one's own size
// or space names that line, not the first of them.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { newFile, styled, styleXml } from "./testing/new-file.ts";

afterEach(removeCopies);

const BODY = ["[Title] First warp", "The warp slipped.", "The beam held.", "The pedal stuck."];

it("a style's size past the most is refused on its styles.md line, and the body is saved", async () => {
  const file = await newFile("Loom log.docx", BODY, ["[Title]     Constantia 2000"]);
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(1);
  expect(saved.text).toMatch(/styles\.md line \d+: a font size of 2000 pt; it needs 1638 pt or less\./u);
  expect(styled(file).map(([, words]) => words)).toEqual(BODY.map((l) => l.replace("[Title] ", "")));
  const path = join(`${file}.ao`, "styles.md");
  writeFileSync(path, readFileSync(path, "utf8").replace("Constantia 2000", "Constantia 20"));
  const next = await runAo(["save", file], {});
  expect(next.exit, next.text).toBe(0);
  expect(styleXml(file, "Title")).toContain('<w:sz w:val="40"/>');
});

it.each(["1639 pt", "9000 pt before", "indent 9000 pt", "line 900"])(
  "[%s] on the second of two new lines is refused on that line",
  async (words) => {
    const file = await newFile("Loom log.docx", BODY);
    expect((await runAo(["save", file], {})).exit).toBe(0);
    editBody(file, (ls) =>
      ls.flatMap((l) =>
        l.endsWith("The pedal stuck.") ? [l, "The bench was dry.", `[${words}] The pin bent.`] : [l],
      ),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(1);
    expect(saved.text).toMatch(/^- body\.md line 6: .*it needs/mu);
  },
);
