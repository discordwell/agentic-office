// A size, a space, an indent or a line spacing past what a save writes is refused on its line, with the most it takes,
// and the other lines are saved: the save ended in an error that said the folder's record was damaged, with the edits
// to copy out by hand.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { newFile, styled, styleXml } from "./testing/new-file.ts";

afterEach(removeCopies);

const BODY = ["[Title] First warp", "The warp slipped.", "The beam held.", "The pedal stuck."];

it("a style's size past the most is refused on its styles.md line, and the body is saved", async () => {
  const file = await newFile("Loom log.docx", BODY, ["[Title]     Constantia 2000"]);
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(1);
  expect(saved.text).toMatch(/styles\.md line \d+: a font size of 2000 pt .* at most 1638 pt/u);
  expect(saved.text).not.toContain("record");
  expect(styled(file)[0]).toEqual(["Title", "First warp"]);
  const path = join(`${file}.ao`, "styles.md");
  writeFileSync(path, readFileSync(path, "utf8").replace("Constantia 2000", "Constantia 20"));
  const next = await runAo(["save", file], {});
  expect(next.exit, next.text).toBe(0);
  expect(styleXml(file, "Title")).toContain('<w:sz w:val="40"/>');
});

describe("a line's own look past the most a save writes", () => {
  it.each([
    ["1639 pt", "a font size of 1639 pt", "at most 1638 pt"],
    ["9000 pt before", "the space before a line of 9000 pt", "at most 1584 pt"],
    ["2000 pt after", "the space after a line of 2000 pt", "at most 1584 pt"],
    ["indent 9000 pt", "an indent of 9000 pt", "at most 1584 pt"],
    ["line 900", "line spacing of 900", "at most 5"],
  ])("[%s] is refused on its line with the most it takes", async (words, said, most) => {
    const file = await newFile("Loom log.docx", BODY);
    expect((await runAo(["save", file], {})).exit).toBe(0);
    editBody(file, (ls) =>
      ls.flatMap((l) =>
        l.endsWith("The warp slipped.")
          ? [l.replace("slipped", "slipped twice")]
          : l.endsWith("The pedal stuck.")
            ? [l, "The bench was dry.", `[${words}] The pin bent.`]
            : [l],
      ),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(1);
    expect(saved.text).toContain(`body.md line 6: `);
    expect(saved.text).toContain(said);
    expect(saved.text).toContain(most);
    expect(saved.text).not.toContain("record");
    expect(styled(file).map(([, t]) => t)).toContain("The warp slipped twice.");
  });

  it("the most itself is written", async () => {
    const file = await newFile("Loom log.docx", ["The beam held.", "[1638 pt] The warp slipped."]);
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
  });
});
