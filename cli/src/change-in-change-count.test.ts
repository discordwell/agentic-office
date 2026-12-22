// A tracked deletion of words another author's pending insertion holds stands inside it in the file, and both changes
// are pending: a save's receipt and ao look count each, by its author, where they counted only the inner one. Words of
// the insertion on either side of the deletion are still one insertion.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { drawing, run } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** What the receipt and ao look count once "Pascoe Ludd" strikes `words` out of the insertion. */
async function struck(words: string): Promise<{ saved: string; looked: string }> {
  const file = wordFile(
    "Hive log.docx",
    `<w:p>${run("Smoke is used once")}<w:ins w:id="7" w:author="Ottiwell Orrell" w:date="2026-05-04T09:00:00Z">${run(" a week in dry spells")}</w:ins>${run(".")}</w:p>`,
  );
  const as = ["--track", "--author", "Pascoe Ludd"];
  expect((await runAo(["open", file, ...as], {})).exit).toBe(0);
  editBody(file, (lines) => lines.map((l) => (l.startsWith("{") ? l.replace(words, "") : l)));
  const saved = await runAo(["save", file, ...as], {});
  expect(saved.exit, saved.text).toBe(0);
  const looked = await runAo(["look", file], drawing([["Smoke is used once."]]));
  return {
    saved: /^The saved file holds (.*?):? (?:and|a count)/mu.exec(saved.text)?.[1] ?? "",
    looked: looked.text.split("\n").find((l) => l.startsWith("Not drawn:")) ?? "",
  };
}

describe("a deletion inside another author's insertion", () => {
  it("counts beside the insertion it takes whole", async () => {
    const { saved, looked } = await struck(" a week in dry spells");
    expect(saved).toBe(
      "2 tracked changes (1 insertion, 1 deletion; 1 by Ottiwell Orrell, 1 by Pascoe Ludd)",
    );
    expect(looked).toContain("the file's 2 pending changes");
    expect(looked).toContain("(1 by Ottiwell Orrell, 1 by Pascoe Ludd)");
  });

  it("leaves the insertion one change where words of it stand on both sides", async () => {
    expect((await struck(" in")).saved).toBe(
      "2 tracked changes (1 insertion, 1 deletion; 1 by Ottiwell Orrell, 1 by Pascoe Ludd)",
    );
  });
});
