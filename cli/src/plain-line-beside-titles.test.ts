// A line with no [tag] takes the style the folder says one takes, whatever style most of the save's other lines have:
// of three lines of a new file, two titled or two quoted, the plain one is saved as Normal; and a title's style is no
// plain line's, so the line written after the next is no title.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { newFile, styled } from "./testing/new-file.ts";

afterEach(removeCopies);

it("a plain line between two titles is saved, and the next plain line is no title", async () => {
  const file = await newFile("Loom log.docx", ["[Title] First warp", "The warp slipped.", "[Title] Second warp"]);
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(styled(file)).toEqual([
    ["Title", "First warp"],
    [null, "The warp slipped."],
    ["Title", "Second warp"],
  ]);
  const [first = "", second = "", third = ""] = bodyLines(file);
  expect([first, second, third].map((l) => l.replace(/^\{\w+\} /u, ""))).toEqual([
    "[Title] First warp",
    "The warp slipped.",
    "[Title] Second warp",
  ]);
  editBody(file, (ls) => ls.flatMap((l) => (l.endsWith("Second warp") ? [l, "The weave held."] : [l])));
  const next = await runAo(["save", file], {});
  expect(next.exit, next.text).toBe(0);
  expect(styled(file).at(-1)).toEqual([null, "The weave held."]);
});

it("a plain line between two quotes is saved with no style of theirs", async () => {
  const file = await newFile("Loom log.docx", ["[Quote] Slow is best.", "The warp slipped.", "[Quote] Begin at the edge."]);
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(styled(file)).toEqual([
    ["Quote", "Slow is best."],
    [null, "The warp slipped."],
    ["Quote", "Begin at the edge."],
  ]);
});

it("a tag taken off a line in the save that gives two more its style leaves it Normal", async () => {
  const file = await newFile("Loom log.docx", ["[Quote] Slow is best.", "The warp slipped."]);
  expect((await runAo(["save", file], {})).exit).toBe(0);
  editBody(file, (ls) =>
    ls.flatMap((l) =>
      l.endsWith("Slow is best.")
        ? [l.replace("[Quote] ", "")]
        : l.endsWith("The warp slipped.")
          ? ["[Quote] Begin at the edge.", "[Quote] Wait a day.", "[Quote] Then look."]
          : [l],
    ),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(styled(file)[0]).toEqual(["Normal", "Slow is best."]);
});
