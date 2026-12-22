// A new list item takes the list the document's own items use, one the same save takes out too, and never the style of
// the plain lines beside it: a bullet written in place of the last one keeps its style and its list, in a file most of
// whose lines are quotes; a style named on the line is its style, a List Number a numbered item's; and the first
// numbered item of a file with numbered headings is no heading. One typed under an item that the save sets a level in
// is of that item's list, not of the first list of their run.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, removeCopies } from "./testing/files.ts";
import {
  aoMade,
  firstLevel,
  item,
  numbersOf,
  otherTool,
  para,
  paragraphOf,
  savedWith,
  SAVES,
} from "./testing/lists.ts";
import { level } from "./testing/word-notes.ts";

afterEach(removeCopies);

/** A new file whose unmarked lines are quotes, with one bullet under a line in Normal. */
const quoted = (): Promise<string> =>
  aoMade("Ferry notes.docx", [
    "# Crossing",
    "[Quote] Mind the ramp.",
    "[Quote] Bikes go first.",
    "[Normal] What to pack.",
    "- old rope",
  ]);
/** The folder's lines with the bullet's line replaced by these. */
const inPlace =
  (...now: string[]) =>
  (lines: string[]): string[] =>
    lines.flatMap((l) => (l.includes("old rope") ? now : [l]));

describe.each(SAVES)("in a $how save", ({ flags }) => {
  it("a bullet in place of the last one is of its style and in its list, under no tag of the quotes", async () => {
    const file = await quoted();
    const was = paragraphOf(file, "old rope");
    await savedWith(file, flags, inPlace("- a flask", "- dry socks"));
    expect(was.style).toBe("ListBullet");
    expect([paragraphOf(file, "a flask"), paragraphOf(file, "dry socks")]).toEqual([was, was]);
    expect(bodyLines(file).filter((l) => /^\{.*(?:flask|socks)/u.test(l))).toEqual([
      expect.stringMatching(/ - ⟨•⟩ a flask$/u),
      expect.stringMatching(/ - ⟨•⟩ dry socks$/u),
    ]);
  });

  it("the style named on it is taken", async () => {
    const file = await quoted();
    const was = paragraphOf(file, "old rope");
    await savedWith(file, flags, inPlace("[List Bullet] - a flask"));
    expect(paragraphOf(file, "a flask")).toEqual(was);
  });
});

it("a line named List Number is a numbered item, from 1 or in the form typed on it", async () => {
  const file = await quoted();
  await savedWith(
    file,
    [],
    inPlace("[List Number] - find the pier", "[List Number] - buy a ticket"),
  );
  const [first, second] = ["find the pier", "buy a ticket"].map((w) => paragraphOf(file, w));
  expect(first?.style).toBe("ListNumber");
  expect(second).toEqual(first);
  expect(await numbersOf(file, "find the pier", "buy a ticket")).toEqual(["1.", "2."]);
  const typed = await quoted();
  await savedWith(typed, [], inPlace("[List Number] - a) find the pier", "- b) buy a ticket"));
  expect(paragraphOf(typed, "buy a ticket")).toEqual(paragraphOf(typed, "find the pier"));
  expect(paragraphOf(typed, "find the pier").style).toBe("ListNumber");
  expect(await numbersOf(typed, "find the pier", "buy a ticket")).toEqual(["a)", "b)"]);
});

it("a bullet in place of one above a numbered list stays a bullet, and the list keeps its numbers", async () => {
  const file = await aoMade("Ferry notes.docx", [
    "What to pack.",
    "- old rope",
    "1. find the pier",
    "2. buy a ticket",
  ]);
  const was = paragraphOf(file, "old rope");
  await savedWith(file, [], inPlace("- a flask"));
  expect(paragraphOf(file, "a flask")).toEqual(was);
  expect(await numbersOf(file, "a flask", "find the pier", "buy a ticket")).toEqual([
    "•",
    "1.",
    "2.",
  ]);
});

it("the first numbered item of a file with numbered headings is a list item, not a heading", async () => {
  const heading = (s: string): string =>
    para(s, '<w:pStyle w:val="Heading1"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="7"/></w:numPr>');
  const file = otherTool(
    "Ferry rules.docx",
    [heading("Crossing"), para("Mind the ramp."), heading("Return"), para("Bikes go first.")].join(""),
    '<w:abstractNum w:abstractNumId="7"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="432" w:hanging="432"/></w:pPr></w:lvl></w:abstractNum>',
    '<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num>',
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  await savedWith(file, [], (ls) =>
    ls.flatMap((l) => (l.includes("Bikes go first.") ? [l, "1. find the pier"] : [l])),
  );
  const made = paragraphOf(file, "find the pier");
  expect(made.style).toBe("ListParagraph");
  expect(firstLevel(file, made.numId)).toMatch(/^decimal %1\. from 1 /u);
  expect(await numbersOf(file, "Return", "find the pier")).toEqual(["2.", "1."]);
});

it.each(SAVES)("an item under one that the save sets a level in is of its list ($how)", async ({ flags }) => {
  const levels = [level(0, "%1.", 360, 360), level(1, "%1.%2.", 720, 360), level(2, "%1.%2.%3.", 1080, 360)];
  const [first, second] = [7, 8].map(
    (n) => `<w:abstractNum w:abstractNumId="${n}">${levels.join("")}</w:abstractNum>`,
  );
  const inner = para("Walk the bikes.", '<w:numPr><w:ilvl w:val="1"/><w:numId w:val="8"/></w:numPr>');
  const file = otherTool(
    "Ferry rules.docx",
    [item("Mind the ramp.", 7), item("Bikes go first.", 8), inner, para("Wave to the crew.")].join(""),
    `${first}${second}`,
    [7, 8].map((n) => `<w:num w:numId="${n}"><w:abstractNumId w:val="${n}"/></w:num>`).join(""),
  );
  await savedWith(file, flags, (ls) =>
    ls.flatMap((l) => {
      if (!/Bikes go|Walk the/u.test(l)) return [l];
      const deeper = l.replace("- ⟨", "  - ⟨");
      return l.includes("Walk the") ? [deeper, "    - Lift them over."] : [deeper];
    }),
  );
  expect(paragraphOf(file, "Lift them over.").numId).toBe("8");
  expect(await numbersOf(file, "Walk the bikes.", "Lift them over.")).toEqual(["1.1.1.", "1.1.2."]);
});
