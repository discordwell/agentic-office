// A save under another name signs its new comments with that name too, so a note the agent means for the person it works
// for goes out as the other side's: the receipt says whose name they carry, how many they are, and how to sign them
// with another, which a save of the lines written so does. With no name given, a tracked save's comments carry the name
// its changes do, as one hand has one name in a file; a direct save's carry "Author", which Word itself writes on every
// comment of a file its personal information is taken out of, so that file goes out with no name of ao's in it.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** An open file in which two lines have a comment the agent has typed and not saved. */
async function noted(...flags: string[]): Promise<string> {
  const file = wordFile(
    "Mooring terms.docx",
    "<w:p><w:r><w:t>The berth is let for a year.</w:t></w:r></w:p><w:p><w:r><w:t>Fees are paid in spring.</w:t></w:r></w:p>",
  );
  await runAo(["open", file, ...flags], {});
  editBody(file, (ls) =>
    ls.flatMap((l) =>
      l.includes("a year")
        ? [l.replace("a year", "two years"), '  ↳ comment on "berth": Ask for the inner one.']
        : l.includes("spring")
          ? [l, '  ↳ comment on "spring": We would rather pay in autumn.']
          : [l],
    ),
  );
  return file;
}
const signers = (file: string): string[] =>
  [...mainXml(file, "/word/comments.xml").matchAll(/<w:comment [^>]*w:author="([^"]*)"/gu)].map(
    (m) => m[1] ?? "",
  );

it("new comments of a tracked save with no name given carry the one its changes do", async () => {
  const file = await noted("--track");
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(signers(file)).toEqual(["Agent", "Agent"]);
  expect(mainXml(file)).toMatch(/<w:ins [^>]*w:author="Agent"/u);
  expect(bodyLines(file).join("\n")).toContain('comment #1 by Agent on "berth"');
});

it("new comments of a direct save with no name given carry the one Word itself writes for nobody", async () => {
  const file = await noted();
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(signers(file)).toEqual(["Author", "Author"]);
  expect(mainXml(file, "/word/comments.xml").match(/w:initials="[^"]*"/gu)).toEqual(['w:initials="A"', 'w:initials="A"']);
  expect(mainXml(file)).not.toContain('"Agent"');
  expect(bodyLines(file).join("\n")).toContain('comment #1 by Author on "berth"');
});

describe("new comments saved under another name", () => {
  it("are said to carry it, and the line's way signs them with another", async () => {
    const file = await noted("--track");
    const saved = await runAo(["save", file, "--track", "--author", "Odo Pelt"], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.text).toContain('2 new comments are signed "Odo Pelt", as --author asked.');
    expect(saved.text).toContain('("Agent" is ao\'s own)');
    expect(signers(file)).toEqual(["Odo Pelt", "Odo Pelt"]);
    editBody(file, (ls) => ls.map((l) => l.replace(/comment #\d+ by Odo Pelt on/u, "comment on")));
    const again = await runAo(["save", file, "--author", "Agent"], {});
    expect(again.exit, again.text).toBe(0);
    expect(signers(file)).toEqual(["Agent", "Agent"]);
    expect(again.text).not.toContain("signed");
    expect(bodyLines(file).join("\n")).toContain("pending insertion by Odo Pelt");
  });

  it("are said for a reply alone, and not for changes alone nor under ao's own name", async () => {
    const file = await noted("--track");
    expect((await runAo(["save", file], {})).text).not.toContain("signed");
    editBody(file, (ls) => ls.map((l) => l.replace("in spring", "each spring")));
    const words = await runAo(["save", file, "--author", "Odo Pelt"], {});
    expect(words.exit, words.text).toBe(0);
    expect(words.text).not.toContain("signed");
    editBody(file, (ls) =>
      ls.flatMap((l) => (l.includes("comment #1 ") ? [l, "  ↳ reply #1: The inner one is taken."] : [l])),
    );
    expect((await runAo(["save", file, "--author", "Odo Pelt"], {})).text).toContain(
      '1 new reply is signed "Odo Pelt", as --author asked.',
    );
  });
});
