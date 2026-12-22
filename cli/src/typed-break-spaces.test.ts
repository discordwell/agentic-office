// A line break typed as " ↵ " in a line of a Word file: the spaces only set the sign apart as it is typed, so the lines
// it parts start and end at their words. Spaces at a break the file has itself stay, and so does an indent of several.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, reopenedLines, written } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** Each paragraph's text as Word shows it with every change taken in: a break as "/", spaces as they are. */
const shown = (file: string): string[] =>
  [...mainXml(file, "/word/document.xml").matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].map(([p]) =>
    [
      ...p
        .replace(/<w:del [\s\S]*?<\/w:del>/gu, "")
        .matchAll(/<w:br\/>|<w:tab\/>|<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu),
    ]
      .map((m) => m[1] ?? (m[0] === "<w:br/>" ? "/" : "\t"))
      .join(""),
  );
const para = (...lines: string[]): string =>
  `<w:p><w:r>${lines.map((t) => `<w:t xml:space="preserve">${t}</w:t>`).join("<w:br/>")}</w:r></w:p>`;

async function edited(
  body: string,
  edit: (lines: string[]) => string[],
  flags: readonly string[] = [],
): Promise<string> {
  const file = wordFile("Beach hours.docx", body);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, edit);
  const out = await runAo(["save", file, ...flags], {});
  expect(out.exit, out.text).toBe(0);
  return file;
}
const added = (line: string) => (ls: string[]) => ls.flatMap((l) => (l.includes("Opens") ? [l, line] : [l]));

describe("the spaces beside a typed line break", () => {
  it("are no part of a new file's lines and cells", async () => {
    const file = written("Beach hours.docx", new Uint8Array());
    rmSync(file);
    expect((await runAo(["new", file], {})).exit).toBe(0);
    editBody(file, (ls) => [
      "The kiosk ↵ sells tea.",
      "| **Day** ↵ **Beach** ↵ **Time** | **Guard ↵ on duty** |",
      "| Monday ↵ *North* | Yes |",
      ...ls.filter((l) => l.includes("⟦end of the")),
    ]);
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    expect(shown(file).slice(0, 5)).toEqual([
      "The kiosk/sells tea.",
      "Day/Beach/Time",
      "Guard/on duty",
      "Monday/North",
      "Yes",
    ]);
  });

  for (const flags of [[], ["--track"]])
    it(`are no part of a changed line${flags.length === 0 ? "" : ", tracked"}`, async () => {
      const file = await edited(
        para("Opens at nine each day."),
        (ls) => ls.map((l) => l.replace("nine each", "ten ↵ each")),
        flags,
      );
      expect(shown(file)[0]).toBe("Opens at ten/each day.");
    });

  it("are no part of the words a comment quotes across such breaks, the file's own break's are", async () => {
    const file = await edited(`${para("Opens at nine ", " each day.")}`, (ls) =>
      ls.flatMap((l) =>
        l.includes("Opens")
          ? [
              l.replace("each day", "each ↵ dry day"),
              '↳ comment on "nine ↵ each ↵ dry": Rain too?',
              "Tea ↵ and rolls",
              '↳ comment on "Tea ↵ and": Which tea?',
            ]
          : [l],
      ),
    );
    const lines = await reopenedLines(file);
    expect(lines.filter((l) => l.includes("↳")).map((l) => /on "(.*)"/u.exec(l)?.[1])).toEqual([
      "nine ↵ each↵dry",
      "Tea↵and",
    ]);
  });

  it("stay at a break the file has itself, in a line that changes and in one that gets another", async () => {
    const file = await edited(`${para("Opens at nine ", " each day.")}${para("Tea ", " and rolls.")}`, (ls) =>
      ls.map((l) => l.replace("nine", "ten").replace("and rolls", "and rolls ↵ and soup")),
    );
    expect(shown(file).slice(0, 2)).toEqual(["Opens at ten / each day.", "Tea / and rolls/and soup."]);
  });

  it("stay in a line of the file's own that lost its anchor", async () => {
    const file = await edited(`${para("Opens at nine ", " each day.")}${para("Tea.")}`, (ls) =>
      ls.map((l) => (l.includes("Opens") ? l.replace(/^\{\w+\} /u, "") : l.replace("Tea", "Soup"))),
    );
    expect(shown(file).slice(0, 2)).toEqual(["Opens at nine / each day.", "Soup."]);
  });

  it("stay where several indent the next line by hand, or one is a no-break space", async () => {
    const file = await edited(para("Opens at nine."), added("Bring ↵    a towel ↵⍽and shoes."));
    expect(shown(file)[1]).toBe("Bring/    a towel/\u00a0and shoes.");
  });
});
