// Word numbers a file's notes itself, so a note is its notes.md line, {anchor} [^N]: its words, and not its N. Notes
// numbered on by hand, in notes.md, in the body or in both, are the notes they were; a new note may take a number that
// others moved off; a notes.md line typed again without its anchor is its note's still. What a save cannot read so it
// refuses with a line to write that loses no note, and a mark is never taken off a line while its note's line stands.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { noteRef, wordMadeFile } from "./testing/word-notes.ts";
import { editStyles } from "./testing/word.ts";

afterEach(removeCopies);

const p = (...runs: string[]): string =>
  `<w:p>${runs.map((r) => (r.startsWith("<") ? r : `<w:r><w:t xml:space="preserve">${r}</w:t></w:r>`)).join("")}</w:p>`;
const NOTES = ["Gate ledger, leaf 2.", "Toll book, leaf 5.", "Tide table, March.", "Pilot's diary."];
/** Four notes, the second and third in one paragraph. */
const lock = (): string =>
  wordMadeFile(
    "Lock history.docx",
    [
      p("The gate was hung in May.", noteRef("footnote", 1)),
      p(
        "The toll was one penny.",
        noteRef("footnote", 2),
        " High water came at noon.",
        noteRef("footnote", 3),
      ),
      p("The pilot kept a diary.", noteRef("footnote", 4)),
      p("The lock is shut in winter."),
    ].join(""),
    { footnotes: NOTES },
  );

type Edit = (line: string) => string | null;
const change =
  (edit: Edit) =>
  (lines: string[]): string[] =>
    lines.flatMap((l) => edit(l) ?? []);
const swap = (...pairs: (readonly [string, string])[]): Edit => {
  const by = new Map(pairs);
  return (l) => pairs.reduce((x, [from]) => x.replace(from, `\u0001${from}\u0001`), l).replace(/\u0001([^\u0001]*)\u0001/gu, (_, from: string) => by.get(from) ?? from);
};
const without =
  (words: string): Edit =>
  (l) =>
    l.includes(words) ? null : l;
const notesFile = (file: string): string => join(`${file}.ao`, "notes.md");
const notesLines = (file: string): string[] => readFileSync(notesFile(file), "utf8").split("\n");
const editNotes = (file: string, edit: (lines: string[]) => string[]): void =>
  writeFileSync(notesFile(file), edit(notesLines(file)).join("\n"));
const save = async (file: string): Promise<{ exit: number; text: string }> => {
  const { exit, text } = await runAo(["save", file], {});
  return { exit, text };
};

/** The body's text with each mark as its note's words, and struck notes left out: which note stands where. */
function read(file: string): string {
  const words = new Map(
    notesLines(file).flatMap((l) => {
      const m = /^(?:\{\w{6}\} )?(\[\^e?\d+\]): (.*)$/u.exec(l);
      return m === null ? [] : [[m[1] ?? "", m[2] ?? ""] as const];
    }),
  );
  return bodyLines(file)
    .filter((l) => l.startsWith("{"))
    .map((l) => l.slice(9).replace(/\[\^e?\d+\]/gu, (m) => `<${words.get(m) ?? "no note"}>`))
    .join("\n");
}

const WHOLE = [
  "The gate was hung in May.<Gate ledger, leaf 2.>",
  "The toll was one penny.<Toll book, leaf 5.> High water came at noon.<Tide table, March.>",
  "The pilot kept a diary.<Pilot's diary.>",
  "The lock is shut in winter.",
];

for (const tracked of [false, true])
  describe(`notes numbered on by hand${tracked ? ", tracked" : ""}`, () => {
    const opened = async (): Promise<string> => {
      const file = lock();
      await runAo(["open", file, ...(tracked ? ["--track"] : [])], {});
      return file;
    };
    const sentenceOut = swap(["The toll was one penny.[^2] ", ""]);
    const down = swap(["[^3]", "[^2]"], ["[^4]", "[^3]"]);
    const LESS = [WHOLE[0], "High water came at noon.<Tide table, March.>", ...WHOLE.slice(2)];

    it.each([
      ["in both files", down, down],
      ["in the body alone", down, (l: string) => l],
      ["in notes.md alone", (l: string) => l, down],
    ] as const)(
      "are the notes they were after a sentence and its note were taken out: %s",
      async (_, body, list) => {
        const file = await opened();
        editBody(file, change((l) => body(sentenceOut(l) ?? "")));
        editNotes(file, (ls) => change((l) => list(l))(change(without("Toll book"))(ls)));
        const out = await save(file);
        expect(out.exit, out.text).toBe(0);
        expect(read(file)).toBe(LESS.join("\n"));
        expect(notesLines(file).some((l) => l.includes("Toll book"))).toBe(false);
      },
    );

    it("are the notes they were after a new note was put among them", async () => {
      const file = await opened();
      const up = swap(["[^2]", "[^3]"], ["[^3]", "[^4]"], ["[^4]", "[^5]"]);
      editBody(
        file,
        change((l) => (up(l) ?? "").replace("The toll was", "The toll[^2] was")),
      );
      editNotes(file, (ls) =>
        change(up)(ls).flatMap((l) =>
          l.includes("Toll book") ? ["[^2]: Set by the parish.", l] : [l],
        ),
      );
      const out = await save(file);
      expect(out.exit, out.text).toBe(0);
      expect(read(file)).toBe(
        WHOLE.join("\n").replace("The toll was", "The toll<Set by the parish.> was"),
      );
    });

    it("are the notes they were when a new note is typed under a number one of them keeps", async () => {
      const file = await opened();
      editBody(file, change(swap(["hung in May.[^1]", "hung[^2] in May.[^1]"])));
      editNotes(file, (ls) => [...ls.filter((l) => l !== ""), "[^2]: By two men.", ""]);
      const out = await save(file);
      expect(out.exit, out.text).toBe(0);
      expect(read(file)).toBe(WHOLE.join("\n").replace("hung in", "hung<By two men.> in"));
    });

    it("with a note deleted there and its number given to a new note elsewhere are that new note", async () => {
      const file = await opened();
      editBody(
        file,
        change(swap(["one penny.[^2]", "one penny."], ["in winter.", "in winter.[^2]"])),
      );
      editNotes(file, (ls) => [
        ...ls.filter((l) => l !== "" && !l.includes("Toll book")),
        "[^2]: Ice from December.",
        "",
      ]);
      const out = await save(file);
      expect(out.exit, out.text).toBe(0);
      expect(read(file)).toBe(
        [
          WHOLE[0],
          "The toll was one penny. High water came at noon.<Tide table, March.>",
          WHOLE[2],
          "The lock is shut in winter.<Ice from December.>",
        ].join("\n"),
      );
    });
  });

describe("a mark whose note a save cannot tell", () => {
  it("is refused with the number to write, and no note goes", async () => {
    const file = lock();
    await runAo(["open", file], {});
    // The toll's line is deleted in notes.md, and the pilot's mark was typed on a line of its own as the toll's.
    editBody(
      file,
      change(
        swap(
          ["The toll was one penny.[^2] ", ""],
          ["The pilot kept a diary.[^4]", "A diary was kept by the pilot, it is said.[^2]"],
        ),
      ),
    );
    editNotes(file, change(without("Toll book")));
    const out = await save(file);
    expect(out.exit).not.toBe(0);
    expect(out.text).toContain("Notes number themselves");
    const fix = /write instead: (\{\w{6}\} A diary was kept .*)/u.exec(out.text)?.[1] ?? "";
    expect(fix).not.toBe("");
    editBody(
      file,
      change((l) => (l.includes("A diary was kept") ? fix : l)),
    );
    const again = await save(file);
    expect(again.exit, again.text).toBe(0);
    expect(read(file)).toContain("it is said.<Pilot's diary.>");
    expect(read(file)).toContain("High water came at noon.<Tide table, March.>");
  });

  it("goes with its note's line when that line's anchor is none of the file's", async () => {
    const file = lock();
    await runAo(["open", file], {});
    editBody(file, change(swap(["in winter.", "in winter.[^2]"], ["one penny.[^2]", "one penny.[^5]"])));
    editNotes(file, (ls) =>
      ls.flatMap((l) =>
        l.includes("Toll book")
          ? ["{zz9zz9} [^2]: Ice from December.", "{yy8yy8} [^5]: Toll book, leaf 5."]
          : [l],
      ),
    );
    const out = await save(file);
    expect(out.exit, out.text).toBe(0);
    expect(out.text).toContain("{zz9zz9} and 1 more are no anchors of this document");
    expect(read(file)).toBe(
      WHOLE.join("\n").replace("in winter.", "in winter.<Ice from December.>"),
    );
  });

  it("keeps its note when the anchor of its notes.md line is mistyped", async () => {
    const file = lock();
    await runAo(["open", file], {});
    const own = notesLines(file).find((l) => l.includes("Toll book")) ?? "";
    const typed = `{${own[1] === "9" ? "8" : "9"}${own.slice(2)}`;
    editNotes(file, (ls) => ls.map((l) => (l === own ? typed.replace("leaf 5", "leaf 6") : l)));
    const out = await save(file);
    expect(out.exit, out.text).toBe(0);
    expect(out.text).toContain(`${typed.slice(0, 8)} is no anchor of this document: read as ${own.slice(0, 8)}`);
    expect(read(file)).toBe(WHOLE.join("\n").replace("leaf 5", "leaf 6"));
  });
});

describe("notes.md typed again without its anchors", () => {
  const bare = (ls: string[]): string[] => ls.map((l) => l.replace(/^\{\w{6}\} /u, ""));

  it("is the same notes, one with other words edited", async () => {
    const file = lock();
    await runAo(["open", file], {});
    editNotes(file, (ls) => bare(ls).map((l) => l.replace("leaf 5", "leaf 6")));
    const out = await save(file);
    expect(out.exit, out.text).toBe(0);
    expect(read(file)).toBe(WHOLE.join("\n").replace("leaf 5", "leaf 6"));
  });

  it("is the same notes under the numbers they were given with one deleted", async () => {
    const file = lock();
    await runAo(["open", file], {});
    const down = swap(["[^3]", "[^2]"], ["[^4]", "[^3]"]);
    editBody(file, change((l) => down(l.replace("one penny.[^2]", "one penny."))));
    editNotes(file, (ls) => change(down)(bare(ls).filter((l) => !l.includes("Toll book"))));
    const out = await save(file);
    expect(out.exit, out.text).toBe(0);
    expect(read(file)).toBe(WHOLE.join("\n").replace("<Toll book, leaf 5.>", ""));
  });
});

it("saves a file in which another program gave a note the id of the line over the notes", async () => {
  const file = lock();
  editStyles(file, (xml) => xml.replace(/w:id="0"/u, 'w:id="1"'), "/word/footnotes.xml");
  await runAo(["open", file], {});
  editBody(file, change((l) => l.replace("in winter", "from May")));
  const out = await save(file);
  expect(out.exit, out.text).toBe(0);
  expect(read(file)).toBe(WHOLE.join("\n").replace("in winter", "from May"));
});
