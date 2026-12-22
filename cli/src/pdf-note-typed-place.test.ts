// A new note is placed in notes.md by the words that list a note there: level with a line, or so far down its page.
// Its colour is one word more, after the kind or after the place, whatever the place is.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { lineY, notedPdf, notesOn, sticky, type NoteRead } from "./testing/noted-pdf.ts";
import { addNotes } from "./testing/pdf-written.ts";

afterEach(removeCopies);

const LINES = [
  "The towpath floods at the third lockgate every winter, and at the fourth in some.",
  'Two bollards are "loose", "bent" or missing.',
];

/** A copy that holds two notes on no words: level with the first line, and on an empty part of the page. */
async function opened(): Promise<string> {
  const notes = [
    sticky({ y: lineY(0) - 6, by: "Nettie Voss", text: "Since when?" }),
    sticky({ y: 376, by: "Nettie Voss", text: "A sketch would help." }),
  ];
  const file = written("Towpath.pdf", notedPdf([{ lines: LINES, notes }]));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  return file;
}

const listed = (file: string, text: string): string =>
  readFileSync(join(`${file}.ao`, "notes.md"), "utf8")
    .split("\n")
    .find((l) => l.startsWith("{") && l.endsWith(`: ${text}`)) ?? "";
/** The words before a listed note's author: its page, its kind and where it stands. */
const place = (line: string): string => /^\{\w+\} (.+?), (?:by|written by) /u.exec(line)?.[1] ?? "";

async function saved(file: string, ...lines: string[]): Promise<string> {
  addNotes(file, lines);
  return (await runAo(["save", file, "--author", "Osk Ketteridge"], {})).text;
}
const note = (file: string, text: string): NoteRead | undefined =>
  notesOn(file, 1).find((n) => n.key("Contents") === `(${text})`);
const middle = (n: NoteRead | undefined): number => {
  const box = (n?.key("Rect") ?? "").replace(/[[\]]/gu, "").split(" ").map(Number);
  return ((box[1] ?? 0) + (box[3] ?? 0)) / 2;
};

it("makes a note where another stands of the words that list that one", async () => {
  const file = await opened();
  const [level, down] = [place(listed(file, "Since when?")), place(listed(file, "A sketch would help."))];
  expect(level).toMatch(/^page 1, note level with "The towpath floods at the third [^"]*…"$/u);
  expect(down).toBe("page 1, 50% down, note");
  expect(await saved(file, `${level}: Two winters.`, `on ${down}: I have one.`)).not.toContain("Not written");
  expect(place(listed(file, "Two winters."))).toBe(level);
  expect(place(listed(file, "I have one."))).toBe(down);
  // Each stands at the height of the one listed, within a quarter of an icon's.
  expect(Math.abs(middle(note(file, "Two winters.")) - middle(note(file, "Since when?")))).toBeLessThan(5);
  expect(Math.abs(middle(note(file, "I have one.")) - middle(note(file, "A sketch would help.")))).toBeLessThan(5);
});

it("takes a colour on a note's line after its kind or its place, at a height and level with words", async () => {
  const file = await opened();
  const said = await saved(
    file,
    "icon in blue on page 1, 30% down: One.",
    "on page 1, 40% down in blue: Two.",
    'on page 1 level with "Two bollards" in blue: Three.',
    'highlight on page 1 "Two bollards" in blue: Four.',
  );
  expect(said).not.toContain("Not written");
  const inks = ["One.", "Two.", "Three."].map((t) => note(file, t)?.key("C"));
  expect(new Set(inks).size).toBe(1);
  expect(inks[0]).not.toBe(note(file, "Since when?")?.key("C"));
  expect(["One.", "Two.", "Three.", "Four."].map((t) => place(listed(file, t)))).toEqual([
    "page 1, 30% down, note in blue",
    "page 1, 40% down, note in blue",
    `page 1, note in blue level with "Two bollards are "loose", "bent" or missing."`,
    'page 1, highlight in blue on "Two bollards"',
  ]);
});

it("reads the quoted words whole where they hold quotes, and the text where it does", async () => {
  const file = await opened();
  const said = await saved(
    file,
    'on page 1 "are "loose", "bent" or missing": Which?',
    'on page 1, 60% down: The sign says "Slow", in red: keep it.',
  );
  expect(said).not.toContain("Not written");
  expect(place(listed(file, "Which?"))).toBe('page 1, highlight on "are "loose", "bent" or missing"');
  expect(place(listed(file, 'The sign says "Slow", in red: keep it.'))).toBe("page 1, 60% down, note");
});

it("names the forms where a line asks for what marks no words, or a colour twice", async () => {
  const file = await opened();
  const said = await saved(
    file,
    'underline on page 1 level with "Two bollards": One.',
    "icon in blue on page 1, 40% down in red: Two.",
  );
  expect(said.match(/`on page 3 level with "words": text` or `on page 3, 40% down: text`/gu)).toHaveLength(2);
  expect(notesOn(file, 1)).toHaveLength(2);
});

it("says how far down its page a printed note went that marks nothing there, and beside what one went that does", async () => {
  const file = await opened();
  const said = await saved(
    file,
    "printed on page 1, 60% down: The lockgate is due in May.",
    'printed on page 1 level with "Two bollards": One is gone.',
    'printed on page 1 "missing": Which?',
  );
  const receipt = (n: number): string => said.split("\n").filter((l) => /a printed note added/u.test(l))[n] ?? "";
  expect(receipt(0)).toMatch(/added on page 1; its text is printed 60% down the page, at 9 pt on one line$/u);
  expect(receipt(1)).toMatch(
    /added on page 1; its text is printed \d+% down the page, level with "Two bollards are [^\n]*", at 9 pt on one line$/u,
  );
  expect(receipt(2)).toMatch(/on "missing"; its text is printed beside it at 9 pt on one line, level with/u);

  const listing = join(`${file}.ao`, "notes.md");
  writeFileSync(listing, readFileSync(listing, "utf8").replace("due in May.", "due in May or June."));
  expect((await runAo(["save", file], {})).text).toMatch(
    /a printed note changed on page 1; its text is printed 60% down the page, at 9 pt on one line$/mu,
  );
});

it("keeps a printed note at its place on the page as its text is changed, its end where it was", async () => {
  const file = await opened();
  await saved(file, "printed on page 1, 60% down: Ask.", 'printed on page 1 level with "Two bollards": Which?');
  const box = (text: string): number[] => (note(file, text)?.key("Rect") ?? "").replace(/[[\]]/gu, "").split(" ").map(Number);
  const [ask, which] = [box("Ask."), box("Which?")];
  const listing = join(`${file}.ao`, "notes.md");
  const change = async (from: string, to: string): Promise<void> => {
    writeFileSync(listing, readFileSync(listing, "utf8").replace(`: ${from}`, `: ${to}`));
    expect((await runAo(["save", file], {})).text).toContain("a printed note changed on page 1");
  };
  await change("Ask.", "Ask the lockkeeper in May.");
  await change("Which?", "Which two?");
  await change("Ask the lockkeeper in May.", "Ask the lockkeeper in June.");
  for (const [was, now] of [
    [ask, box("Ask the lockkeeper in June.")],
    [which, box("Which two?")],
  ] as const) {
    // Its right end and its top, within a point.
    expect(Math.abs((now[2] ?? 0) - (was[2] ?? 0))).toBeLessThan(1);
    expect(Math.abs((now[3] ?? 0) - (was[3] ?? 0))).toBeLessThan(1);
  }
});
