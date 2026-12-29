import { part, reading } from "@agentic-office/calls/pdf/testing/calls";
import { pdf, textField, type Annot, type Text } from "@agentic-office/calls/pdf/testing/pdf";
import { expect, test } from "vitest";
import { objectWith, opened, saved, type Folder } from "./testing/folder.ts";

const at = (x: number, y: number, words: string, size = 11): Text => ({ at: [x, y], words, size });
const theirs = (y: number, by: string, words: string, more = "/M (D:20270210090000Z)"): Annot => ({ box: [540, y, 20, 20], keys: `/Subtype /Text /T (${by}) /Contents (${words}) /F 28 ${more}` });
const PATH = pdf([
  {
    text: [at(72, 60, "Towpath 2031", 9), at(72, 100, "The towpath floods at the third lockgate every winter, and at the fourth in some."), at(72, 140, 'Two bollards are "loose", "bent" or missing.'), at(72, 180, "The deposit is two months."), at(72, 420, "Warden")],
    on: [theirs(90, "Nettie Voss", "Since when?"), theirs(130, "Lune Press", "Agreed, both.", "/M (D:202609) /IRT {m0}"), theirs(400, "Lune Press", "A sketch would help.", "/M (D:00000000000000)"), { box: [160, 407, 200, 18], keys: textField("warden") }],
  },
  { text: [at(72, 60, "Towpath 2031", 9), at(72, 120, "Towpath 2031", 20), at(72, 180, "Total due: 640.00")] },
]);
/** The lines of notes.md, without their anchors. */
const lines = (f: Folder): string[] => f.text("notes.md").split("\n").filter((l) => l.startsWith("{")).map((l) => l.replace(/^\{\w+\} /u, ""));
/** The anchor of the line with these words, in braces. */
const anchor = (f: Folder, words: string, file = "notes.md"): string => /^\{\w+\}/u.exec(f.line(file, words))?.[0] ?? "";
const marks = async (f: Folder): Promise<{ readonly words: string | null; readonly kind: string; readonly on: string | null; readonly colour: string | null; readonly author: string | null; readonly answers: string | null; readonly box: readonly number[] }[]> => part(await reading(f.bytes), "marks");
const mark = async (f: Folder, words: string): Promise<Awaited<ReturnType<typeof marks>>[number]> => {
  const m = (await marks(f)).find((x) => x.words === words);
  if (m === undefined) throw new Error(words);
  return m;
};

test("notes.md has a line for each note: where it stands, who wrote it, the day as far as the file has one, and that another's is only to be read", async () => {
  const f = await opened(PATH);
  expect(lines(f)).toEqual([
    'page 1, note level with "The towpath floods at the third lockgate every…", by Nettie Voss, 2027-02-10 (read only): Since when?',
    `page 1, note replying to ${anchor(f, "Since when")}, by Lune Press, 2026-09 (read only): Agreed, both.`,
    'page 1, note level with "Warden", by Lune Press (read only): A sketch would help.',
  ]);
});

test("a line puts a note where it says, on words, after them, beside them or at a height of the page, in the colour it names, and the note is listed there", async () => {
  const cases: [string, Partial<Awaited<ReturnType<typeof mark>>>, string][] = [
    ['on page 1 "third lockgate every winter": X.', { kind: "highlight", on: "third lockgate every winter" }, 'page 1, highlight on "third lockgate every winter"'],
    ['underline on page 1 "deposit": X.', { kind: "underline", on: "deposit" }, 'page 1, underline on "deposit"'],
    ['on page 1 "are "loose", "bent" or missing": X.', { kind: "highlight", on: 'are "loose", "bent" or missing' }, 'page 1, highlight on "are "loose", "bent" or missing"'],
    ['highlight on page 2 "Total due" in red: X.', { kind: "highlight", on: "Total due", colour: "#ff9999" }, 'page 2, highlight in red on "Total due"'],
    ['icon in green on page 1 "Two bollards": X.', { kind: "note", on: "Two bollards", colour: "#99e699" }, 'page 1, note in green on "Two bollards"'],
    ['on page 1 level with "The deposit": X.', { kind: "note", on: null, colour: "#ffd133" }, 'page 1, note level with "The deposit is two months."'],
    ['on page 1 after "loose": X.', { kind: "note", on: "loose" }, 'page 1, note after "loose"'],
    ["icon in blue on page 1, 60% down: X.", { kind: "note", on: null, colour: "#9eccff" }, "page 1, 60% down, note in blue"],
    ['on page 2 "# Towpath 2031" #2: X.', { kind: "highlight", on: "Towpath 2031" }, 'page 2, highlight on "Towpath 2031"'],
  ];
  for (const [line, note, listed] of cases) {
    const s = await saved(await opened(PATH), { notes: [line] }, "Osk Ketteridge");
    expect(await mark(s, "X.")).toMatchObject({ ...note, author: "Osk Ketteridge" });
    expect(lines(s).filter((l) => l.endsWith(": X."))).toEqual([`${listed}, written by ao as Osk Ketteridge, 2027-03-02: X.`]);
  }
});

test("a note on a field stands at the end of its box, the reply to a note is in its thread beside it, and a save that names nobody signs neither", async () => {
  const f = await opened(PATH);
  const s = await saved(f, { notes: [`on ${anchor(f, "Warden", "fields.md")}: Who is it?`, `reply on ${anchor(f, "Since when")}: Since 2029.`] });
  const [asked, answer, first] = [await mark(s, "Who is it?"), await mark(s, "Since 2029."), await mark(s, "Since when?")];
  expect([asked.author, answer.author, asked.box, s.said]).toEqual([null, null, [360, 407, 20, 20], expect.stringContaining("The new notes carry no author's name")]);
  expect([answer.answers !== null, answer.box[1], answer.box[0]]).toEqual([true, first.box[1], expect.toSatisfy((x: number) => Math.abs(x - 540) >= 20 && Math.abs(x - 540) < 40)]);
});

test("a note of ao's is worded otherwise, coloured, moved and taken out by its line, and nothing of its old words stays in the file", async () => {
  const first = await saved(await opened(PATH), { notes: ['on page 1 "deposit": Two?', 'icon on page 1 "Two bollards": Count them.', "on page 2, 50% down: Out of date."] });
  const s = await saved(first, { notes: (t) => t.replace(": Two?", ": Three?").replace("highlight on", "highlight in green on").replace('note on "Two bollards"', 'note on "The towpath"').replace(/.*Out of date.*\n/u, "") });
  expect(await mark(s, "Three?")).toMatchObject({ on: "deposit", colour: "#99e699" });
  expect([lines(s).slice(3), (await marks(s)).length]).toEqual([['page 1, highlight in green on "deposit", 2027-03-02: Three?', 'page 1, note on "The towpath", 2027-03-02: Count them.'], 5]);
  expect(["Two?", "Out of date"].filter((w) => Buffer.from(s.bytes).includes(w))).toEqual([]);
});

test("another's note stays when its line is changed or deleted, and goes, also from the file's bytes, by a line that asks for it or for all of a person's", async () => {
  const f = await opened(PATH);
  const kept = await saved(f, { notes: (t) => t.replace(/.*A sketch would.*\n/u, "").replace("Since when?", "Since May?") });
  expect([await marks(kept), kept.problems.length]).toEqual([await marks(f), 2]);
  expect(kept.said).toContain(`write \`remove ${anchor(f, "A sketch")}\`, or \`remove notes by "Lune Press"\``);
  const one = await saved(f, { notes: [`remove ${anchor(f, "Since when")}`] });
  expect([(await marks(one)).length, one.said]).toEqual([3, expect.stringContaining(`its replies ${anchor(f, "Agreed")} would answer no note`)]);
  const all = await saved(f, { notes: ['remove notes by "Lune Press"'] });
  expect([(await marks(all)).map((m) => m.words), ["sketch", "Agreed"].filter((w) => Buffer.from(all.bytes).includes(w))]).toEqual([["Since when?"], []]);
});

test("a line that no note can be made from is told with the line to write instead, and the notes beside it are written", async () => {
  const cases: [string, string][] = [
    ["highlight in red on page 1: Not this.", 'write `highlight in red on page 1 "the words to mark": Not this.`, or `icon in red on page 1: Not this.`'],
    ['highlight on page 2 "Total due"', 'write `highlight on page 2 "Total due": what to say`'],
    ['highlight in pink on page 2 "Total due": Which?', 'pink is none: write `highlight on page 2 "Total due": Which?`'],
    ['highlight in blue "Total due": Which?', "it names no page: write `highlight in blue on page 1"],
    ["icon in blue on page 1, 40% down in red: Two.", '`on page 3 level with "words": text` or `on page 3, 40% down: text`'],
    ["Please ask about the deposit.", "a new note is a line `on {anchor}: text`"],
    ['on page 2 "Withies sold": To whom?', '"Withies sold" is not on page 2'],
    ['on page 2 "Towpath 2031": Which?', 'is in 2 places'],
  ];
  for (const [line, answer] of cases) {
    const s = await saved(await opened(PATH), { notes: [line, 'on page 1 "deposit": Two?'] });
    expect([s.said.split("\n").find((l) => l.startsWith("  notes.md line")), s.line("notes.md", line)]).toEqual([expect.stringContaining(answer), line]);
    expect((await marks(s)).length).toBe(4);
  }
});

test("a printed note stands on the page beside its words, in one size and with no border, keeps its place when it is worded otherwise, and signs are drawn", async () => {
  const first = await saved(await opened(PATH), { notes: ['printed on page 1 "missing": Which?', 'printed in red on page 1 "months": 2 × π ≤ 7', "printed on page 1, 60% down: Ask."] });
  const [which, sign, ask] = [await mark(first, "Which?"), await mark(first, "2 × π ≤ 7"), await mark(first, "Ask.")];
  expect([which.box[1], sign.box[1], ask.box[1]].map((y) => Math.round(y ?? 0))).toEqual([131, 171, 505]);
  expect([which.box[0], sign.box[0]]).toEqual([expect.toSatisfy((x: number) => x > 285 && x < 300), expect.toSatisfy((x: number) => x > 205 && x < 220)]);
  expect(first.said).toContain('level with "The deposit is two months.", its first line on that line\'s baseline');
  const note = (f: Folder, words: string): string => objectWith(f.bytes, `/Contents (${words})`);
  expect([/\/DA \([^)]*\)/u.exec(note(first, "Which?"))?.[0], /\/BS << [^>]*>>/u.exec(note(first, "Which?"))?.[0]]).toEqual(["/DA (/Helv 9 Tf 0 0.2 0.7 rg)", expect.stringContaining("/W 0")]);
  // π and ≤ are in the typeface Symbol, at its own codes.
  expect(objectWith(first.bytes, "(2 \\327 ) Tj")).toMatch(/\/Sym 9 Tf \(p\) Tj.*\/Sym 9 Tf \(\\243\) Tj/u);
  const s = await saved(first, { notes: (t) => t.replace(": Ask.", ": Ask the lockkeeper in May.") });
  const longer = await mark(s, "Ask the lockkeeper in May.");
  expect([longer.box[1], (longer.box[0] ?? 0) + (longer.box[2] ?? 0)]).toEqual([expect.closeTo(ask.box[1] ?? 0, 1), expect.closeTo((ask.box[0] ?? 0) + (ask.box[2] ?? 0), 0)]);
});

test("a printed note that has no room by its words, or a sign no typeface at hand has, is refused with what to write instead, and one with the mark on its words is told in two lines", async () => {
  const full = pdf([{ text: Array.from({ length: 50 }, (_, k) => at(14, 60 + 13 * k, k === 20 ? `Target${"W".repeat(48)}` : "W".repeat(54))) }]);
  const s = await saved(await opened(full), { notes: ['printed on page 1 "TargetWW": Checked.', 'printed highlight in green on page 1 "WWWWWW" #1: Take this out.', "printed on page 1: A 東."] });
  expect([/about \d+ of its 8 characters fit there: write its whole text where the page has room, .* `printed on page 1, \d+% down: \.\.\.`/u, /`highlight in green on page 1 "WWWWWW" #1: Take this out\.`, and .*`printed in green on page 1 after "WWWWWW" #1: Take this out\.`/u, /holds "東", which a printed note's font cannot draw/u].map((why) => why.test(s.said))).toEqual([true, true, true]);
  expect(await marks(s)).toEqual([]);
});
