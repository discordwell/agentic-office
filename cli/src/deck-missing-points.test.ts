// A deck made in a session that opened a report: before it closes, each part of the report with a heading of its own
// that no slide and no note stands for is named, once. A part a line of the deck speaks of by one of its own figures,
// names or words is not, nor is any in a deck that is no telling of the report.
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bridgeDeck, reworded } from "./testing/bridge-deck.ts";
import { removeCopies, written } from "./testing/files.ts";
import { freeFile } from "./testing/like-deck.ts";

let data = "";
beforeEach(() => {
  data = mkdtempSync(join(tmpdir(), "ao-missing-points-"));
});
afterEach(() => {
  rmSync(data, { recursive: true, force: true });
  removeCopies();
});
const ao = (...args: string[]): Promise<{ exit: number; text: string }> =>
  runAo(args, { PATH: "", CLAUDE_CODE_SESSION_ID: "missing-points", AO_DATA: data });

const PARTS: Readonly<Record<string, string>> = {
  Members: "The choir had 48 singers in spring and has 63 now, most of them new altos who came after the open rehearsal in the library.",
  "The organ": "Two pedals stick and the bellows leak. The builder asks 5,200 euros and can start after the harvest service at the earliest.",
  "The tour": "Nineteen singers want to go to Lisbon over the long weekend in June. A bus and three nights come to 340 euros a head.",
  Money: "We hold 7,900 euros and spend 610 a month on the hall. The fee has stood at 15 euros a month since the hall was painted.",
  "Methods of counting": "Every rehearsal a list went round and each singer signed it; the lists of the summer were lost and are guessed from photographs.",
};

/** The report, saved and open, as the session's first file. */
async function report(): Promise<string> {
  const file = freeFile("Choir report.docx");
  await ao("new", file);
  const body = join(`${file}.ao`, "body.md");
  const said = Object.entries(PARTS).flatMap(([head, text]) => [`# ${head}`, "", text, ""]);
  writeFileSync(body, `${readFileSync(body, "utf8").trimEnd()}\n\n${said.join("\n")}`);
  const saved = await ao("save", file);
  expect(saved, saved.text).toMatchObject({ exit: 0 });
  return file;
}
const slide = (title: string, points: readonly string[], notes = ""): string =>
  ['# slide · layout "Title and Content"', `title: ${title}`, "content:", ...points.map((p) => `  • ${p}`), ...(notes === "" ? [] : [`notes: ${notes}`]), ""].join("\n");

const SINGERS = slide("We are more than ever", ["63 singers, 48 in spring", "Most are new altos"]);
const ORGAN = slide("The organ needs its builder", ["Two pedals stick", "The repair costs 5,200 euros"]);
const MONEY = slide("We can pay for it", ["7,900 euros in hand", "The hall takes 610 a month"]);
const REST = slide("What we decide tonight", ["Whether the builder comes", "Who asks him"]);

/** A new deck of these slides, saved; then what its first close hands over and its second. */
async function closes(slides: readonly string[]): Promise<readonly [string[], number]> {
  const file = freeFile("Choir.pptx");
  await ao("new", file);
  slides.forEach((s, i) => writeFileSync(join(`${file}.ao`, "slides", `0${i + 2}.md`), s));
  const saved = await ao("save", file);
  expect(saved, saved.text).toMatchObject({ exit: 0 });
  const first = (await ao("close", file)).text.split("\n").filter((l) => l.startsWith("- Choir report"));
  return [first, (await ao("close", file)).exit];
}

it("names the part no slide and no note stands for, once, and closes the second time", async () => {
  await report();
  expect(await closes([SINGERS, ORGAN, MONEY, REST])).toEqual([
    ['- Choir report.docx, "The tour": no slide and no note says anything of this part of it. Give it its place, on a slide or in the notes, or leave it out on purpose.'],
    0,
  ]);
});

it("says nothing of a part one line of the notes speaks of", async () => {
  await report();
  const [said] = await closes([SINGERS, ORGAN, MONEY, slide("What we decide tonight", ["Whether the builder comes"], "Nineteen want to go to Lisbon in June; ask who drives.")]);
  expect(said).toEqual([]);
});

it("says nothing where the deck tells less than half of the report, as one about something else in it", async () => {
  await report();
  const [said] = await closes([ORGAN, slide("What the builder does", ["He takes the bellows out"]), slide("Who lets him in", ["The caretaker"])]);
  expect(said).toEqual([]);
});

it("says nothing of a deck the session was given and brought up to date", async () => {
  await report();
  const file = written("Bridge.pptx", bridgeDeck());
  await ao("open", file);
  reworded(file, { "The north pier has sunk by 35 mm": "63 singers crossed it, 48 in spring", "Lay a new deck for £62,000": "5,200 euros for the organ and 610 a month" });
  await ao("save", file);
  expect((await ao("close", file)).text).not.toContain("Choir report");
});
