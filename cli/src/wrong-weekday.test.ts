// A day of the week a save's own words give a date that falls on another, "Friday 5 May 2027" on a Wednesday, is said
// in one line of the receipt, for a Word file, a workbook, a deck and a PDF's note, in each language ao tells a text's
// words by. A day that is right, a date with no year, and the words the file held before are not said.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { addNotes, letterPage } from "./testing/pdf-written.ts";
import { wrongDays } from "@agentic-office/service/ao/found";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const LINE = "A day of the week this save wrote is not its date's: ";

async function made(name: string): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), name);
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  return file;
}

/** A folder file of `file` changed by `edit`, and saved: the receipt's lines. */
async function saved(file: string, path: string, edit: (was: string) => string): Promise<string[]> {
  const at = join(`${file}.ao`, path);
  writeFileSync(at, edit(readFileSync(at, "utf8")));
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit, r.text).toBe(0);
  return r.text.split("\n");
}
const daySaid = (lines: readonly string[]): string[] => lines.filter((l) => l.startsWith(LINE));

describe("a day of the week that is not its date's", () => {
  it("is said once for a Word file's new words, and no more once the file holds them", async () => {
    const file = await made("fair.docx");
    const first = await saved(file, "body.md", (t) =>
      t.replace("\n", " The fair opens on Friday 5 May 2027.\nThe barn closes on **Monday** 10 May 2027, and the ferry stops on Sunday, 16 May 2027.\n"),
    );
    expect(daySaid(first)).toEqual([
      `${LINE}"Friday 5 May 2027" (body.md line 1), but 5 May 2027 is a Wednesday.`,
    ]);
    const next = await saved(file, "body.md", (t) => t.replace("The fair opens", "The goose fair opens"));
    expect(daySaid(next)).toEqual([]);
  });

  it("is said for a cell of a workbook", async () => {
    const file = await made("fair.xlsx");
    const text = await saved(file, "sheets/Sheet1.md", () => "A1: Fair\nA2: Opens Tuesday, May 11, 2027\nA3: Shuts Friday, May 21, 2027\nA4: Clears Monday, May 25, 2027\n");
    expect(daySaid(text)).toEqual([
      `${LINE}"Monday, May 25, 2027" (Sheet1!A4), but May 25, 2027 is a Tuesday.`,
    ]);
  });

  it("is said for a slide of a deck", async () => {
    const file = await made("fair.pptx");
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
    const slide = `# slide · layout "${layout}"\ntitle: Goose fair\ncontent:\n  Friday 5 May 2027\n`;
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), slide);
    const r = await runAo(["save", file], NO_RENDERER);
    expect(daySaid(r.text.split("\n")).join("\n")).toMatch(
      /"Friday 5 May 2027" \(slides\/0\d[^)]*\.md\), but 5 May 2027 is a Wednesday\.$/u,
    );
  });

  it("is said for a note on a PDF, and not for the page's own words", async () => {
    const page = ["BT /F1 10 Tf 72 740 Td (The fair opens on Friday 5 May 2027.) Tj ET"];
    const file = written("Fair.pdf", letterPage(page));
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    addNotes(file, ['on page 1 "The fair opens": It shuts on Friday 5 May 2027, or on Monday 11 May 2027.']);
    const r = await runAo(["save", file], NO_RENDERER);
    expect(daySaid(r.text.split("\n")).join("\n")).toMatch(
      /^A day of the week [^"]*"Monday 11 May 2027" \([^)]+\), but 11 May 2027 is a Tuesday\.$/u,
    );
  });
});

describe("wrongDays", () => {
  it("reads the day at the end of a span that ends on its date", () => {
    for (const text of ["Open Monday to Friday 5 May 2027", "Monday 3 May to Friday, 5 May 2027", "Shut on Monday. Friday, 5 May 2027"]) expect(wrongDays(text), text).toHaveLength(1);
  });

  it.each([
    ["Fri 5 May 2027", "5 May 2027 is a Wednesday"],
    ["Friday the 5th of May 2027", "5th of May 2027 is a Wednesday"],
    ["5 May 2027 (Friday)", "5 May 2027 is a Wednesday"],
    ["fredag den 5. maj 2027", "5. maj 2027 is a Wednesday (onsdag)"],
    ["vendredi 5 mai 2027", "5 mai 2027 is a Wednesday (mercredi)"],
    ["Freitag, den 5. Mai 2027", "5. Mai 2027 is a Wednesday (Mittwoch)"],
    ["viernes 5 de mayo de 2027", "5 de mayo de 2027 is a Wednesday (miércoles)"],
    ["sexta-feira, 5 de maio de 2027", "5 de maio de 2027 is a Wednesday (quarta-feira)"],
    ["venerdì 5 maggio 2027", "5 maggio 2027 is a Wednesday (mercoledì)"],
    ["vrijdag 5 mei 2027", "5 mei 2027 is a Wednesday (woensdag)"],
    ["piątek, 5 maja 2027", "5 maja 2027 is a Wednesday (środa)"],
  ])("reads %s", (text, right) => {
    expect(wrongDays(`Now ${text}, by the gate.`)).toEqual([{ said: text, right }]);
  });

  it.each([
    "Wednesday 5 May 2027",
    "Friday 5 May",
    "Friday 31 April 2027",
    "We sat 5 May 2027 out",
    "mercredi 5 mai 2027",
    "onsdag 5. maj 2027",
    "Monday to Friday, from 5 May 2027",
    "Room Friday 5, May 2027",
    "Open Monday to Friday, 5 May 2027 to 30 September 2027",
    "Open Mon–Fri, 5 May 2027 to 30 September 2027",
    "Geöffnet Montag bis Freitag, 5. Mai 2027 bis 30. September 2027",
  ])("says nothing of %s", (text) => {
    expect(wrongDays(text)).toEqual([]);
  });
});
