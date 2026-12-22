// What ao check finds against the file as a session first opened it is said once before the work is called done, by a
// close and before a turn ends, so nobody has to know the command: what ao's own saves made of it, and what no save looks
// for. Work that left nothing wrong closes at once, and so does a file that something else than ao wrote last.
import { copyFileSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { edit } from "./testing/deck-folder.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

const dirs: string[] = [];
afterEach(() => {
  removeCopies();
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
});
/** ao in a session of its own, whose documents it lists in a folder of the test's. */
function inSession(): (...args: string[]) => Promise<{ exit: number; text: string }> {
  const data = mkdtempSync(join(tmpdir(), "ao-checked-"));
  dirs.push(data);
  return (...args) => runAo(args, { PATH: "", CLAUDE_CODE_SESSION_ID: "checked-test", AO_DATA: data });
}

const cells = (...texts: string[]): string =>
  `<w:tr>${texts.map((t) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(t)}</w:tc>`).join("")}</w:tr>`;
const RENTS = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${cells("Plot", "Rent")}${cells("North", "240")}</w:tbl>`;
const FIRST = para("The orchard is let by the season to one grower.");
const LAST = para("The gate is locked at dusk.");
const lettings = (): string => wordFile("Lettings.docx", FIRST + RENTS + LAST, para("Plots to let"));

/** Sheet "Hives": a hive's jars, their price and the product. */
function hives(): XSheet {
  const s = new XSheet("Hives");
  s.cols.push({ min: 1, max: 4, width: 14 });
  s.line(1, 1, [{ v: "Hive" }, { v: "Jars" }, { v: "Price" }, { v: "Takings" }]);
  s.line(2, 1, [{ v: "Alder" }, { v: 10 }, { v: 4 }, { f: "B2*C2", v: 40 }]);
  return s;
}

/** The takings typed as a number in the book's folder. */
function typedOver(book: string): void {
  const sheet = join(`${book}.ao`, "sheets/Hives.md");
  writeFileSync(sheet, readFileSync(sheet, "utf8").replace(/^D2: =B2\*C2.*$/mu, "D2: 44"));
}
const TYPED_OVER =
  '- sheet "Hives", D2: a typed number stands where the formula `=B2*C2` was: it stays as it is when the figures behind it change. Have a formula reckon it, or say in your reply why it is a number now.';

const MAYBE_OTHERS = "Some of this may be somebody else's change: leave that as it is.";
const GONE = '- the text: the table "Plot Rent North 240" after "The orchard is let by the season to one grower." is gone.';

describe("work on a file that something else than ao wrote", () => {
  it("is let go and closed at once whatever that took out, as it may be a person's change, which ao check names where it is asked", async () => {
    const ao = inSession();
    const file = lettings();
    await ao("open", file);
    copyFileSync(wordFile("Lettings.docx", FIRST + LAST, para("Plots to let")), file);
    expect(await ao("check", file)).toEqual({
      exit: 1,
      text: `Lettings.docx against the file as ao open found it, the worst first:\n${GONE}\n${MAYBE_OTHERS}`,
    });
    expect((await ao("pending", "--session", "checked-test")).exit).toBe(0);
    expect((await ao("close", file)).exit).toBe(0);
  });

  it("closes at once where nothing is wrong with what was written", async () => {
    const ao = inSession();
    const file = lettings();
    await ao("open", file);
    copyFileSync(wordFile("Lettings.docx", `${FIRST}${para("Dogs stay on the lead.")}${RENTS}${LAST}`, para("Plots to let")), file);
    expect((await ao("close", file)).exit).toBe(0);
  });
});

describe("work on a file that only ao wrote", () => {
  it("is not closed the first time where a line took what a person would miss, or wrote over a formula", async () => {
    const ao = inSession();
    const deck = written("Quay.pptx", smallDeck("Quay", [{ layout: "Title Only", pieces: [titleOf("Lorries"), boxOf("Count", 2, "Counted at the gate")], notes: ["Thank the harbour office."] }]));
    await ao("open", deck);
    edit(deck, 1, /Thank the harbour office/u, () => "");
    const book = bookFile("Honey.xlsx", [hives()]);
    await ao("open", book);
    typedOver(book);
    const lines: string[] = [];
    for (const file of [deck, book]) {
      expect((await ao("save", file)).exit).toBe(0);
      const held = await ao("close", file);
      expect(held.exit).toBe(1);
      lines.push(...held.text.split("\n").filter((l) => l.startsWith("- ")));
      expect((await ao("close", file)).exit).toBe(0);
    }
    expect(lines).toEqual([
      '- slide 1 "Lorries": the speaker notes "Thank the harbour office." are gone.',
      TYPED_OVER,
    ]);
  });

  it("is held with where the file as it was stands, until it is closed", async () => {
    const ao = inSession();
    const deck = written("Quay.pptx", smallDeck("Quay", [{ layout: "Title Only", pieces: [titleOf("Lorries"), boxOf("Count", 2, "Counted at the gate")], notes: ["Thank the harbour office."] }]));
    const was = readFileSync(deck);
    await ao("open", deck);
    edit(deck, 1, /Thank the harbour office/u, () => "");
    await ao("save", deck);
    const held = await ao("close", deck);
    const old = join(`${deck}.ao`, ".state/as-it-was/Quay.pptx");
    expect(held.text.split("\n")).toEqual([
      "Not closed yet: Quay.pptx against the file as this work first opened it:",
      '- slide 1 "Lorries": the speaker notes "Thank the harbour office." are gone.',
      `The file as it was is ${old} until ao closes it.`,
      'Mend it and save, or run ao close "Quay.pptx" again, which closes it as it is, and say in your reply why it stays.',
    ]);
    expect(readFileSync(old).equals(was)).toBe(true);
    expect((await ao("close", deck)).exit).toBe(0);
  });

  it("says nothing of it while the folder holds edits no save took, and says it after their save", async () => {
    const ao = inSession();
    const file = bookFile("Honey.xlsx", [hives()]);
    await ao("open", file);
    typedOver(file);
    const { text } = await ao("pending", "--session", "checked-test");
    expect(text).toContain("holds edits no save took");
    expect(text).not.toContain("against the file");
    await ao("save", file);
    expect((await ao("close", file)).text).toContain(TYPED_OVER);
  });

  it("closes at once where the saves left nothing wrong", async () => {
    const ao = inSession();
    const file = lettings();
    await ao("open", file);
    editBody(file, (lines) => lines.map((l) => l.replace("at dusk", "at nine")));
    expect((await ao("save", file)).exit).toBe(0);
    expect((await ao("close", file)).exit).toBe(0);
  });
});
