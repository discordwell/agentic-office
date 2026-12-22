// The paper of a sheet a save fills from nothing: the one the book's other sheets name; in a new book, the one of the
// country its text tells of, by its language, the sign of its amounts or how its English is spelled, A4 but in the
// countries that print on US Letter; and none where nothing tells it, which Excel prints on each printer's own. The
// receipt says which and what told it, once.
import { appendFileSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, packageParts, partXml } from "@agentic-office/service/core/opc";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const [LETTER, A4] = ['paperSize="1"', 'paperSize="9"'];

/** The paper each sheet of the saved file names, in the order of its parts: `paperSize="9"`, or "" for none. */
function papers(file: string): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  return packageParts(opened.doc).flatMap((p) => {
    if (!p.name.startsWith("/xl/worksheets/sheet")) return [];
    const xml = partXml(opened.doc, p.name);
    return [/<pageSetup[^>]*?(paperSize="\d+")/u.exec(xml?.ok === true ? xml.xml.text : "")?.[1] ?? ""];
  });
}
async function blank(): Promise<string> {
  const file = written("Allotment.xlsx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  return file;
}
const sheet = (file: string, name: string, lines: readonly string[]): void =>
  writeFileSync(join(`${file}.ao`, "sheets", `${name}.md`), `${lines.join("\n")}\n`);
async function saved(file: string): Promise<string> {
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit, r.text).toBe(0);
  return r.text;
}
const cells = (...texts: readonly string[]): string[] => texts.map((t, k) => `A${k + 1}: ${t}`);

describe("a new workbook's sheet", () => {
  it.each([
    ["amounts in pounds", ["Item", "Seeds", "£12.50"], "its amounts are in £"],
    ["amounts in euros", ["Item", "Seeds", "€12.50"], "its amounts are in €"],
    ["British spelling", ["Shed, its colour", "Fence in metres"], "its words are spelled the British way"],
    ["German words", ["Der Schuppen ist für die Mitglieder offen und der Schlüssel liegt in dem Kasten"], "its words are German"],
    ["another script", ["Сарай открыт", "Забор и калитка"], "its words are in another script than Latin"],
  ])("prints on A4 where it holds %s, and says so", async (_, texts, why) => {
    const file = await blank();
    sheet(file, "Sheet1", cells(...texts));
    const text = await saved(file);
    expect(papers(file)).toEqual([A4]);
    expect(text).toContain("set it up as for every new sheet, A4 · one page wide");
    expect(text).toContain(`The paper is A4, as ${why}: \` · Letter\` in its place on a sheet's line in book.md sets Letter`);
  });

  it("prints on Letter where its English is spelled the American way", async () => {
    const file = await blank();
    sheet(file, "Sheet1", cells("Shed, its color", "Fence in feet", "$12.50"));
    expect(await saved(file)).toContain("The paper is Letter, as its words are spelled the American way");
    expect(papers(file)).toEqual([LETTER]);
  });

  it.each([
    ["nothing tells the country", ["Item", "Seeds", "12"]],
    ["dollars stand beside British spelling, as in Canada and Australia", ["Shed, its colour", "$12.50"]],
  ])("names no paper where %s, and says what sets one", async (_, texts) => {
    const file = await blank();
    sheet(file, "Sheet1", cells(...texts));
    expect(await saved(file)).toContain("no paper is named: Excel prints on each printer's own");
    expect(papers(file)).toEqual([""]);
  });

  it("keeps the paper its line names, which the sheets made beside it take", async () => {
    const file = await blank();
    const book = join(`${file}.ao`, "book.md");
    writeFileSync(book, readFileSync(book, "utf8").replace("1. Sheet1", "1. Sheet1 · Legal"));
    appendFileSync(book, "Sheds · one page wide · landscape\nPlots\n");
    for (const name of ["Sheet1", "Sheds", "Plots"]) sheet(file, name, cells(name, "£12.50"));
    expect(await saved(file)).not.toContain("The paper is");
    expect(papers(file)).toEqual(['paperSize="5"', 'paperSize="5"', 'paperSize="5"']);
  });

  it.each([
    ["a paper", " · A4", "set it up as for every new sheet, A4 · one page wide · landscape", null],
    ["a footer", ' · footer "Page &P"', "set it up as for every new sheet, A4 · one page wide · landscape", "The paper is A4"],
  ])("is still set up as every new sheet where its line names %s alone", async (_, words, set, told) => {
    const file = await blank();
    const book = join(`${file}.ao`, "book.md");
    writeFileSync(book, readFileSync(book, "utf8").replace("1. Sheet1", `1. Sheet1${words}`));
    sheet(file, "Sheet1", [..."ABCDEFGHIJKL"].flatMap((c) => [`${c}1: Oar ${c}`, `${c}2: £4.00`]));
    const text = await saved(file);
    expect(text).toContain(set);
    if (told === null) expect(text).not.toContain("The paper is");
    else expect(text).toContain(told);
    expect(papers(file)).toEqual([A4]);
    expect(readFileSync(book, "utf8")).toContain("one page wide");
  });

  it("takes a paper, said with what told it, where its line gives a set-up that names none", async () => {
    const file = await blank();
    const book = join(`${file}.ao`, "book.md");
    writeFileSync(book, readFileSync(book, "utf8").replace("1. Sheet1", "1. Sheet1 · one page wide · landscape"));
    sheet(file, "Sheet1", cells("Item", "£12.50"));
    expect(await saved(file)).toContain("The paper is A4, as its amounts are in £");
    expect(papers(file)).toEqual([A4]);
  });

  it("says the paper once for all the sheets a save makes", async () => {
    const file = await blank();
    appendFileSync(join(`${file}.ao`, "book.md"), "Sheds\nPlots · one page wide · landscape\n");
    for (const name of ["Sheet1", "Sheds", "Plots"]) sheet(file, name, cells(name, "£12.50"));
    const text = await saved(file);
    expect(papers(file)).toEqual([A4, A4, A4]);
    expect(text.split("The paper is A4").length).toBe(2);
  });
});

describe("a sheet added to a book that prints", () => {
  it("names the paper the others name, or none where they name none", async () => {
    const [named, bare] = [await blank(), await blank()];
    sheet(named, "Sheet1", cells("Item", "£12.50"));
    sheet(bare, "Sheet1", cells("Item", "12"));
    for (const file of [named, bare]) {
      await saved(file);
      appendFileSync(join(`${file}.ao`, "book.md"), "Sheds\n");
      sheet(file, "Sheds", cells("Shed, its colour", "$3.00", "€4.00"));
      expect(await saved(file)).not.toContain("The paper is");
    }
    expect(papers(named)).toEqual([A4, A4]);
    expect(papers(bare)).toEqual(["", ""]);
  });
});
