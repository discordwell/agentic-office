// A file that somebody else saved while its folder was open: what they took out is theirs, and a close or a turn's end
// holds this work against the file as they left it, so nobody is told of their change as a loss.
import { copyFileSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { edit } from "./testing/deck-folder.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { addNotes, letterPage } from "./testing/pdf-written.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

const dirs: string[] = [];
afterEach(() => {
  removeCopies();
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
});
type Ao = (...args: string[]) => Promise<{ exit: number; text: string }>;
/** ao in the session `id`, whose documents it lists in a folder of the test's. */
function inSession(id = "others-test"): Ao {
  const data = mkdtempSync(join(tmpdir(), "ao-others-"));
  dirs.push(data);
  return (...args) => runAo(args, { PATH: "", CLAUDE_CODE_SESSION_ID: id, AO_DATA: data });
}

/** `file` opened, saved by somebody else as `theirs` stands, opened again, edited and saved. */
async function worked(ao: Ao, file: string, theirs: string, change: () => void): Promise<void> {
  await ao("open", file);
  copyFileSync(theirs, file);
  await ao("open", file);
  change();
  expect((await ao("save", file)).exit).toBe(0);
}

const cells = (...texts: string[]): string =>
  `<w:tr>${texts.map((t) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(t)}</w:tc>`).join("")}</w:tr>`;
const FEES = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${cells("Slip", "Fee")}${cells("East", "310")}</w:tbl>`;
const [FIRST, LAST] = [para("The slips are let from April."), para("The crane is booked by noon.")];
const slips = (fees: string): string => wordFile("Slips.docx", FIRST + fees + LAST, para("Slips to let"));

/** Sheet "Slips", whose fee is a product, and, where `rates` says so, sheet "Rates". */
function fees(rates: boolean): string {
  const s = new XSheet("Slips");
  s.cols.push({ min: 1, max: 4, width: 14 });
  s.line(1, 1, [{ v: "Slip" }, { v: "Boards" }, { v: "Rate" }, { v: "Fee" }]);
  s.line(2, 1, [{ v: "East" }, { v: 8 }, { v: 12 }, { f: "B2*C2", v: 96 }]);
  const r = new XSheet("Rates");
  r.line(1, 1, [{ v: "Summer" }, { v: 12 }]);
  return bookFile("Fees.xlsx", rates ? [s, r] : [s]);
}
/** Cell D2 or A2 of the book's folder typed anew. */
function typed(book: string, was: RegExp, now: string): void {
  const sheet = join(`${book}.ao`, "sheets/Slips.md");
  const text = readFileSync(sheet, "utf8");
  expect(text).toMatch(was);
  writeFileSync(sheet, text.replace(was, now));
}

const crane = (notes: readonly string[]): string =>
  written("Crane.pptx", smallDeck("Crane", [{ layout: "Title Only", pieces: [titleOf("The crane"), boxOf("Count", 2, "Booked by noon")], ...(notes.length === 0 ? {} : { notes: [...notes] }) }]));

const LETTER = letterPage(["BT /F1 11 Tf 72 700 Td (The crane is booked by noon.) Tj ET", "BT /F1 11 Tf 72 682 Td (The slips are let from April.) Tj ET"]);

describe("a file that somebody else saved without a part of it while the work went on", () => {
  it("is closed at once as a Word file, where the work itself lost nothing", async () => {
    const [ao, file] = [inSession(), slips(FEES)];
    await worked(ao, file, slips(""), () => editBody(file, (lines) => lines.map((l) => l.replace("by noon", "by ten"))));
    expect((await ao("pending", "--session", "others-test")).exit).toBe(0);
    expect((await ao("close", file)).exit).toBe(0);
  });

  it("is closed at once as a workbook", async () => {
    const [ao, file] = [inSession(), fees(true)];
    await worked(ao, file, fees(false), () => typed(file, /\bEast\b/u, "West"));
    expect((await ao("close", file)).exit).toBe(0);
  });

  it("is closed at once as a deck", async () => {
    const [ao, file] = [inSession(), crane(["Thank the night shift."])];
    await worked(ao, file, crane([]), () => edit(file, 1, /Booked by noon/u, (l) => l.replace("noon", "ten")));
    expect((await ao("close", file)).exit).toBe(0);
  });

  it("is closed at once as a PDF", async () => {
    const [ao, file, bare] = [inSession(), written("Crane.pdf", LETTER), written("Crane.pdf", LETTER)];
    await ao("open", file);
    addNotes(file, ['on page 1 "from April": Ask whether March will do.', 'on page 1 "The slips": All nine of them?']);
    await ao("save", file, "--close");
    await ao("close", file);
    await worked(ao, file, bare, () => addNotes(file, ['on page 1 "by noon": Is this still so?']));
    expect((await ao("close", file)).exit).toBe(0);
  });

  it("is held for what the work lost of it, against the file as they left it", async () => {
    const [ao, file] = [inSession(), fees(true)];
    await worked(ao, file, fees(false), () => typed(file, /^D2: =B2\*C2.*$/mu, "D2: 100"));
    const held = await ao("close", file);
    expect(held.exit).toBe(1);
    expect(held.text.split("\n").slice(0, 2)).toEqual([
      "Not closed yet: Fees.xlsx against the file as somebody else last saved it:",
      expect.stringMatching(/^- sheet "Slips", D2: a typed number stands where the formula `=B2\*C2` was/u),
    ]);
    expect(held.text).not.toContain("Rates");
    expect((await ao("check", file)).text).toMatch(/^Fees\.xlsx against the file as somebody else last saved it, the worst first:\n- sheet "Slips", D2: [^\n]*$/u);
  });

  it("is another session's too, whose ao saved it: each is held for what its own saves did", async () => {
    const [mine, theirs, file] = [inSession("mine"), inSession("theirs"), fees(false)];
    await mine("open", file);
    typed(file, /^D2: =B2\*C2.*$/mu, "D2: 100");
    await theirs("save", file);
    const held = await theirs("pending", "--session", "theirs");
    expect(held.text).toContain("a typed number stands where the formula");
    expect(held.text).not.toContain("somebody else");
    typed(file, /\bEast\b/u, "West");
    expect((await mine("save", file)).exit).toBe(0);
    expect((await mine("check", file)).text).toBe("Fees.xlsx against the file as somebody else last saved it: nothing to mend found in what changed; older faults are not named.");
    expect((await mine("close", file)).exit).toBe(0);
  });
});
