// No close removes a file it does not know as scratch. Of a work/ folder an agent left inside a file's folder, the
// scripts go with the folder, and any other file goes first to the folder for scratch files, as the open named it: by ao
// save --close, ao close and ao close --discard, in each format. Where a file there would be replaced, the close stops,
// says why, and removes nothing.
import { existsSync, mkdirSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { copied, removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { removeScratch, scratchNamed } from "./testing/scratch.ts";
import { TASKS } from "./testing/tasks.ts";
import { wordFile } from "./testing/word.ts";

afterEach(() => {
  removeScratch();
  removeCopies();
});

const NO_RENDERER = { PATH: "" };
const SCRIPT = "print('scratch')\n";
const TABLE = "shade,3\n";

/** A form of one text field, "Full name", as a form tool writes one. */
const nameForm = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 5 0 R >> >> >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R] >>",
    stream("", "BT /F1 10 Tf 40 704 Td (Full name) Tj ET"),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    "<< /FT /Tx /T (name) /TU (Full name) /DA (/Helv 10 Tf 0 g) /Subtype /Widget /P 3 0 R /F 4 /Rect [200 700 400 718] >>",
  ]);

const FORMATS: readonly (readonly [string, () => string])[] = [
  ["a Word file", () => wordFile("Memo.docx", "<w:p><w:r><w:t>Alpha.</w:t></w:r></w:p>")],
  ["a workbook", () => copied(join(TASKS, "q-budget-new-department/authored.xlsx"), "Budget.xlsx")],
  ["a deck", () => copied(join(TASKS, "q-deck-add-from-data/authored.pptx"), "Deck.pptx")],
  ["a PDF", () => written("Form.pdf", nameForm())],
];
const CLOSES: readonly (readonly [string, (file: string) => string[]])[] = [
  ["ao save --close", (file) => ["save", file, "--close"]],
  ["ao close", (file) => ["close", file]],
  ["ao close --discard", (file) => ["close", file, "--discard"]],
];

/** The file opened, with a script and a table left in work/ inside its folder; the scratch folder the open named. */
async function withScratch(make: () => string): Promise<{ file: string; place: string }> {
  const file = make();
  const open = await runAo(["open", file], NO_RENDERER);
  expect(open.exit).toBe(0);
  mkdirSync(join(`${file}.ao`, "work"), { recursive: true });
  writeFileSync(join(`${file}.ao`, "work", "check.py"), SCRIPT);
  writeFileSync(join(`${file}.ao`, "work", "rates.csv"), TABLE);
  return { file, place: scratchNamed(open.text) };
}

describe("a close of a folder that holds work/", () => {
  for (const [kind, make] of FORMATS)
    for (const [how, args] of CLOSES)
      it(`by ${how} of ${kind} moves out what it does not know as scratch and removes the rest`, async () => {
        const { file, place } = await withScratch(make);
        const closed = await runAo(args(file), NO_RENDERER);
        expect({ exit: closed.exit, folder: existsSync(`${file}.ao`) }).toEqual({
          exit: 0,
          folder: false,
        });
        const kept = join(place, "rates.csv");
        expect(existsSync(kept) ? readFileSync(kept, "utf8") : null).toBe(TABLE);
        expect(readdirSync(place)).toEqual(["rates.csv"]);
        expect(existsSync(join(dirname(file), "work"))).toBe(false);
        expect(closed.text).toContain(`rates.csv in ${place}/`);
      });

  it("stops, and removes nothing, where a scratch file of the same name is already there", async () => {
    const [, make] = FORMATS[0] ?? ["", () => ""];
    const { file, place } = await withScratch(make);
    writeFileSync(join(place, "rates.csv"), "older\n");
    const closed = await runAo(["close", file], NO_RENDERER);
    expect(closed.exit).toBe(1);
    expect(readFileSync(join(`${file}.ao`, "work", "rates.csv"), "utf8")).toBe(TABLE);
    expect(readFileSync(join(`${file}.ao`, "work", "check.py"), "utf8")).toBe(SCRIPT);
    expect(readFileSync(join(place, "rates.csv"), "utf8")).toBe("older\n");
    expect(closed.text).toContain(join(place, "rates.csv"));
  });
});
