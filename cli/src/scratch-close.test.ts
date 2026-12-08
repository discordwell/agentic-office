// No close removes a scratch file. A work/ folder an agent left inside a file's folder goes beside it, where scripts
// and scratch files go as the guide says, before the folder is removed: by ao save --close, ao close and ao close
// --discard, in each format. Where a file there would be replaced, the close stops, says why, and removes nothing.
import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { copied, removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { TASKS } from "./testing/tasks.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const SCRIPT = "print('scratch')\n";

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

/** The file opened, with a script left in work/ inside its folder. */
async function withScratch(make: () => string): Promise<string> {
  const file = make();
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  mkdirSync(join(`${file}.ao`, "work"), { recursive: true });
  writeFileSync(join(`${file}.ao`, "work", "check.py"), SCRIPT);
  return file;
}

describe("a close of a folder that holds work/", () => {
  for (const [kind, make] of FORMATS)
    for (const [how, args] of CLOSES)
      it(`by ${how} of ${kind} moves the scratch files beside the folder and removes the rest`, async () => {
        const file = await withScratch(make);
        const closed = await runAo(args(file), NO_RENDERER);
        expect({ exit: closed.exit, folder: existsSync(`${file}.ao`) }).toEqual({
          exit: 0,
          folder: false,
        });
        const beside = join(dirname(file), "work", "check.py");
        expect(existsSync(beside) ? readFileSync(beside, "utf8") : null).toBe(SCRIPT);
        expect(closed.text).toContain(`${join(dirname(file), "work")}/`);
      });

  it("stops, and removes nothing, where a scratch file of the same name is already beside it", async () => {
    const [, make] = FORMATS[0] ?? ["", () => ""];
    const file = await withScratch(make);
    mkdirSync(join(dirname(file), "work"), { recursive: true });
    writeFileSync(join(dirname(file), "work", "check.py"), "print('older')\n");
    const closed = await runAo(["close", file], NO_RENDERER);
    expect(closed.exit).toBe(1);
    expect(readFileSync(join(`${file}.ao`, "work", "check.py"), "utf8")).toBe(SCRIPT);
    expect(readFileSync(join(dirname(file), "work", "check.py"), "utf8")).toBe("print('older')\n");
    expect(closed.text).toContain(join(dirname(file), "work", "check.py"));
  });
});
