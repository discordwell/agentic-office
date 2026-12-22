// A PDF's save of hundreds of lines goes in one, whatever their number, and its receipt is read at once: the first few
// lines in full with a count of those like them, and each line that was not written.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it, vi } from "vitest";
import type * as Fold from "../../engine/contracts/src/fold/fold.ts";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { addNotes, letterPage } from "./testing/pdf-written.ts";

const folds = { n: 0 };

vi.mock("../../engine/contracts/src/fold/fold.ts", async (original) => {
  const real = await original<typeof Fold>();
  return {
    ...real,
    foldLookalikes: (...args: Parameters<typeof real.foldLookalikes>) => {
      folds.n++;
      return real.foldLookalikes(...args);
    },
  };
});

afterEach(removeCopies);

const range = (n: number): number[] => Array.from({ length: n }, (_, k) => k);

/** A form of `count` one-line fields, thirty a page, each after its printed name. */
function form(count: number): string {
  const pages = Math.ceil(count / 30);
  const [page, field] = [(p: number): number => 5 + 2 * p, (f: number): number => 5 + 2 * pages + f];
  const on = (p: number): number[] => range(count).filter((f) => Math.floor(f / 30) === p);
  const y = (f: number): number => 740 - 23 * (f % 30);
  return written(
    "berth book.pdf",
    pdfBytes([
      "<< /Type /Catalog /Pages 2 0 R /AcroForm 4 0 R >>",
      `<< /Type /Pages /Kids [${range(pages).map((p) => `${page(p)} 0 R`).join(" ")}] /Count ${pages} >>`,
      "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
      `<< /Fields [${range(count).map((f) => `${field(f)} 0 R`).join(" ")}] /DR << /Font << /F1 3 0 R >> >> /DA (/F1 10 Tf 0 g) >>`,
      ...range(pages).flatMap((p) => [
        `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents ${page(p) + 1} 0 R /Resources << /Font << /F1 3 0 R >> >> /Annots [${on(p).map((f) => `${field(f)} 0 R`).join(" ")}] >>`,
        stream("", on(p).map((f) => `BT /F1 10 Tf 72 ${y(f) + 4} Td (Berth ${f + 1}:) Tj ET`).join("\n")),
      ]),
      ...range(count).map(
        (f) =>
          `<< /Type /Annot /Subtype /Widget /FT /Tx /T (berth${f + 1}) /V () /DA (/F1 10 Tf 0 g) /F 4 /P ${page(Math.floor(f / 30))} 0 R /Rect [150 ${y(f)} 400 ${y(f) + 16}] >>`,
      ),
    ]),
  );
}

it("fills more than five hundred fields in one save", { timeout: 300_000 }, async () => {
  const file = form(540);
  expect((await ao("open", file)).exit).toBe(0);
  const fields = join(`${file}.ao`, "fields.md");
  writeFileSync(fields, readFileSync(fields, "utf8").replace(/^(\{\w+\} Berth (\d+):).*$/gmu, "$1 The lugger Tern $2"));
  const saved = await ao("save", file);
  expect(saved.text).toMatch(/^Saved berth book\.pdf: 540 fields, /mu);
  expect(saved.exit).toBe(0);
  expect(readFileSync(fields, "utf8")).toMatch(/^\{\w+\} Berth 540: The lugger Tern 540$/mu);
});

/** Two pages of twenty lines, each line apart from the next. */
const berths = (): string =>
  written(
    "berths.pdf",
    pdfBytes([
      "<< /Type /Catalog /Pages 2 0 R >>",
      "<< /Type /Pages /Kids [4 0 R 6 0 R] /Count 2 >>",
      "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
      ...[0, 1].flatMap((p) => [
        `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents ${5 + 2 * p} 0 R /Resources << /Font << /F1 3 0 R >> >> >>`,
        stream("", range(20).map((k) => `BT /F1 11 Tf 72 ${710 - 32 * k} Td (Berth ${20 * p + k + 1} is let to nobody) Tj ET`).join("\n")),
      ]),
    ]),
  );

it("counts the printed lines changed alike, and shows the first few", { timeout: 300_000 }, async () => {
  const file = berths();
  expect((await ao("open", file)).exit).toBe(0);
  for (const name of ["01.md", "02.md"]) {
    const page = join(`${file}.ao`, "pages", name);
    writeFileSync(page, readFileSync(page, "utf8").replaceAll(" is let to nobody", " is let to Maribel"));
  }
  const { text, exit } = await ao("save", file);
  expect(exit).toBe(0);
  expect(text.match(/^ {2}pages\/01\.md line \d+: "nobody" is "Maribel" now: /gmu)).toHaveLength(12);
  expect(text).toMatch(/^ {2}pages\/: 28 more lines changed like these, on pages 1-2, each as pages\/ now shows it$/mu);
});

it("counts the new lines printed alike, and shows the first few", { timeout: 300_000 }, async () => {
  const file = berths();
  expect((await ao("open", file)).exit).toBe(0);
  for (const name of ["01.md", "02.md"]) {
    const page = join(`${file}.ao`, "pages", name);
    const fresh = range(17).map((k) => `\n{${10 + 4 * k}% down, 60% across} Paid for ${k + 1} nights\n`);
    writeFileSync(page, `${readFileSync(page, "utf8").trimEnd()}\n${fresh.join("")}`);
  }
  const { text, exit } = await ao("save", file);
  expect(exit).toBe(0);
  expect(text.match(/^ {2}pages\/01\.md line \d+: "Paid for \d+ nights" is printed /gmu)).toHaveLength(12);
  expect(text).toMatch(/^ {2}pages\/: 22 more lines put in like these, on pages 1-2, each as pages\/ now shows it$/mu);
});

it("counts the many words changed in one line", { timeout: 300_000 }, async () => {
  const rows = range(20).map((k) => `0 g BT /F1 10 Tf 72 ${740 - 12 * k} Td (Berth ${k + 1} is let to nobody) Tj ET`);
  const file = written("one paragraph.pdf", letterPage(rows));
  expect((await ao("open", file)).exit).toBe(0);
  const page = join(`${file}.ao`, "pages", "01.md");
  writeFileSync(page, readFileSync(page, "utf8").replaceAll(" is let to nobody", " is let to Maribel"));
  const { text } = await ao("save", file);
  expect(text.match(/"nobody" is "Maribel" now/gu)).toHaveLength(6);
  expect(text).toContain(`, and 14 more changes in it: "`);
});

it("names in one line the many lines that one reason holds back", { timeout: 300_000 }, async () => {
  const file = berths();
  expect((await ao("open", file)).exit).toBe(0);
  addNotes(file, [...range(39).map((k) => `stamp on page 1, bottom right: Seen ${k + 1}.`), "stamp on page 1, bottom left: Seen 🙂"]);
  const { text, exit } = await ao("save", file);
  expect(exit).toBe(1);
  expect(text.match(/a save prints its stamps together or not at all/gu)).toHaveLength(1);
  for (const k of range(39)) expect(text).toContain(`Seen ${k + 1}.`);
});

it("reads the page's lines once for all the notes of a save, whichever of them quote words it lacks", { timeout: 300_000 }, async () => {
  const folded = async (count: number): Promise<number> => {
    const file = berths();
    expect((await ao("open", file)).exit).toBe(0);
    addNotes(file, range(count).map((k) => `on page 1 "Berth ${k % 2 === 0 ? k + 1 : k + 71} is let": Since when, ${k + 1}?`));
    const before = folds.n;
    const { text } = await ao("save", file);
    expect(text).toMatch(new RegExp(`^Saved berths\\.pdf: ${count / 2} notes, `, "mu"));
    return folds.n - before;
  };
  const [few, many] = [await folded(4), await folded(16)];
  expect(many).toBeLessThan(6 * few);
});
