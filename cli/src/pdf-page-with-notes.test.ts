// Fields, notes and stamps saved together with a change of the pages: the receipt tells each by the page as the file
// has it now, or as taken out, claims no bytes unchanged of a file written whole, and says where printed page numbers
// no longer follow the pages.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { besides, folderLines, pageMd, removeFolders, textPdf } from "./testing/page-files.ts";

afterEach(removeFolders);

const box = (name: string, page: number): string =>
  `<< /Type /Annot /Subtype /Widget /FT /Tx /T (${name}) /TU (${name}) /DA (/Helv 11 Tf 0 g) /Rect [72 600 300 620] /P ${page} 0 R /F 4 >>`;
/** Four pages; a field on page 1 and one on page 2. */
const kestrow = textPdf(
  ["one", "two", "three", "four"].map((n, k) => ({
    lines: [`Kestrow sheet ${n}`],
    ...(k < 2 ? { keys: ` /Annots [${12 + k} 0 R]` } : {}),
  })),
  " /AcroForm << /Fields [12 0 R 13 0 R] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 11 0 R >> >> >>",
  [box("Dovecote", 3), box("Tessaly", 4)],
);

it("tells what it wrote by the pages as they are now", async () => {
  const file = besides({ "kestrow.pdf": kestrow })["kestrow.pdf"] ?? "";
  await runAo(["open", file], {});
  const edit = (name: string, change: (lines: string[]) => string[]): void =>
    writeFileSync(join(`${file}.ao`, name), `${change(folderLines(file, name)).join("\n")}\n`);
  edit("fields.md", (lines) => lines.map((l) => (/Dovecote|Tessaly/u.test(l) ? `${l.trimEnd()} O. Wherry` : l)));
  edit("notes.md", (lines) => [
    ...lines,
    'on page 2 "sheet two": the second',
    'on page 3 "sheet three": the third',
    "stamp on pages 1-4, bottom centre, numbered: Leaf 1",
  ]);
  edit("page-order.md", (lines) => {
    const [one = "", , three = "", four = ""] = lines.filter((l) => l.startsWith("{"));
    return [three, one, four];
  });
  const said = await runAo(["save", file], {});
  expect(said.exit).toBe(0);
  expect([1, 2, 3].map((n) => /Kestrow sheet \w+/u.exec(pageMd(file, n))?.[0])).toEqual([
    "Kestrow sheet three",
    "Kestrow sheet one",
    "Kestrow sheet four",
  ]);
  const lines = said.text.split("\n");
  const line = (words: string): string => lines.find((l) => l.includes(words)) ?? `no line with ${words}`;
  expect(line("Saved kestrow.pdf: ")).toBe(
    "Saved kestrow.pdf: 2 fields and 2 notes and 1 stamp, before the pages were put in the order above; the page numbers below are the file's as it is now.",
  );
  expect(line("Dovecote: ")).toMatch(/^fields\.md line \d+ Dovecote: "" → "O\. Wherry"/u);
  expect(line("Tessaly")).toMatch(/^fields\.md Tessaly, on its old page 2, taken out in this save: "" → "O\. Wherry"/u);
  expect([line('"sheet two"'), line('"sheet three"')]).toEqual([
    expect.stringContaining('added on its old page 2, taken out in this save, on "sheet two"'),
    expect.stringMatching(/^notes\.md line \d+: .* added on page 1, on "sheet three"/u),
  ]);
  expect(line("a stamp printed")).toContain("of pages 1-3 and its old page 2, taken out in this save");
  expect(line("not in their order")).toContain('page 1 reads "Leaf 3", page 2 reads "Leaf 1", page 3 reads "Leaf 4"');
  expect(said.text).not.toMatch(/which are unchanged|Proven unchanged|nothing more needs checking/u);
  expect(readFileSync(file).toString("latin1")).not.toContain("the second");
});
