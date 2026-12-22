// A total whose amounts stayed behind reads the fields that have their names in the result: the receipt says to check it
// and whose those fields are, the file's own or those of the file they came from.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { besides, removeFolders, textPdf } from "./testing/page-files.ts";

afterEach(removeFolders);

const SUM = `/AA << /C << /S /JavaScript /JS (AFSimple_Calculate\\("SUM", new Array\\("Dunnage", "Ballast"\\)\\);) >> >>`;
const field = (name: string, value: string, y: number, page: number, keys = ""): string =>
  `<< /Type /Annot /Subtype /Widget /FT /Tx /T (${name}) /V (${value}) /DA (/F1 11 Tf 0 g) /Rect [220 ${y} 400 ${y + 22}] /P ${page} 0 R /F 4 ${keys} >>`;
/** The amounts on the first page, their sum on the second. */
const slip = (title: string, dunnage: string, ballast: string, laden: string): Uint8Array =>
  textPdf(
    [
      { lines: [`${title} amounts`], keys: " /Annots [8 0 R 9 0 R]" },
      { lines: [`${title} sum`], keys: " /Annots [10 0 R]" },
    ],
    " /AcroForm << /Fields [8 0 R 9 0 R 10 0 R] /CO [10 0 R] /DR << /Font << /F1 7 0 R >> >> >>",
    [field("Dunnage", dunnage, 600, 3), field("Ballast", ballast, 560, 3), field("Laden", laden, 600, 4, SUM)],
  );

/** What a save says where one of wherry.pdf's two pages, from 0, gives way to skiff.pdf's of that number. */
async function swapped(page: number): Promise<string | undefined> {
  const file = besides({ "wherry.pdf": slip("Wherry", "100", "20", "120"), "skiff.pdf": slip("Skiff", "7", "3", "10") })["wherry.pdf"] ?? "";
  await runAo(["open", file], {});
  const order = join(`${file}.ao`, "page-order.md");
  const lines = readFileSync(order, "utf8").trimEnd().split("\n");
  lines[lines.length - 2 + page] = `page ${page + 1} of "skiff.pdf"`;
  writeFileSync(order, `${lines.join("\n")}\n`);
  return (await runAo(["save", file], {})).text.split("\n").find((l) => l.startsWith("Check its value: "));
}

it("says the amounts are the file's own where the total is brought in", async () => {
  expect(await swapped(1)).toBe(
    'Check its value: the field "Laden" of "skiff.pdf" is computed from "Dunnage" and "Ballast", and the fields of those names in wherry.pdf are its own, not those of "skiff.pdf".',
  );
});

it("names the file the amounts are of where they are brought in", async () => {
  expect(await swapped(0)).toBe(
    'Check its value: the field "Laden" of wherry.pdf is computed from "Dunnage" and "Ballast", and the fields of those names in wherry.pdf are now those of "skiff.pdf".',
  );
});
