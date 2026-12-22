// Forms joined that share field names: a total of the second form adds the second form's own fields, its script naming
// them by their new names, and ao's next save computes it from them; a script ao cannot be sure of is named with its
// field, and a total whose own fields did not come is never computed from the other form's.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { besides, folderLines, removeFolders, textPdf } from "./testing/page-files.ts";

afterEach(removeFolders);

const script = (js: string): string => `<< /S /JavaScript /JS (${js.replace(/[\\()]/gu, "\\$&")}) >>`;
const field = (name: string, value: string, y: number, page: number, keys = ""): string =>
  `<< /Type /Annot /Subtype /Widget /FT /Tx /T (${name}) /V (${value}) /DA (/F1 11 Tf 0 g) /Rect [220 ${y} 400 ${y + 22}] /P ${page} 0 R /F 4 ${keys} >>`;
const sum = `/AA << /C ${script('AFSimple_Calculate("SUM", new Array("Dunnage", "Ballast"));')} >>`;

/** A slip of two amounts, their sum, and the larger of them by a script of its own (objects 6 to 9). */
const slip = (title: string, dunnage: string, ballast: string, laden: string, heavier: string): Uint8Array =>
  textPdf(
    [{ lines: [title], keys: " /Annots [6 0 R 7 0 R 8 0 R 9 0 R]" }],
    " /AcroForm << /Fields [6 0 R 7 0 R 8 0 R 9 0 R] /CO [8 0 R 9 0 R] /DR << /Font << /F1 5 0 R >> >> >>",
    [
      field("Dunnage", dunnage, 600, 3),
      field("Ballast", ballast, 560, 3),
      field("Laden", laden, 520, 3, sum),
      field("Heavier", "", 480, 3, `/AA << /C ${script(heavier)} >>`),
    ],
  );
const LOOKED_UP = 'event.value = Math.max(this.getField("Dunnage").value, this.getField("Ballast").value);';
const LOOPED = 'var n = ["Dunnage", "Ballast"]; event.value = Math.max(this.getField(n[0]).value, this.getField(n[1]).value);';

/** Each field's value in fields.md, in the file's order. */
const values = (file: string): string[] =>
  folderLines(file, "fields.md")
    .filter((l) => l.startsWith("{"))
    .map((l) => l.replace(/^.*: ?/u, ""));

/** fields.md with the value of its field number `at` (from 0) set, saved. */
async function filled(file: string, at: number, value: string): Promise<string> {
  const path = join(`${file}.ao`, "fields.md");
  const lines = readFileSync(path, "utf8").split("\n");
  const line = lines.flatMap((l, i) => (l.startsWith("{") ? [i] : []))[at] ?? 0;
  lines[line] = (lines[line] ?? "").replace(/: [^:]*$/u, `: ${value}`);
  writeFileSync(path, lines.join("\n"));
  return (await runAo(["save", file], {})).text;
}

it("adds each form's own fields in its total after a join, and names the script it cannot be sure of", async () => {
  const f = besides({
    "wherry.pdf": slip("Wherry slip", "100", "20", "120", LOOKED_UP),
    "skiff.pdf": slip("Skiff slip", "7", "3", "10", LOOPED),
  });
  const [a = "", b = ""] = Object.values(f);
  const made = join(dirname(a), "slips.pdf");
  const said = (await runAo(["new", made, "--from", a, b], {})).text;
  expect(values(made)).toEqual(["100", "20", "120", "", "7", "3", "10", ""]);

  await filled(made, 0, "500");
  expect(values(made)).toEqual(["500", "20", "520", "", "7", "3", "10", ""]);
  await filled(made, 4, "50");
  expect(values(made)).toEqual(["500", "20", "520", "", "50", "3", "53", ""]);

  const unsure = said.split("\n").filter((l) => l.startsWith("Check in Acrobat: "));
  expect(unsure).toHaveLength(1);
  expect(unsure[0]).toContain('a script on the field "Heavier 2" of "skiff.pdf"');
});

/** The slip over two pages: the amounts on the first, their sum on the second (objects 8 to 10). */
const spread = (title: string, dunnage: string, ballast: string, laden: string): Uint8Array =>
  textPdf(
    [
      { lines: [`${title} amounts`], keys: " /Annots [8 0 R 9 0 R]" },
      { lines: [`${title} sum`], keys: " /Annots [10 0 R]" },
    ],
    " /AcroForm << /Fields [8 0 R 9 0 R 10 0 R] /CO [10 0 R] /DR << /Font << /F1 7 0 R >> >> >>",
    [field("Dunnage", dunnage, 600, 3), field("Ballast", ballast, 560, 3), field("Laden", laden, 600, 4, sum)],
  );

it("never computes a second form's total from the first form's fields where its own did not come", async () => {
  const f = besides({
    "wherry.pdf": spread("Wherry", "100", "20", "120"),
    "skiff.pdf": spread("Skiff", "7", "3", "10"),
  })["wherry.pdf"] ?? "";
  await runAo(["open", f], {});
  const order = join(`${f}.ao`, "page-order.md");
  writeFileSync(order, `${readFileSync(order, "utf8")}page 2 of "skiff.pdf"\n`);
  const said = (await runAo(["save", f], {})).text;
  await filled(f, 0, "500");
  expect(values(f)).toEqual(["500", "20", "520", "10"]);
  expect(said).toContain(
    'No longer computed: the field "Laden 2" of "skiff.pdf", as the "Dunnage" and "Ballast" it reads are not in wherry.pdf with it. It keeps the value it has.',
  );
});

it("computes a total swapped in for the form's own from the fields it now stands beside, and says to check it", async () => {
  const f = besides({
    "wherry.pdf": spread("Wherry", "100", "20", "120"),
    "skiff.pdf": spread("Skiff", "7", "3", "10"),
  })["wherry.pdf"] ?? "";
  await runAo(["open", f], {});
  const order = join(`${f}.ao`, "page-order.md");
  const lines = readFileSync(order, "utf8").trimEnd().split("\n");
  writeFileSync(order, `${[...lines.slice(0, -1), 'page 2 of "skiff.pdf"'].join("\n")}\n`);
  const said = (await runAo(["save", f], {})).text;
  expect(said).toMatch(
    /^Check its value: the field "Laden" of "skiff\.pdf" is computed from "Dunnage" and "Ballast", and [^\n]*wherry\.pdf[^\n]*\.$/mu,
  );
  await filled(f, 0, "500");
  expect(values(f)).toEqual(["500", "20", "520"]);
});

/** The slip over two pages: one amount on the first, the other and their sum on the second (objects 8 to 10). */
const parted = (title: string, dunnage: string, ballast: string, laden: string): Uint8Array =>
  textPdf(
    [
      { lines: [`${title} dunnage`], keys: " /Annots [8 0 R]" },
      { lines: [`${title} ballast and sum`], keys: " /Annots [9 0 R 10 0 R]" },
    ],
    " /AcroForm << /Fields [8 0 R 9 0 R 10 0 R] /CO [10 0 R] /DR << /Font << /F1 7 0 R >> >> >>",
    [field("Dunnage", dunnage, 600, 3), field("Ballast", ballast, 600, 4), field("Laden", laden, 560, 4, sum)],
  );

/** page-order.md of an opened file, its lines as `change` has them, saved. */
async function reordered(file: string, change: (pages: string[]) => string[]): Promise<string> {
  await runAo(["open", file], {});
  const order = join(`${file}.ao`, "page-order.md");
  const lines = readFileSync(order, "utf8").trimEnd().split("\n");
  const first = lines.findIndex((l) => /\bpage 1\b/u.test(l));
  writeFileSync(order, `${[...lines.slice(0, first), ...change(lines.slice(first))].join("\n")}\n`);
  return (await runAo(["save", file], {})).text;
}

it("takes the calculation out of a total one of whose fields left with its page, as no viewer may compute it then", async () => {
  const f = besides({ "wherry.pdf": parted("Wherry", "141", "20", "161") })["wherry.pdf"] ?? "";
  expect(readFileSync(f, "latin1")).toContain("AFSimple_Calculate");
  const said = await reordered(f, (pages) => pages.slice(1));
  expect(said).toContain(
    'No longer computed: the field "Laden" of wherry.pdf, as the "Dunnage" it reads is not in wherry.pdf with it. It keeps the value it has.',
  );
  const now = readFileSync(f, "latin1");
  expect(now).not.toContain("AFSimple_Calculate");
  expect(now).not.toMatch(/\/CO\b/u);
  expect(values(f)).toEqual(["20", "161"]);
  // It is a field like any other: a save writes the value typed for it.
  await filled(f, 1, "20");
  expect(values(f)).toEqual(["20", "20"]);
});

it("keeps a total computed when a page it reads is swapped for a newer copy in one save", async () => {
  const f = besides({
    "wherry.pdf": parted("Wherry", "141", "20", "161"),
    "newer.pdf": parted("Wherry", "100", "20", "120"),
  })["wherry.pdf"] ?? "";
  const said = await reordered(f, (pages) => ['page 1 of "newer.pdf"', ...pages.slice(1)]);
  expect(said).toContain('Check its value: the field "Laden" of wherry.pdf is computed from "Dunnage"');
  await filled(f, 0, "110");
  expect(values(f).toSorted()).toEqual(["110", "130", "20"]);
});
