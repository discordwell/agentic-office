// A new row written with marks and faces of its own, in a table whose rows each hold a large bold title and smaller
// detail lines after line breaks: each of its runs comes out with the look its siblings' runs have there, as the row
// reads, not with the bold and size of the first run of the row it copies.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const ARIAL = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>';
const run = (text: string, props: string): string =>
  `<w:r>${props === "" ? "" : `<w:rPr>${props}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const BREAK = "<w:r><w:br/></w:r>";
/** A locker's cell: its number in bold Arial 40 pt, then its aisle and warden in Arial 14 pt, a line each. */
const locker = (n: number, aisle: string, warden: string): string =>
  `<w:tr><w:tc><w:tcPr><w:tcW w:w="8000" w:type="dxa"/></w:tcPr><w:p>${run(`LOCKER ${n}`, `${ARIAL}<w:b/><w:sz w:val="80"/>`)}${BREAK}${run(`Aisle: ${aisle}`, `${ARIAL}<w:sz w:val="28"/>`)}${BREAK}${run(`Warden: ${warden}`, `${ARIAL}<w:sz w:val="28"/>`)}</w:p></w:tc></w:tr>`;
const LOCKERS = `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="8000"/></w:tblGrid>${locker(1, "Ochre", "Tobin")}${locker(2, "Sienna", "Quillan")}${locker(3, "Garnet", "Hobb")}</w:tbl><w:p/>`;

/** Each run of the row holding `words`, as its words' kind and the look it draws: font, size and bold. */
function looks(file: string, words: string): string[] {
  const row = [...mainXml(file).matchAll(/<w:tr[ >][\s\S]*?<\/w:tr>/gu)].find((m) => m[0].includes(words));
  return [...(row?.[0] ?? "").matchAll(/<w:r>[\s\S]*?<\/w:r>/gu)].map(({ 0: r }) => {
    const text = [...r.matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((t) => t[1]).join("");
    const kind = /LOCKER/u.test(text) ? "number" : /\w/u.test(text) ? "detail" : "break";
    const font = /w:ascii="(\w+)"/u.exec(r)?.[1] ?? "Calibri";
    const size = Number(/<w:sz w:val="(\d+)"/u.exec(r)?.[1] ?? "22") / 2;
    return `${kind} ${font} ${size}${/<w:b\/>/u.test(r) ? " bold" : ""}`;
  });
}

async function written(form: (lines: string[]) => string[]): Promise<string> {
  const file = wordFile("lockers.docx", LOCKERS);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const md = join(`${file}.ao`, "body.md");
  writeFileSync(md, form(readFileSync(md, "utf8").split("\n")).join("\n"));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).toContain("new row of the table");
  return file;
}

it("writes a new row copied from its sibling's line with its sibling's look, run for run", async () => {
  const copy = (l: string): string =>
    l.replace(/^\{\w+\} /u, "").replace("LOCKER 1", "LOCKER 9").replace("Ochre", "Oriel").replace("Tobin", "Brisk");
  const file = await written((lines) => lines.flatMap((l) => (l.includes("LOCKER 1") ? [l, copy(l)] : [l])));
  expect(looks(file, "LOCKER 9")).toEqual(looks(file, "LOCKER 1"));
});

it("writes a new row in the form its siblings were written in with their look: plain details and breaks", async () => {
  const file = await written((lines) =>
    lines.flatMap((l) =>
      l.includes("LOCKER 1")
        ? [l, "| **[LOCKER 9]{Arial 40 pt}** ↵ [Aisle: Oriel]{Arial 14 pt} ↵ [Warden: Brisk]{Arial 14 pt} |"]
        : [l],
    ),
  );
  expect(looks(file, "LOCKER 9")).toEqual(looks(file, "LOCKER 1"));
  expect(looks(file, "LOCKER 9")).toEqual([
    "number Arial 40 bold",
    "break Calibri 11",
    "detail Arial 14",
    "break Calibri 11",
    "detail Arial 14",
  ]);
});
