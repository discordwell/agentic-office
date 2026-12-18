// A row line whose cells are all empty, written with one space between its bars: "| |" is a row of one empty cell
// and "| | |" of two, as the folder's refusals write them, so a save empties the row's cells as "|  |" does.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { marks, p, r } from "./testing/pond.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const cell = (words: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${p(r(words))}</w:tc>`;
const table = (...cells: readonly string[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${cells.map(() => '<w:gridCol w:w="4500"/>').join("")}</w:tblGrid><w:tr>${cells.map(cell).join("")}</w:tr></w:tbl>`;
const BODY = [
  p(r("Shelf list.")),
  table("Jars on the top shelf."),
  p(r("Then the low shelves.")),
  table("Tins below.", "Sacks on the floor."),
  p(r("End of list.")),
].join("");

/** The main part's words, its markup taken out. */
const words = (file: string): string =>
  mainXml(file)
    .replace(/<[^>]+>/gu, "")
    .trim();
/** The words of each deletion by the saving author. */
const ownDeleted = (file: string): string[] =>
  marks(mainXml(file)).flatMap((m) => (m.startsWith("del Agent ") ? [m.replace(/^del Agent \S+ /u, "")] : []));

it.each([
  ["directly", false],
  ["tracked", true],
] as const)("%s, a row of empty cells written as | | or | | | empties every cell", async (_, track) => {
  const file = wordFile("Shelves.docx", BODY);
  const mode = track ? ["--track"] : [];
  expect((await runAo(["open", file, ...mode], {})).exit).toBe(0);
  editBody(file, (ls) =>
    ls.map((l) =>
      l.includes("Jars on") ? `${l.slice(0, 8)} | |` : l.includes("Tins below") ? `${l.slice(0, 8)} | | |` : l,
    ),
  );
  const saved = await runAo(["save", file, ...mode], {});
  expect(saved.exit, saved.text).toBe(0);
  if (track) {
    expect(words(file)).toBe(
      "Shelf list.Jars on the top shelf.Then the low shelves.Tins below.Sacks on the floor.End of list.",
    );
    expect(ownDeleted(file)).toEqual([
      '"Jars on the top shelf."',
      '"Tins below."',
      '"Sacks on the floor."',
    ]);
  } else {
    expect(words(file)).toBe("Shelf list.Then the low shelves.End of list.");
    expect(marks(mainXml(file))).toEqual([]);
  }
  expect(mainXml(file).match(/<w:tc>/gu)).toHaveLength(3);
  expect(bodyLines(file).filter((l) => /^\{[a-z0-9]{6}\} \|/u.test(l))).toEqual([
    expect.stringMatching(/^\{[a-z0-9]{6}\} \| {2}\|$/u),
    expect.stringMatching(/^\{[a-z0-9]{6}\} \| {2}\| {2}\|$/u),
  ]);
});
