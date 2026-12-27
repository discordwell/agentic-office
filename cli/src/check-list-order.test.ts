// ao check on a new entry that a change put outside the alphabet its list was in, in a Word file and in a workbook.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && l.includes("order of the alphabet"));
}
const BOATS = ["Alder", "Curlew", "Heron", "Kelpie", "Osprey", "Teal", "Wren"];

function berths(...names: readonly string[]): string {
  const s = new XSheet("Berths");
  s.line(1, 1, ["Boat", "Length", "Paid"].map((v) => ({ v, s: { font: { bold: true } } })));
  names.forEach((v, k) => s.line(k + 2, 1, [{ v }, { v: 6 + (k % 4) }, { v: 180 + k * 15 }]));
  return bookFile("Berths.xlsx", [s]);
}
const terms = (...words: readonly string[]): string =>
  wordFile("Mooring.docx", `${para("What the words mean")}${words.map((w) => `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>${w}</w:t></w:r><w:r><w:t xml:space="preserve"> means the ${w.toLowerCase()} by the lower quay.</w:t></w:r></w:p>`).join("")}${para("All of it holds until the leaves are down.")}`);

it("names a row put under a list of names, and a word defined after the last", async () => {
  expect(await said(berths(...BOATS, "Gannet"), berths(...BOATS))).toEqual(['- sheet "Berths", A9: "Gannet" is put after "Wren" in a list that was in the order of the alphabet. Put its row before the one of "Heron".']);
  expect(await said(terms(...BOATS, "Gannet"), terms(...BOATS))).toEqual(['- the text: "Gannet" is put after "Wren" in a list that was in the order of the alphabet. Put it before "Heron".']);
});

it("says nothing where the entry stands in its place, is one for a list's end, or the list had no such order", async () => {
  expect(await said(berths("Alder", "Curlew", "Gannet", ...BOATS.slice(2)), berths(...BOATS))).toEqual([]);
  expect(await said(terms(...BOATS, "Other boats"), terms(...BOATS))).toEqual([]);
  const mixed = ["Teal", ...BOATS.slice(0, 5), "Wren"];
  expect(await said(berths(...mixed, "Gannet"), berths(...mixed))).toEqual([]);
  const numbered = ["Quay 1", "Quay 2", "Quay 3", "Quay 4", "Quay 5", "Quay 6"];
  expect(await said(terms(...numbered, "Gate"), terms(...numbered))).toEqual([]);
});

it("says nothing of a member with the next number, and names one put last among numbers that do not count on", async () => {
  const members = (numbers: readonly number[]): string => {
    const s = new XSheet("Members");
    s.line(1, 1, ["No.", "Boat"].map((v) => ({ v, s: { font: { bold: true } } })));
    numbers.forEach((v, k) => s.line(k + 2, 1, [{ v }, { v: [...BOATS, "Gannet"][k] ?? "" }]));
    return bookFile("Members.xlsx", [s]);
  };
  const seven = [101, 102, 103, 104, 105, 106, 107];
  expect(await said(members([...seven, 108]), members(seven))).toEqual([]);
  const mixed = [104, 101, 107, 102, 106, 103, 105];
  expect(await said(members([...mixed, 108]), members(mixed))).toHaveLength(1);
});

it("takes the lines of a program's data in quotes for no words with a meaning", async () => {
  const data = (...lines: readonly string[]): string => wordFile("Mooring.docx", `${para("What the file holds")}${lines.map((l) => para(l)).join("")}`);
  const quoted = (mark: string, ...words: readonly string[]): string[] => words.map((w) => `"${w}"${mark}`);
  expect(await said(data(...quoted(': "by the quay",', ...BOATS, "Gannet")), data(...quoted(': "by the quay",', ...BOATS)))).toEqual([]);
  expect(await said(data(...quoted(": the one by the quay.", ...BOATS, "Gannet")), data(...quoted(": the one by the quay.", ...BOATS)))).toEqual(['- the text: "Gannet" is put after "Wren" in a list that was in the order of the alphabet. Put it before "Heron".']);
});

it("says nothing of rows under a table of names that are a part of their own, and names two that are not", async () => {
  const table = (...rows: readonly (readonly [string, string])[]): string =>
    wordFile("Crews.docx", `${para("Who rows this year")}<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${[["Name", "Place"] as const, ...rows].map((r) => `<w:tr>${r.map((c) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(c)}</w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>${para("Boats go out at nine.")}`);
  const crew = ["Berg, Tove", "Lind, Marta", "Ode, Ines", "Strand, Per", "Teal, Ann", "Wren, Karl"].map((name, k) => [name, k % 2 === 0 ? "Bow" : "Stroke"] as const);
  expect(await said(table(...crew, ["Alder, Siri", "Substitute"], ["Quill, Jon", "Substitute"]), table(...crew))).toEqual([]);
  expect(await said(table(...crew, ["Alder, Siri", "Bow"], ["Quill, Jon", "Stroke"]), table(...crew))).toEqual([expect.stringContaining('"Alder, Siri" is put after "Wren, Karl"')]);
});
