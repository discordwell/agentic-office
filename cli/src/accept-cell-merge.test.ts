// No program shows what a cell holds that goes on with the one above it. Where a colleague's pending merge of two cells
// is accepted, the lower cell's words go into the upper one, as Word joins cells, and the receipt says so.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { para, run } from "./testing/toc.ts";
import { wordMadeFile } from "./testing/word-notes.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const merge = (id: number, to: "rest" | "cont"): string =>
  `<w:cellMerge w:id="${id}" w:author="Ines Ode" w:date="2026-05-04T09:00:00Z" w:vMerge="${to}"/>`;
const cell = (content: string, pr = ""): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/>${pr}</w:tcPr>${content}</w:tc>`;
const table = (...rows: readonly (readonly string[])[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${rows.map((r) => `<w:tr>${r.join("")}</w:tr>`).join("")}</w:tbl>`;
const lofts = (...rows: readonly (readonly string[])[]): string =>
  wordMadeFile("Lofts.docx", `${para("Lofts")}${table([cell(para("Loft")), cell(para("Use"))], ...rows)}${para("Keys hang in the porch.")}`, {});

const HALLS = [
  [cell(para("Upper loft"), merge(61, "rest")), cell(para("Sails"))],
  [cell(para("Lower loft"), merge(62, "cont")), cell(para("Oars &amp; ropes"))],
] as const;

/** Each cell's paragraphs, the words of a paragraph joined, by row. */
const cellsOf = (file: string): string[][][] =>
  [...mainXml(file).matchAll(/<w:tr>(.*?)<\/w:tr>/gsu)].map((r) =>
    [...(r[1] ?? "").matchAll(/<w:tc>(.*?)<\/w:tc>/gsu)].map((c) =>
      [...(c[1] ?? "").matchAll(/<w:p(?:\/>|>(.*?)<\/w:p>)/gsu)].map((p) =>
        [...(p[1] ?? "").matchAll(/<w:t(?: [^>]*)?>([^<]*)/gu)].map((t) => t[1]).join(""),
      ),
    ),
  );
const accept = (line: string): string => line.replace("pending cell merge", "accept cell merge");

async function saved(file: string, edit: (lines: string[]) => string[], mode: readonly string[] = []): Promise<string> {
  expect((await runAo(["open", file, ...mode], {})).exit).toBe(0);
  editBody(file, edit);
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return out.text;
}

for (const mode of [[], ["--track"]])
  it(`the lower cell's words go into the upper cell${mode.length > 0 ? ", in a tracked folder" : ""}`, async () => {
    const file = lofts(...HALLS);
    const text = await saved(file, (lines) => lines.map(accept), mode);
    expect(cellsOf(file).slice(1)).toEqual([[["Upper loft", "Lower loft"], ["Sails"]], [[""], ["Oars &amp; ropes"]]]);
    expect(mainXml(file)).not.toContain("w:cellMerge");
    expect(text).toContain('"Lower loft" went into the upper of the joined cells');
    const row = bodyLines(file).find((l) => l.includes("Upper loft"));
    expect(row).toMatch(/Upper loft ¶ (?:\{\w+\} )?Lower loft \| Sails/u);
  });

it("the words of three joined cells stand in their order, and an empty one gives no line", async () => {
  const file = lofts(
    [cell(para("Upper loft"), merge(61, "rest")), cell(para("Sails"))],
    [cell("<w:p/>", merge(62, "cont")), cell(para("Oars"))],
    [cell(para("Lower loft") + para("Ask the boatman."), merge(63, "cont")), cell(para("Ropes"))],
  );
  await saved(file, (lines) => lines.map(accept));
  expect(cellsOf(file).slice(1).map((r) => r[0])).toEqual([["Upper loft", "Lower loft", "Ask the boatman."], [""], [""]]);
});

it("an empty upper cell takes the words and keeps no empty line above them", async () => {
  const file = lofts([cell("<w:p/>", merge(61, "rest")), cell(para("Sails"))], [cell(para("Lower loft"), merge(62, "cont")), cell(para("Oars"))]);
  await saved(file, (lines) => lines.map(accept));
  expect(cellsOf(file).slice(1).map((r) => r[0])).toEqual([["Lower loft"], [""]]);
});

it("the words go up with whichever of the two halves is accepted last", async () => {
  const file = lofts(...HALLS);
  const half = (n: number) => (lines: string[]): string[] => {
    let k = 0;
    return lines.map((l) => (l.includes("pending cell merge") && k++ === n ? accept(l) : l));
  };
  expect(await saved(file, half(1))).not.toContain("went into");
  expect(cellsOf(file).slice(1).map((r) => r[0])).toEqual([["Upper loft"], ["Lower loft"]]);
  expect(await saved(file, half(0))).toContain('"Lower loft" went into');
  expect(cellsOf(file).slice(1).map((r) => r[0])).toEqual([["Upper loft", "Lower loft"], [""]]);
});

it("a refused merge leaves both cells and their words", async () => {
  const file = lofts(...HALLS);
  const text = await saved(file, (lines) => lines.map((l) => l.replace("pending cell merge", "reject cell merge")));
  expect(cellsOf(file).slice(1).map((r) => r[0])).toEqual([["Upper loft"], ["Lower loft"]]);
  expect(text).not.toContain("went into");
});

it("a bookmark that ends in another cell stays whole, and what is typed in the same save is kept", async () => {
  const file = lofts(
    [cell(para("Upper loft"), merge(61, "rest")), cell(para("Sails"))],
    [
      cell(`<w:p><w:bookmarkStart w:id="5" w:name="Lofts"/>${run("Lower loft")}</w:p>`, merge(62, "cont")),
      cell(`<w:p>${run("Oars")}<w:bookmarkEnd w:id="5"/></w:p>`),
    ],
  );
  await saved(file, (lines) => lines.map((l) => (l.startsWith("{") ? l.replace("Lower loft", "Lower loft, dry").replace("Oars", "Oars, spare") : accept(l))));
  expect(cellsOf(file).slice(1)).toEqual([[["Upper loft", "Lower loft, dry"], ["Sails"]], [[""], ["Oars, spare"]]]);
  const xml = mainXml(file);
  expect(xml.match(/w:name="Lofts"/gu)).toHaveLength(1);
  expect(xml.indexOf("<w:bookmarkEnd")).toBeGreaterThan(xml.indexOf('w:name="Lofts"'));
});
