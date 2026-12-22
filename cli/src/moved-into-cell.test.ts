// A paragraph moved by its {anchor} into a table cell the document has, or out of one into the body: the paragraph
// itself goes there, with the looks of its words, its bookmark and its comment, where it was written anew in the look
// its line showed, or left the file.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, withComments, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const r = (text: string, rPr = ""): string =>
  `<w:r>${rPr === "" ? "" : `<w:rPr>${rPr}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (runs: string): string => `<w:p>${runs}</w:p>`;
const TEAL = '<w:color w:val="0B7A75"/>';
const FEE = ['<w:bookmarkStart w:id="5" w:name="fee"/>', '<w:bookmarkEnd w:id="5"/>'] as const;
const SAID = `<w:comment w:id="1" w:author="Ilvara Quennet" w:date="2026-12-09T10:00:00Z" w:initials="IQ"><w:p><w:r><w:annotationRef/></w:r>${r("Still so?")}</w:p></w:comment>`;
/** The moved paragraph: coloured words, a bookmark, and words in capitals under a comment, which its line does not say. */
const dues = (many: string): string =>
  p(
    `${r("Dues.", TEAL)}${FEE[0]}${r(` ${many} a month.`)}${FEE[1]}<w:commentRangeStart w:id="1"/>${r(" Pay early", "<w:caps/>")}<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>${r(".")}`,
  );
const [NINE, STEP] = [p(r("The hall opens at nine.")), p(r("Mind the step.", TEAL))];
const cell = (...ps: string[]): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${ps.join("")}</w:tc>`;
const row = (...cells: string[]): string => `<w:tr>${cells.join("")}</w:tr>`;
const [ATTIC, BRASS, CELLAR, IRON] = ["Attic", "Brass", "Cellar", "Iron"].map((t) => p(r(t))) as [
  string,
  string,
  string,
  string,
];
/** The table, with these paragraphs in its cell under "Attic". */
const table = (...cellar: string[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>${row(cell(ATTIC), cell(BRASS))}${row(cell(...cellar), cell(IRON))}</w:tbl>`;
const CUP = p(r("Bring a cup."));
const BODY = dues("Four") + NINE + table(CELLAR, STEP) + CUP;

/** The body with the line of the moved paragraph, and the ↳ lines under it, cut and handed to `put`. */
async function moved(
  put: (rows: string, line: string) => string,
  ...args: string[]
): Promise<{ file: string; said: string }> {
  const file = wordFile("Hall.docx", BODY);
  withComments(file, SAID);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) => {
    const at = ls.findIndex((l) => l.includes("Dues."));
    const after = ls.findIndex((l, k) => k > at && !/^\s*↳/u.test(l));
    const [line = "", ...under] = ls.splice(at, after - at);
    return ls.flatMap((l) => (l.includes("Attic") ? [put(l, line), ...under] : [l]));
  });
  const saved = await runAo(["save", file, ...args], {});
  expect(saved.exit, saved.text).toBe(0);
  return { file, said: saved.text };
}
const under = (l: string, line: string): string => l.replace("Attic", `Attic ¶ ${line}`);
async function decide(file: string, verb: "accept" | "reject"): Promise<void> {
  editBody(file, (ls) =>
    ls.map((l) => l.replace(/^(\s*↳ your) pending (?!: all)/u, `$1 ${verb} `)),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
}
const cells = (file: string): string[][] =>
  [...mainXml(file).matchAll(/<w:tc>[\s\S]*?<\/w:tc>/gu)].map((c) =>
    [...c[0].matchAll(/<w:p>[\s\S]*?<\/w:p>/gu)].map((m) => m[0]),
  );
const firstLine = (file: string): string => /<w:p>[\s\S]*?<\/w:p>/u.exec(mainXml(file))?.[0] ?? "";
const REST = [[BRASS], [CELLAR, STEP], [IRON]];

describe("a paragraph moved into a table cell by its anchor", () => {
  it.each([
    ["after the cell's words", under, [ATTIC, dues("Four")]],
    [
      "before them",
      (l: string, line: string): string => l.replace("Attic", `${line} ¶ Attic`),
      [dues("Four"), ATTIC],
    ],
    [
      "in their place",
      (l: string, line: string): string => l.replace("Attic", line),
      [dues("Four")],
    ],
    [
      "with a word of it changed",
      (l: string, line: string): string => under(l, line.replace("Four", "Six")),
      [ATTIC, dues("Six")],
    ],
  ])("directly, is that paragraph there, %s", async (_, put, want) => {
    const { file, said } = await moved(put);
    expect(cells(file)).toEqual([want, ...REST]);
    expect(firstLine(file)).toBe(NINE);
    expect(said).toMatch(/moved "Dues\. Four a month\. Pay early\." here from line \d+/u);
    expect(bodyLines(file).join("\n")).toContain('on " Pay early": Still so?');
  });

  it("directly, goes from one cell to another", async () => {
    const file = wordFile("Hall.docx", BODY);
    withComments(file, SAID);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, (ls) => {
      const part = / ¶ (\{\w+\} [^|¶]*step\.[^|¶]*?) \|/u.exec(ls.join("\n"))?.[1] ?? "";
      return ls.map((l) => (l.includes("Attic") ? under(l, part) : l.replace(` ¶ ${part}`, "")));
    });
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(cells(file)).toEqual([[ATTIC, STEP], [BRASS], [CELLAR], [IRON]]);
    expect(saved.text).toMatch(/moved "Mind the step\." here from line \d+/u);
  });

  it.each(["accept", "reject"] as const)("with changes tracked, is one move to %s", async (verb) => {
    const { file } = await moved(under, "--track");
    expect(bodyLines(file).filter((l) => l.includes("↳ your pending"))).toEqual([
      expect.stringContaining("your pending paragraph break insertion"),
      expect.stringMatching(/your pending move, .*: "Dues\. Four a month\. Pay early\."$/u),
    ]);
    await decide(file, verb);
    expect(cells(file)).toEqual([verb === "accept" ? [ATTIC, dues("Four")] : [ATTIC], ...REST]);
    expect(firstLine(file)).toBe(verb === "accept" ? NINE : dues("Four"));
    expect(mainXml(file)).not.toMatch(/<w:(?:ins|del|move)/u);
  });
});

/** A table's cell with the paragraph between two others; it cut out of its row and handed to `put`, the file saved. */
async function movedOut(
  put: (lines: readonly string[], part: string) => string[],
  ...args: string[]
): Promise<{ file: string; exit: number; said: string }> {
  const file = wordFile("Hall.docx", NINE + table(CELLAR, dues("Four"), STEP) + CUP);
  withComments(file, SAID);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) => {
    const part = / ¶ (\{\w+\} [^|¶]*early\.[^|¶]*?) ¶/u.exec(ls.join("\n"))?.[1] ?? "";
    return put(
      ls.map((l) => l.replace(` ¶ ${part}`, "")),
      part,
    );
  });
  const saved = await runAo(["save", file, ...args], {});
  return { file, exit: saved.exit, said: saved.text };
}
const bodyOnly = (file: string): string[] =>
  [...mainXml(file).replace(/<w:tbl>[\s\S]*<\/w:tbl>/u, "").matchAll(/<w:p>[\s\S]*?<\/w:p>/gu)].map((m) => m[0]);
const onTop = (ls: readonly string[], part: string): string[] => [part, ...ls];

describe("a paragraph moved out of a table cell by its anchor", () => {
  it.each([
    ["at the top", onTop, [dues("Four"), NINE, CUP]],
    [
      "with a word of it changed",
      (ls: readonly string[], part: string): string[] => [part.replace("Four", "Six"), ...ls],
      [dues("Six"), NINE, CUP],
    ],
  ])("directly, is that paragraph in the body, %s", async (_, put, want) => {
    const { file, exit, said } = await movedOut(put);
    expect(exit, said).toBe(0);
    expect(bodyOnly(file)).toEqual(want);
    expect(cells(file)).toEqual([[ATTIC], [BRASS], [CELLAR, STEP], [IRON]]);
    expect(said).toMatch(/line 1: moved "Dues\. Four a month\. Pay early\." here from line \d+/u);
    expect(bodyLines(file).join("\n")).toContain('on " Pay early": Still so?');
  });

  it.each(["accept", "reject"] as const)("with changes tracked, is one move to %s", async (verb) => {
    const { file, exit, said } = await movedOut(onTop, "--track");
    expect(exit, said).toBe(0);
    expect(bodyLines(file).filter((l) => l.includes("↳ your pending"))).toEqual([
      expect.stringMatching(/your pending move, .*: "Dues\. Four a month\. Pay early\."$/u),
    ]);
    await decide(file, verb);
    const [body, cellar] =
      verb === "accept"
        ? [[dues("Four"), NINE, CUP], [CELLAR, STEP]]
        : [[NINE, CUP], [CELLAR, dues("Four"), STEP]];
    expect(bodyOnly(file)).toEqual(body);
    expect(cells(file)).toEqual([[ATTIC], [BRASS], cellar, [IRON]]);
    expect(mainXml(file)).not.toMatch(/<w:(?:ins|del|move)/u);
  });

  it("is refused while its row still holds it, and nothing is lost or written twice", async () => {
    const { file, exit, said } = await movedOut((ls, part) => [
      part,
      ...ls.map((l) => l.replace("Cellar", `Cellar ¶ ${part}`)),
    ]);
    expect(exit).toBe(1);
    expect(said).toMatch(/line 1: \{\w{6}\} is still in its table row, on line \d+\. An anchor names one paragraph/u);
    expect(bodyOnly(file)).toEqual([NINE, CUP]);
    expect(cells(file)).toEqual([[ATTIC], [BRASS], [CELLAR, dues("Four"), STEP], [IRON]]);
  });
});
