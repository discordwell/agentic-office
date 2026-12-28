// A colleague's pending addition may hold a reference, or a caption with its number. The number follows its clause in a
// folder without tracking as well: within their addition it is written in place of the old one, and stays theirs.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { fld, para, run } from "./testing/toc.ts";
import { wordMadeFile } from "./testing/word-notes.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const by = (id: number): string => `w:id="${id}" w:author="Ines Ode" w:date="2026-05-04T09:00:00Z"`;
const put = (id: number, inner: string): string => `<w:ins ${by(id)}>${inner}</w:ins>`;
const struck = (id: number, words: string): string => `<w:del ${by(id)}><w:r><w:delText>${words}</w:delText></w:r></w:del>`;
const field = (instr: string, result: string): string =>
  `${fld("begin")}<w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r>${fld("separate")}${result}${fld("end")}`;
const signed = '<w:r><w:rPr><w:cs/></w:rPr><w:t>\u200e</w:t></w:r>';
const clause = (words: string): string =>
  `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="7"/></w:numPr></w:pPr>${words}</w:p>`;

const boatRules = (line: string): string =>
  wordMadeFile(
    "Boat rules.docx",
    [
      clause(run("Oars are dried after use.")),
      clause(`<w:bookmarkStart w:id="1" w:name="_Ref3"/>${run("The keys hang in the loft.")}<w:bookmarkEnd w:id="1"/>`),
      para("Who keeps the keys is told in the porch."),
      `<w:p>${line}</w:p>`,
    ].join(""),
    {
      numbering: {
        abstracts:
          '<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="multilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum>',
        nums: '<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num>',
      },
    },
  );
const REF = "REF _Ref3 \\r \\h";
/** What the first field of that name shows, its struck text left out. */
const shownBy = (file: string, name: string): string => {
  const line = new RegExp(`${name} .*?fldCharType="end"`, "su").exec(mainXml(file))?.[0] ?? "";
  return [...line.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu)].map((m) => m[1]).join("").replace("\u200e", "");
};

for (const [name, line] of [
  ["the sentence that holds it", `${run("Ask the boatman. ")}${put(70, `${run("A lost key is paid for as clause ")}${field(REF, run("2"))}${run(" says.")}`)}`],
  ["the number alone", `${run("A lost key is paid for as clause ")}${field(REF, struck(71, "9") + put(72, run("2")))}${run(" says.")}`],
  ["the number alone, a sign before it", `${run("A lost key is paid for as clause ")}${field(REF, signed + struck(71, "9") + put(72, run("2")))}${run(" says.")}`],
] as const)
  for (const mode of [[], ["--track"]])
    it(`a reference's number follows its clause where a colleague put in ${name}${mode.length > 0 ? ", tracked" : ""}`, async () => {
      const file = boatRules(line);
      expect((await runAo(["open", file, ...mode], {})).exit).toBe(0);
      editBody(file, inserted("Oars are dried", "- Life jackets are worn."));
      const out = await runAo(["save", file], {});
      expect(out.exit, out.text).toBe(0);
      expect(shownBy(file, "REF")).toBe("3");
      expect(mainXml(file)).toContain('w:author="Ines Ode"');
    });

for (const mode of [[], ["--track"]])
  it(`a caption's number follows a new one above it where a colleague put the caption in${mode.length > 0 ? ", tracked" : ""}`, async () => {
    const caption = (words: string, shown: string): string =>
      `${run("Figure ")}${field("SEQ Figure \\* ARABIC", run(shown))}${run(`: ${words}`)}`;
    const file = wordMadeFile(
      "Boat rules.docx",
      `<w:p>${caption("The loft", "1")}</w:p>${para("The slip lies behind it.")}<w:p>${put(70, caption("The slip", "2"))}</w:p>`,
      {},
    );
    expect((await runAo(["open", file, ...mode], {})).exit).toBe(0);
    editBody(file, (lines) => lines.flatMap((l) => (l.includes(": The loft") ? ['Figure ⟦field SEQ: "1"⟧: The jetty', "", l] : [l])));
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    const series = [...mainXml(file).matchAll(/SEQ Figure .*?fldCharType="end"/gsu)].map((m) =>
      [...m[0].matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu)].map((t) => t[1]).join(""),
    );
    expect(series).toEqual(["1", "2", "3"]);
    expect(mainXml(file)).toContain('w:author="Ines Ode"');
  });
