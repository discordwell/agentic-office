// A table's cell of several paragraphs, cleared or written anew under tracking, holds one paragraph once the changes
// are accepted: the paragraphs before the last are deleted with their marks, and the last, whose mark ends the cell,
// loses its words, as Word records a cell cleared by hand. Rejected, each paragraph is back.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (text: string, rPr = ""): string => `<w:r>${rPr}<w:t>${text}</w:t></w:r>`;
const para = (content: string): string => `<w:p>${content}</w:p>`;
const cell = (paras: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${paras}</w:tc>`;
const BOLD = "<w:rPr><w:b/></w:rPr>";

/** A file with one table of these cells beside "Mast", opened with tracking. */
async function rigging(...paras: readonly string[]): Promise<string> {
  const table = `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell(para(run("Mast")))}${cell(paras.join(""))}</w:tr></w:tbl>`;
  const file = wordFile("Rigging.docx", `${para(run("The rigging."))}${table}${para(run("End."))}`);
  await runAo(["open", file, "--track"], {});
  return file;
}
/** The row's second cell typed as `words`, and the save. */
async function typed(file: string, words: string): Promise<string> {
  editBody(file, (ls) => ls.map((l) => l.replace(/(\| Mast \|).*$/u, `$1 ${words} |`)));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  return saved.text;
}

/** The second cell's paragraphs: each one's words once accepted, and whether its mark is a tracked deletion. */
function paragraphs(file: string): { readonly words: string; readonly mark: "deleted" | "kept" }[] {
  const second = mainXml(file).split("</w:tc>")[1] ?? "";
  return (second.match(/<w:p[ >].*?<\/w:p>/gsu) ?? []).map((p) => {
    const mark = /<w:pPr>.*?<w:rPr>.*?<w:del [^>]*\/>.*?<\/w:rPr>.*?<\/w:pPr>/su.test(p);
    const words = [...p.replace(/<w:del [^>/]*>.*?<\/w:del>/gsu, "").matchAll(/<w:t[ >][^<]*/gu)];
    return {
      words: words.map((m) => m[0].replace(/^.*>/u, "")).join(""),
      mark: mark ? "deleted" : "kept",
    };
  });
}

it("cleared, leaves one empty paragraph once accepted", async () => {
  const file = await rigging(para(run("Two shrouds.")), para(run("One stay.")), para(run("Taut.")));
  await typed(file, "");
  expect(paragraphs(file)).toEqual([
    { words: "", mark: "deleted" },
    { words: "", mark: "deleted" },
    { words: "", mark: "kept" },
  ]);
  const xml = mainXml(file);
  for (const was of ["Two shrouds.", "One stay.", "Taut."])
    expect(xml).toContain(`>${was}</w:delText>`);
});

it("written anew, holds the new words alone once accepted", async () => {
  const file = await rigging(para(run("Two shrouds.")), para(run("One stay.")));
  await typed(file, "Unstepped");
  expect(paragraphs(file)).toEqual([
    { words: "", mark: "deleted" },
    { words: "Unstepped", mark: "kept" },
  ]);
});

it("cleared, then filled by the next save, holds the words filled in once accepted", async () => {
  const file = await rigging(para(run("Two shrouds.")), para(run("One stay.")));
  await typed(file, "");
  await typed(file, "Unstepped");
  expect(paragraphs(file)).toEqual([
    { words: "", mark: "deleted" },
    { words: "Unstepped", mark: "kept" },
  ]);
});

it("with a word of its first paragraph kept, changes that paragraph and keeps its mark", async () => {
  const file = await rigging(para(run("Two shrouds.")), para(run("One stay.")));
  await typed(file, "Four shrouds.");
  expect(paragraphs(file)[0]).toEqual({ words: "Four shrouds.", mark: "kept" });
});

it("written anew where its last paragraph looks another way, keeps the first one's look", async () => {
  const file = await rigging(para(run("Two shrouds.")), para(run("One stay.", BOLD)));
  await typed(file, "Unstepped");
  expect(paragraphs(file)[0]).toEqual({ words: "Unstepped", mark: "kept" });
});
