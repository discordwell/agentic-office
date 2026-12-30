// The pages of a Word file, as a program that lays them out draws them, at an open, a save and a look: where each ends,
// the count its fields hold, the page of each entry of a list of contents, and what a save's own line did to them. A
// stand-in for LibreOffice draws the pages a test gives.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { blankLines, notInPdf } from "./blank-equations.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { facedPages } from "./testing/faced-pdf.ts";
import { bodyLines, editBody, inserted, removeCopies, written } from "./testing/files.ts";
import { laidOn } from "./testing/laid.ts";
import { PAGE_BREAK, para, SETUP, textPdf, toc, withTocStyles, writtenEntries, refusedEntries } from "./testing/toc.ts";
import { mainXml, wordFile, wordFileWithParts } from "./testing/word.ts";

afterEach(() => {
  removeCopies();
  removeCanned();
});

type Pages = readonly (readonly string[])[];
const drawing = (...layouts: Pages[]): NodeJS.ProcessEnv => cannedSoffice(layouts.map(textPdf)).env;
/** The command run on a file, which it takes; its words. */
async function ao(words: readonly string[], env: NodeJS.ProcessEnv = {}): Promise<string> {
  const r = await runAo(words, env);
  expect(r.exit, r.text).toBe(0);
  return r.text;
}
/** A file of ao's own making with these lines, not saved yet. */
async function fresh(lines: readonly string[]): Promise<string> {
  const file = written("Shed.docx", new Uint8Array());
  rmSync(file);
  await ao(["new", file]);
  editBody(file, (ls) => [...lines, ...ls.filter((l) => l.includes("⟦end of the"))]);
  return file;
}
const plain = (file: string): string[] => bodyLines(file).map((l) => l.replace(/^\{\w{6}\} ?/u, ""));
const heads = (file: string): string => readFileSync(`${file}.ao/header-footer.md`, "utf8").trim();
const LINES = ["Hives are opened on dry days.", "Smoke is made from old sacking.", "Frames are scraped in the barn.", "Honey is strained twice.", "Wax is kept in crocks until the frost."];
const bees = (): string => wordFile("Bees.docx", LINES.map((t) => para(t)).join(""));

describe("where a page ends", () => {
  it("stands on its line of the body once the file is opened, is no edit, and moves with a save", async () => {
    const file = bees();
    await ao(["open", file], drawing([LINES.slice(0, 2), LINES.slice(2)]));
    expect(plain(file)[1]).toBe(`${LINES[1]} ⟨page 1 ends here⟩`);
    editBody(file, (ls) => ls.map((l) => l.replace(" ⟨page 1 ends here⟩", "")));
    expect(await ao(["save", file])).toMatch(/nothing (?:to save|was written|changed)/iu);
    editBody(file, inserted("Hives", "Queens are marked in May."));
    await ao(["save", file], drawing([[LINES[0] ?? "", "Queens are marked in May."], LINES.slice(1)]));
    expect(plain(file).filter((l) => l.includes("⟨"))).toEqual(["Queens are marked in May. ⟨page 1 ends here⟩"]);
    expect(mainXml(file)).not.toContain("⟨");
  });
  it("is not shown where another face's widths drew the words, nor with no program to lay them out", async () => {
    const set = (t: string): string => `<w:p><w:r><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/></w:rPr><w:t>${t}</w:t></w:r></w:p>`;
    const marks = async (env: NodeJS.ProcessEnv): Promise<number> => {
      const file = wordFile("Bees.docx", LINES.map(set).join(""));
      await ao(["open", file], env);
      return plain(file).filter((l) => l.includes("⟨page")).length;
    };
    const faced = (face: string) => cannedSoffice([facedPages([LINES.slice(0, 2), LINES.slice(2)].map((p) => p.map((t) => [face, t] as const)))]).env;
    expect([await marks(faced("BAAAAA+Georgia")), await marks(faced("BAAAAA+DejaVuSans")), await marks({ PATH: "" })]).toEqual([1, 0, 0]);
  });
});

describe("a save that moves the pages", () => {
  it("says that a file of one page now runs onto a second, once", async () => {
    const file = bees();
    await ao(["open", file]);
    editBody(file, inserted("Honey", "Combs are cut by hand."));
    const now = [LINES.slice(0, 2), [...LINES.slice(2, 4), "Combs are cut by hand.", ...LINES.slice(4)]];
    expect(await ao(["save", file], drawing(now, [LINES]))).toMatch(/page 2: the file was one page when it was opened/u);
    editBody(file, (ls) => ls.map((l) => l.replace("by hand", "by eye")));
    expect(await ao(["save", file], drawing(now.map((p) => p.map((l) => l.replace("by hand", "by eye"))), [LINES]))).not.toContain("one page when");
  });
  it("says that its line pushed a page number typed in the text onto a page of its own", async () => {
    const page = (n: number) => LINES.slice(0, 3).map((l) => `${l.slice(0, -1)} ${"abc"[n] ?? ""}${n}.`);
    const file = wordFile("Bees.docx", [0, 1].map((n) => `${page(n).map((l) => para(l)).join("")}${para(`- ${n + 1} -`)}${n === 0 ? PAGE_BREAK : ""}`).join(""));
    await ao(["open", file]);
    editBody(file, inserted("Smoke is made from old sacking a0", "Combs are cut by hand."));
    const [a, b] = [page(0), page(1)];
    const said = await ao(["save", file], drawing([[...a.slice(0, 2), "Combs are cut by hand.", ...a.slice(2)], ["- 1 -"], [...b, "- 2 -"]], [[...a, "- 1 -"], [...b, "- 2 -"]]));
    expect(said).toMatch(/page 2 holds only the typed page number "- 1 -".*pushed off page 1/u);
  });
  it("names a table that a new page size takes onto two pages", async () => {
    const cell = (t: string): string => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${para(t)}</w:tc>`;
    const rows = [["Hive", "Yield"], ["Orchard", "12 kg"], ["Quarry", "9 kg"]];
    const table = `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${rows.map((r) => `<w:tr>${r.map(cell).join("")}</w:tr>`).join("")}</w:tbl>`;
    const file = wordFile("Bees.docx", `${para(LINES[0] ?? "")}${table}${para(LINES[1] ?? "")}`);
    const drawn = rows.map((r) => r.join("\t"));
    const env = drawing([[LINES[0] ?? "", ...drawn, LINES[1] ?? ""]], [[LINES[0] ?? "", ...drawn.slice(0, 2)], [...drawn.slice(2), LINES[1] ?? ""]]);
    await ao(["open", file], env);
    editBody(file, (ls) => ls.map((l) => l.replace("A4 portrait", "A5 portrait")));
    expect(await ao(["save", file], env)).toMatch(/body\.md line 2: the table now runs from page 1 onto page 2, where it sat on page 1 before: \[kept on one page\]/u);
  });
  it("names the few lines a new document's last page holds, by their lines", async () => {
    const lines = "Oars Boats Ropes Buoys Keels Sails Masts Decks Locks Tides Winds Piers".split(" ").map((w) => `${w} are looked over in the last week of April.`);
    const file = await fresh(lines);
    const said = await ao(["save", file], drawing([lines.slice(0, 11), lines.slice(11)]));
    expect(said).toMatch(/page 2, the last, holds only 1 line \(\{\w{6}\}\)/u);
  });
});

describe("page numbers", () => {
  it("typed in a footer as another program or a person writes them are fields, and other words stay words", async () => {
    for (const [typed, shows] of [
      ["Page X of Y", "Page <PAGE> of <NUMPAGES>"],
      ["Seite 1 von 3", "Seite <PAGE> von <NUMPAGES>"],
      ["Page &P / {{total_pages}}", "Page <PAGE> / <NUMPAGES>"],
      ["Buoys 1 of 3, Notes & Plans", "Buoys 1 of 3, Notes & Plans"],
    ]) {
      const file = bees();
      await ao(["open", file]);
      writeFileSync(`${file}.ao/header-footer.md`, `[section 1 · footer] ${typed}\n`);
      await ao(["save", file]);
      expect(heads(file).replace(/^\{\w+\} \[[^\]]*\] /u, "").replace(/⟦field (\w+)[^⟧]*⟧/gu, "<$1>")).toBe(shows);
    }
  });
  it("hold the count of the saved file's pages, after a later save too, tracked or not, as a change that waits for nobody", async () => {
    const file = bees();
    await ao(["open", file]);
    writeFileSync(`${file}.ao/header-footer.md`, "[section 1 · footer] Page ⟦field PAGE⟧ of ⟦field NUMPAGES⟧\n");
    await ao(["save", file], drawing([LINES.slice(0, 2), LINES.slice(2)]));
    expect(heads(file)).toContain('⟦field NUMPAGES: "2"⟧');
    editBody(file, inserted("Honey", "Combs are cut by hand."));
    const said = await ao(["save", file, "--track"], drawing([LINES.slice(0, 2), LINES.slice(2, 4), ["Combs are cut by hand.", LINES[4] ?? ""]]));
    expect(heads(file)).toMatch(/⟦field NUMPAGES: "3"⟧$/u);
    expect(said).toMatch(/3/u);
    await ao(["undo", file]);
    expect(heads(file)).toContain('⟦field NUMPAGES: "2"⟧');
  });
  it("stand at the foot of a document of ao's own once it has more than one page, and no more once it has one", async () => {
    const file = await fresh(LINES);
    const pages = [LINES.slice(0, 3), LINES.slice(3)];
    expect(await ao(["save", file], drawing(pages))).toContain('numbered at the foot, as "2 / 2"');
    expect(heads(file)).toMatch(/\[section 1 · footer · centered\] ⟦field PAGE: "1"⟧ \/ ⟦field NUMPAGES: "2"⟧$/u);
    editBody(file, (ls) => ls.filter((l) => !l.includes("Honey")));
    expect(await ao(["save", file], drawing([LINES.filter((l) => !l.includes("Honey"))]))).toContain("It is one page now");
    expect(heads(file)).not.toContain("PAGE");
  });
  it("are not put at the foot of a new document that has a footer of its own, nor of another program's", async () => {
    const own = await fresh(LINES);
    writeFileSync(`${own}.ao/header-footer.md`, "[section 1 · footer] For the members\n");
    const other = bees();
    await ao(["open", other]);
    editBody(other, inserted("Honey", "Combs are cut by hand."));
    for (const file of [own, other]) await ao(["save", file], drawing([LINES.slice(0, 3), LINES.slice(3)]));
    expect(heads(own)).toMatch(/^\{\w{6}\} \[[^\]]*\] For the members$/u);
    expect(mainXml(other)).not.toContain("footerReference");
  });
});

describe("a list of contents", () => {
  const report = (body: string, instr?: string): string => withTocStyles(wordFileWithParts("Report.docx", body.replace("TOC", toc([[1, "Preface", "9"], [1, "Summary", "9"], [1, "Costs", "9"]], instr)), []));
  const part = (name: string): string => `${para(name, "Heading1")}${para(`Words of ${name}.`)}`;
  const FRONT = `<w:p><w:pPr><w:sectPr><w:pgNumType w:fmt="lowerRoman"/>${SETUP}</w:sectPr></w:pPr></w:p>`;
  const BODY = `TOC${PAGE_BREAK}${part("Preface")}${FRONT}${part("Summary")}${PAGE_BREAK}${part("Costs")}<w:sectPr><w:pgNumType w:start="1"/>${SETUP}</w:sectPr>`;
  const PAGES = [["Preface 9", "Summary 9", "Costs 9"], ["Preface", "Words of Preface."], ["Summary", "Words of Summary."], ["Costs", "Words of Costs."]];
  const later = (ls: string[]): string[] => ls.map((l) => l.replace("Words of Costs", "Sums of Costs"));
  it("takes each heading's page as the page numbers itself, though no heading changed, tracked or not", async () => {
    for (const flags of [[], ["--track"]]) {
      const file = report(BODY);
      await ao(["open", file]);
      editBody(file, later);
      await ao(["save", file, ...flags], drawing(PAGES));
      expect(writtenEntries(file)).toEqual(["1 Preface⇥ii", "1 Summary⇥1", "1 Costs⇥2"]);
      if (flags.length > 0) expect(refusedEntries(file)).toEqual(["1 Preface⇥9", "1 Summary⇥9", "1 Costs⇥9"]);
      await ao(["undo", file]);
      expect(writtenEntries(file)).toEqual(["1 Preface⇥9", "1 Summary⇥9", "1 Costs⇥9"]);
    }
  });
  it("keeps its numbers where the file is drawn in another face, and the save says which heading Word is to be asked for", async () => {
    const file = report(BODY.replaceAll("<w:r><w:t", '<w:r><w:rPr><w:rFonts w:ascii="Fernhill Roman" w:hAnsi="Fernhill Roman"/></w:rPr><w:t'));
    await ao(["open", file]);
    editBody(file, inserted("Words of Summary", "# Tides"));
    const drawn = facedPages(PAGES.map((p) => [...p, ...(p[0] === "Summary" ? ["Tides"] : [])].map((l) => ["BAAAAA+DejaVuSans", l] as const)));
    expect(await ao(["save", file], cannedSoffice([drawn]).env)).toMatch(/"?Tides"?[^]*F9|F9[^]*Tides/u);
    expect(writtenEntries(file)).toEqual(["1 Preface⇥9", "1 Summary⇥9", "1 Tides⇥9", "1 Costs⇥9"]);
  });
  it("behind its headings, is brought up to date by its entries typed over, and a sentence typed among them stands after it", async () => {
    const file = report(BODY.replace(para("Costs", "Heading1"), para("Sums", "Heading1")));
    await ao(["open", file]);
    editBody(file, (ls) => ls.flatMap((l) => (l.includes('⟦field TOC: "Costs') ? [l.replace("Costs", "Sums")] : l.includes('⟦field TOC: "Summary') ? [l, "Read on."] : [l])));
    await ao(["save", file]);
    expect(writtenEntries(file).map((e) => e.replace(/⇥.*/u, ""))).toEqual(["1 Preface", "1 Summary", "1 Sums"]);
    const lines = plain(file);
    expect(lines.indexOf("Read on.")).toBeGreaterThan(lines.findLastIndex((l) => l.includes("⟦field TOC")));
  });
});

it("equations that this machine's LibreOffice draws none of are counted on their pages by a look, and by a PDF made of the file", () => {
  const equation = '<w:p><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>a+b</m:t></m:r></m:oMath></w:p>';
  const bytes = new Uint8Array(readFileSync(wordFile("Bees.docx", `${para("Sum.")}${equation}${equation}`)));
  const { lines } = laidOn(["Sum.", "⟦equation a+b⟧", "⟦equation a+b⟧"], []);
  const soffice = written("soffice", new Uint8Array());
  const env = { SOFFICE: soffice };
  const drawn = { pages: [1, 2], spans: [{ first: 0, last: 1 }, { first: 2, last: 2 }], lines };
  expect([...blankLines(bytes, drawn, env), ...notInPdf("Bees.docx", 2, env)]).toEqual([]);
  writeFileSync(soffice.replace(/soffice$/u, "libswlo.so"), "");
  expect(blankLines(bytes, drawn, env).join()).toMatch(/^2 equations on pages 1 and 2 /u);
  expect(notInPdf("Bees.docx", 2, env)).toHaveLength(1);
});
