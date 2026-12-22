// Where a Word file's pages end, as its body.md shows it: a mark at the end of the line a page ends with, after ao open
// and after a save. The mark is no part of the line: with it taken away, moved or typed over, a save writes the words
// alone, and no edit is seen where there is only a mark's. No mark where the end is not known, where no program lays the
// file out, or where one drew the words in another face's widths. A stand-in soffice draws the pages.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { bodyLines, removeCopies } from "./testing/files.ts";
import { facedPages } from "./testing/faced-pdf.ts";
import { para, textPdf } from "./testing/toc.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(() => {
  removeCopies();
  removeCanned();
});

/** body.md's text through `change`, as an agent's editor leaves it. */
function edited(file: string, change: (text: string) => string): void {
  const path = join(`${file}.ao`, "body.md");
  const was = readFileSync(path, "utf8");
  const now = change(was);
  expect(now).not.toBe(was);
  writeFileSync(path, now);
}

const HIVES = "Hives are opened after ten.";
const SMOKE = "Smoke is made from old sacking.";
const FRAMES = "Frames are scraped in the barn, and the wax is kept in crocks until the frost.";
const HONEY = "Honey is strained twice.";
const ROWS = [["Hive", "Yield"], ["Orchard", "12 kg"], ["Quarry", "9 kg"]];
const cell = (t: string): string => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${para(t)}</w:tc>`;
const table = `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${ROWS.map((r) => `<w:tr>${r.map(cell).join("")}</w:tr>`).join("")}</w:tbl>`;
const bees = (): string => wordFile("Bees.docx", `${[HIVES, SMOKE, FRAMES].map((t) => para(t)).join("")}${table}${para(HONEY)}`);
const rows = ROWS.map((r) => r.join("\t"));
/** The pages end after the second paragraph, within the third, and after the table's second row. */
const PAGES = [
  [HIVES, SMOKE],
  ["Frames are scraped in the barn, and the wax"],
  ["is kept in crocks until the frost.", ...rows.slice(0, 2)],
  [...rows.slice(2), HONEY],
];
/** The body's lines that hold a mark, without their anchors. */
const marked = (file: string): string[] =>
  bodyLines(file).filter((l) => l.includes("⟨page")).map((l) => l.replace(/\{\w{6}\} ?/gu, ""));
const opened = async (file: string, ...layouts: string[][][]) => {
  const soffice = cannedSoffice(layouts.map(textPdf));
  const open = await runAo(["open", file], soffice.env);
  return { text: open.text, env: soffice.env, sent: soffice.sent };
};

describe("ao open", () => {
  it("shows at a line's end that a page ends there, after which of its words, or in which row, and by whose pages", async () => {
    const file = bees();
    const { text } = await opened(file, PAGES);
    expect(marked(file)).toEqual([
      `${SMOKE} ⟨page 1 ends here⟩`,
      `${FRAMES} ⟨page 2 ends after "and the wax"⟩`,
      expect.stringMatching(/^\| Orchard \| 12 kg \| ⟨page 3 ends here⟩$/u),
    ]);
    expect(text).toContain("⟨page 1 ends here⟩\n");
    expect(text).toContain(
      "⟨page 1 ends here⟩ is where a page ends as LibreOffice lays the file out; Word can end it a line or two elsewhere.",
    );
  });

  it("says nothing of an end it does not know, nor of pages with no program to lay them out", async () => {
    const lost = bees();
    await opened(lost, [[HIVES, SMOKE], ["Words of no line of it."], [FRAMES, ...rows, HONEY]]);
    expect(marked(lost)).toEqual([]);
    const none = bees();
    const { text } = await runAo(["open", none], { PATH: "" });
    expect(marked(none)).toEqual([]);
    expect(text).not.toContain("page 1 ends");
  });

  it("shows no page's end where the words are drawn in another face's widths, as Word ends its pages elsewhere", async () => {
    const set = (t: string): string =>
      `<w:p><w:r><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/></w:rPr><w:t>${t}</w:t></w:r></w:p>`;
    const pages = [[HIVES, SMOKE], [FRAMES, HONEY]];
    const drawnIn = async (face: string): Promise<string[]> => {
      const file = wordFile("Bees.docx", pages.flat().map(set).join(""));
      const { env } = cannedSoffice([facedPages(pages.map((p) => p.map((t) => [face, t] as const)))]);
      await runAo(["open", file], env);
      return marked(file);
    };
    expect(await drawnIn("BAAAAA+Georgia")).toEqual([`[Georgia 11 pt] ${SMOKE} ⟨page 1 ends here⟩`]);
    expect(await drawnIn("BAAAAA+DejaVuSans")).toEqual([]);
  });
});

describe("ao open with a slow converter", () => {
  /** PAGES by a soffice that takes longer over the first file it is given than an open waits. */
  const slow = () => {
    const soffice = cannedSoffice([textPdf(PAGES)]);
    const path = soffice.env["SOFFICE"] ?? "";
    const quick = readFileSync(path, "utf8");
    writeFileSync(path, quick.replace("#!/bin/sh\n", `#!/bin/sh\n[ -f "$0.asked" ] || { touch "$0.asked"; sleep 4; }\n`));
    return soffice.env;
  };
  const SAID = "⟨page 1 ends here⟩ is where a page ends as LibreOffice lays the file out";
  const AGAIN = /^Read again before editing, laid out anew: body\.md\.$/mu;

  it("does not wait for the pages' ends, says nothing of them, and the first look shows them", async () => {
    const file = bees();
    const env = slow();
    const open = await runAo(["open", file], env);
    expect(open.exit).toBe(0);
    expect({ marks: marked(file), said: open.text.includes("where a page ends") }).toEqual({ marks: [], said: false });
    const look = await runAo(["look", file], env);
    expect(marked(file)).toHaveLength(3);
    expect(look.text).toContain(SAID);
    expect(look.text).toMatch(AGAIN);
    const next = await runAo(["look", file], env);
    expect({ said: next.text.includes(SAID), again: AGAIN.test(next.text) }).toEqual({ said: false, again: false });
    expect((await runAo(["save", file], env)).text).toContain("Nothing to save");
  });

  it("has them shown by the first save where no look came before it", async () => {
    const file = bees();
    const env = slow();
    await runAo(["open", file], env);
    edited(file, (t) => t.replace(HONEY, `${HONEY} It is sold in June.`));
    const save = await runAo(["save", file], env);
    expect(marked(file)[0]).toBe(`${SMOKE} ⟨page 1 ends here⟩`);
    expect(save.text).toContain(SAID);
  });

  it("leaves a body alone at a look that is older than the file on disk", async () => {
    const file = bees();
    const env = slow();
    await runAo(["open", file], env);
    const other = wordFile("Other bees.docx", [SMOKE, HIVES, FRAMES, HONEY].map((t) => para(t)).join(""));
    writeFileSync(file, readFileSync(other));
    await runAo(["look", file], env);
    expect(marked(file)).toEqual([]);
  });
});

describe("a page's mark", () => {
  it("is no edit, kept, taken away, moved or typed on a line of its own", async () => {
    const file = bees();
    const { env } = await opened(file, PAGES);
    expect((await runAo(["save", file], env)).text).toContain("Nothing to save");
    edited(file, (t) => `${t.replace(" ⟨page 1 ends here⟩", "").replace(HIVES, `${HIVES} ⟨page 1 ends here⟩`)}`);
    expect((await runAo(["save", file], env)).text).toContain("Nothing to save");
    expect((await runAo(["close", file], env)).exit).toBe(0);
  });

  it("is no word of a line edited with it, and stands after a save where the pages of the saved file end", async () => {
    const file = bees();
    const now = "Smoke is made from dry sacking.";
    const { env } = await opened(file, PAGES, [[HIVES], [now, FRAMES, ...rows, HONEY]]);
    edited(file, (t) => t.replace(`${SMOKE} ⟨page 1 ends here⟩`, `${now} ⟨page 1 ends here⟩`).replace(HONEY, `${HONEY} ⟨page 4 ends here⟩ It is sold in June.`));
    const saved = await runAo(["save", file], env);
    expect(saved).toMatchObject({ exit: 0 });
    expect(mainXml(file)).not.toContain("ends here");
    expect(mainXml(file)).toContain("It is sold in June.");
    expect(marked(file)).toEqual([`${HIVES} ⟨page 1 ends here⟩`]);
    expect(saved.text).toMatch(/Read again before editing[^\n]*body\.md/u);
  });

  it("is a file's own words where the file holds them", async () => {
    const file = wordFile("Bees.docx", [HIVES, "He wrote ⟨page 7 ends here⟩ in the margin."].map((t) => para(t)).join(""));
    const { env } = await opened(file, [[HIVES, "He wrote ⟨page 7 ends here⟩ in the margin."]]);
    expect(bodyLines(file).join("\n")).toContain("He wrote \\⟨page 7 ends here⟩ in the margin.");
    edited(file, (t) => t.replace("margin", "ledger"));
    expect((await runAo(["save", file], env)).exit).toBe(0);
    expect(mainXml(file)).toContain("⟨page 7 ends here⟩ in the ledger.");
  });

  it("goes with the text back where the save is undone", async () => {
    const file = bees();
    const now = "Smoke is made from dry sacking.";
    const { env } = await opened(file, PAGES, [[HIVES], [now, FRAMES, ...rows, HONEY]], PAGES);
    edited(file, (t) => t.replace(SMOKE, now));
    await runAo(["save", file], env);
    await runAo(["undo", file], env);
    expect(marked(file)[0]).toBe(`${SMOKE} ⟨page 1 ends here⟩`);
  });
});
