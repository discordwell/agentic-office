// What ao prints on an old table's line can be typed on a new one's: its cells' face, as Cambria 10 pt, its colour and
// its language, its whole width, and the counts and merged cells its rows show. Every cell of the new table has the
// face, an empty one its mark, a paragraph after a cell's first too; words that say another look in braces have that
// one; and a header row whose own colour shows on its fill keeps it.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const cell = (t: string, rpr: string, fill = ""): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/>${fill === "" ? "" : `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`}</w:tcPr><w:p><w:r><w:rPr>${rpr}</w:rPr><w:t>${t}</w:t></w:r></w:p></w:tc>`;
const CAMBRIA = '<w:rFonts w:ascii="Cambria" w:hAnsi="Cambria"/>';
const TEN = '<w:sz w:val="20"/>';
const EDGES = ["top", "left", "bottom", "right", "insideH", "insideV"]
  .map((s) => `<w:${s} w:val="single" w:sz="4" w:space="0" w:color="70AD47"/>`)
  .join("");

/** A notice whose one table is set in Cambria 10 pt, with `more` on its words, its first row `head` on `fill`. */
function notice(o: { more?: string; tblW?: string; head?: string; fill?: string; last?: string }) {
  const body = `${CAMBRIA}${o.more ?? ""}${TEN}`;
  const top = `${CAMBRIA}<w:b/>${o.head ?? o.more ?? ""}${TEN}`;
  const row = (a: string, b: string, rpr: string, fill = ""): string =>
    `<w:tr>${cell(a, rpr, fill)}${cell(b, rpr, fill)}</w:tr>`;
  return `<w:p><w:r><w:t>The gates open in the morning.</w:t></w:r></w:p><w:tbl><w:tblPr>${o.tblW ?? '<w:tblW w:w="9000" w:type="dxa"/>'}<w:tblBorders>${EDGES}</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>${row("Gate", "Opens", top, o.fill)}${row("North pier", "Nine", body)}${row("South pier", "Ten", body)}${o.last ?? ""}</w:tbl><w:p><w:r><w:t>The porters keep the keys.</w:t></w:r></w:p>`;
}
const MERGED = `<w:tr><w:tc><w:tcPr><w:tcW w:w="9000" w:type="dxa"/><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:rPr>${CAMBRIA}${TEN}</w:rPr><w:t>All shut at dusk</w:t></w:r></w:p></w:tc></w:tr>`;
const ROWS = ["| Gate | Shuts |", "| East pier | Six ¶ Seven in May |", "| | Eight |"];

/** The notice opened, a new table under its last line with the old table's own line above it, and saved. */
async function copied(old: string, rows: readonly string[] = ROWS, track = false) {
  const file = wordFile("Pier gates.docx", old);
  await runAo(["open", file], {});
  const line = (bodyLines(file).find((l) => l.includes("⟦table")) ?? "").replace(/^\{\w{6}\} /u, "");
  editBody(file, (ls) =>
    ls.flatMap((l) =>
      l.includes("The porters keep") ? [l, "The evening gates follow.", line, ...rows, "Ask at the lodge."] : [l],
    ),
  );
  const out = await runAo(["save", file, ...(track ? ["--track"] : [])], {});
  expect(out.text).not.toMatch(/Not saved|Not written/u);
  expect(out.exit).toBe(0);
  return { file, line, out, xml: newest(file) };
}

/** The document's last table, which each test here expects the save to have made. */
function newest(file: string): string {
  const all = mainXml(file).match(/<w:tbl>[\s\S]*?<\/w:tbl>/gu) ?? [];
  expect(all.length).toBeGreaterThan(0);
  return all.at(-1) ?? "";
}
/** Each run property block of the table's words and paragraph marks. */
const looks = (xml: string): string[] =>
  [...xml.matchAll(/<w:rPr>([\s\S]*?)<\/w:rPr>/gu)].map((m) => m[1] ?? "");
/** The run properties of the run that holds `words`. */
const lookOf = (xml: string, words: string): string =>
  new RegExp(`<w:r><w:rPr>((?:(?!</w:rPr>).)*)</w:rPr><w:t[^>]*>${words}<`, "u").exec(xml)?.[1] ?? "";

describe("an old table's line typed above a new table's rows", () => {
  for (const track of [false, true])
    it(`gives every cell its face, an empty one and a second paragraph too${track ? ", tracked" : ""}`, async () => {
      const { file, line, out, xml } = await copied(notice({}), ROWS, track);
      expect(line).toContain("Cambria 10 pt");
      const all = looks(xml);
      expect(all.length).toBeGreaterThan(12);
      for (const x of all) expect(x).toMatch(/w:ascii="Cambria"[\s\S]*<w:sz w:val="20"\/>/u);
      expect(xml).not.toMatch(/<w:rPrChange[^>]*>(?:(?!<\/w:rPrChange>).)*<\/w:rPrChange><\/w:rPr><w:t/u);
      expect(out.text).toMatch(/it took from its ⟦table⟧ line: [^\n]*Cambria 10 pt/u);
      const now = bodyLines(file).filter((l) => l.includes("⟦table"));
      expect(now).toHaveLength(2);
      expect(now[1]).toContain("Cambria 10 pt");
    });

  it("gives them its colour and its language, and words in braces their own", async () => {
    const old = notice({ more: '<w:color w:val="1F3864"/><w:lang w:val="es-ES"/>' });
    const rows = ["| Gate | Shuts |", "| East pier | [Six]{colour auto} |", "| West pier | [Eight]{Georgia 12 pt} |"];
    const { line, xml } = await copied(old, rows);
    expect(line).toMatch(/Cambria 10 pt · colour 1F3864 · lang es-ES/u);
    expect(lookOf(xml, "East pier")).toMatch(/<w:color w:val="1F3864"\/>[\s\S]*<w:lang w:val="es-ES"\/>/u);
    expect(lookOf(xml, "Six")).toMatch(/Cambria/u);
    expect(lookOf(xml, "Six")).not.toMatch(/1F3864/u);
    expect(lookOf(xml, "Eight")).toMatch(/Georgia[\s\S]*1F3864[\s\S]*<w:sz w:val="24"\/>/u);
  });

  it("leaves the header row the colour that shows on its fill", async () => {
    const old = notice({
      more: '<w:color w:val="1F3864"/>',
      head: '<w:color w:val="FFFFFF"/>',
      fill: "1F3864",
    });
    const { line, xml } = await copied(old);
    expect(line).toContain("colour 1F3864");
    expect(xml).toMatch(/<w:shd [^>]*w:fill="1F3864"/u);
    expect(lookOf(xml, "Shuts")).toMatch(/Cambria[\s\S]*<w:color w:val="FFFFFF"\/>/u);
    expect(lookOf(xml, "East pier")).toMatch(/<w:color w:val="1F3864"\/>/u);
  });

  it("gives it the whole width it shows, a share of the text or points its columns share", async () => {
    const share = await copied(notice({ tblW: '<w:tblW w:w="5000" w:type="pct"/>' }));
    expect(share.line).toContain("width 100%");
    expect(share.xml).toContain('<w:tblW w:w="5000" w:type="pct"/>');
    const points = await copied(notice({ tblW: '<w:tblW w:w="7200" w:type="dxa"/>' }));
    expect(points.line).toContain("width 360 pt");
    expect(points.xml).toContain('<w:tblW w:w="7200" w:type="dxa"/>');
    const grid = [...points.xml.matchAll(/<w:gridCol w:w="(\d+)"\/>/gu)].map((m) => Number(m[1]));
    expect(grid).toEqual([3600, 3600]);
  });

  it("passes over merged cells, which its rows show", async () => {
    const { line, xml } = await copied(notice({ last: MERGED }));
    expect(line).toContain("merged cells");
    expect(xml.match(/<w:tr\b/gu)).toHaveLength(3);
    expect(xml).not.toMatch(/gridSpan/u);
  });
});

describe("a face typed on a new table's line", () => {
  it("is every cell's where the document's own table has another, a second paragraph's too", async () => {
    const file = wordFile("Tide gates.docx", notice({}));
    await runAo(["open", file], {});
    editBody(file, (ls) =>
      ls.flatMap((l) =>
        l.includes("The porters keep") ? [l, "[Georgia 9 pt · colour C00000] ⟦table⟧", ...ROWS, "Ask."] : [l],
      ),
    );
    const out = await runAo(["save", file], {});
    expect(out.exit).toBe(0);
    for (const w of ["Gate", "East pier", "Six", "Seven in May", "Eight"])
      expect(lookOf(newest(file), w), w).toMatch(/Georgia[\s\S]*C00000[\s\S]*<w:sz w:val="18"\/>/u);
  });

  it("is every cell's in a new file, and the receipt names it as the cells' face", async () => {
    const file = written("Lodge.docx", new Uint8Array());
    rmSync(file);
    await runAo(["new", file], {});
    editBody(file, (ls) => ["The gates.", "[Georgia 9 pt] ⟦table⟧", ...ROWS, ...ls]);
    const out = await runAo(["save", file], {});
    expect(out.exit).toBe(0);
    for (const x of looks(newest(file))) expect(x).toMatch(/w:ascii="Georgia"[\s\S]*<w:sz w:val="18"\/>/u);
    expect(out.text).toMatch(/its cells are "Normal", Georgia, 9 pt/u);
  });
});
