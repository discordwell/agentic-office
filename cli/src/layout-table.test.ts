// A header row only where one is meant. A new table that lays out the document's own lines (lines moved into its
// cells, or a first row of headings, styled or listed lines) has no lines, no header row, no shade and no bold its
// lines did not carry, and no keep of the engine's; a new table whose first row is plain words, as labels are, keeps
// the look a table of data takes. The table's line changes either: a table style's name gives it lines, [header row]
// a header row, [no header row] takes one off. The receipt's note says which the save made.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, reopenedLines } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const p = (t: string, style?: string): string =>
  `<w:p>${style === undefined ? "" : `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}<w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const LEAFLET = (): string =>
  wordFile(
    "Library leaflet.docx",
    [
      p("Library leaflet", "Title"),
      p("Opening times", "Heading1"),
      p("Open six days a week."),
      p("Bring your card", "ListBullet"),
      p("Ask at the desk."),
    ].join(""),
  );
const OTHER: Readonly<Record<string, string>> = {
  "Library leaflet": "Folleto de la biblioteca",
  "Opening times": "Horario",
  "Open six days a week.": "Abierto seis días a la semana.",
  "Bring your card": "Traiga su tarjeta",
};

/** Each line OTHER names rewritten in place as "{anchor} | its content | the same in the other language |". */
const sideBySide = (ls: string[]): string[] =>
  ls.map((l) => {
    const m = /^(\{[0-9a-z]{6}\}) (.*)$/u.exec(l);
    const w = Object.keys(OTHER).find((k) => m?.[2]?.endsWith(k) === true);
    if (m === null || w === undefined) return l;
    const c = m[2] ?? "";
    return `${m[1]} | ${c} | ${c.slice(0, c.length - w.length)}${OTHER[w] ?? ""} |`;
  });

/** The first table's properties, first row's properties and cells' properties, and its paragraphs' own keeps. */
function look(file: string): { tblPr: string; trPr: string; tcPr: string; keeps: number } {
  const t = /<w:tbl>[\s\S]*?<\/w:tbl>/u.exec(mainXml(file))?.[0] ?? "";
  return {
    tblPr: /<w:tblPr>[\s\S]*?<\/w:tblPr>/u.exec(t)?.[0] ?? "",
    trPr: /<w:trPr>[\s\S]*?<\/w:trPr>/u.exec(t)?.[0] ?? "",
    tcPr: [...t.matchAll(/<w:tcPr>[\s\S]*?<\/w:tcPr>/gu)].map((m) => m[0]).join(""),
    keeps: (t.match(/<w:keepNext\/>/gu) ?? []).length,
  };
}

/** The lines with `words` added to the first ⟦table⟧ line's [ ]. */
const onTableLine =
  (words: string) =>
  (ls: string[]): string[] =>
    ls.map((l) =>
      l.includes("⟦table ·")
        ? l.replace(
            /^(\{[0-9a-z]{6}\}) (?:\[([^\]]*)\] )?/u,
            (_, a: string, w?: string) =>
              `${a} [${[...(w === undefined ? [] : [w]), words].join(" · ")}] `,
          )
        : l,
    );

describe("a header row only where one is meant", () => {
  for (const track of [false, true])
    it(`lines moved into a new table lay out the document: no lines, no header row, no shade, no keep${track ? ", tracked" : ""}`, async () => {
      const file = LEAFLET();
      await runAo(["open", file, ...(track ? ["--track"] : [])], {});
      editBody(file, sideBySide);
      const saved = await runAo(["save", file], {});
      expect(saved.exit).toBe(0);
      const l = look(file);
      // Word's Normal Table, which draws no lines, whatever the document's default table style draws.
      expect(l.tblPr).toContain('<w:tblStyle w:val="TableNormal"/>');
      expect(l.tblPr).not.toContain("<w:tblBorders>");
      expect(l.trPr).not.toContain("<w:tblHeader/>");
      expect(l.tcPr).not.toContain("<w:shd ");
      expect(l.tblPr).not.toMatch(/w:firstRow="1"/u);
      expect(l.keeps).toBe(0);
      expect(saved.text).toMatch(/lays out lines of the document.*no header row/u);
    });

  it("a new table whose first row is plain words keeps a data table's header row and lines", async () => {
    const file = wordFile("Choir rota.docx", [p("Choir rota", "Title"), p("Who sings.")].join(""));
    await runAo(["open", file], {});
    editBody(file, (ls) => [
      ls[0] ?? "",
      ls[1] ?? "",
      "| Name | Part |",
      "| Ana | Alto |",
      "| Bo | Bass |",
      ...ls.slice(2),
    ]);
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    const l = look(file);
    expect(l.trPr).toContain("<w:tblHeader/>");
    expect(l.tblPr).toContain("<w:tblBorders>");
    expect(saved.text).toMatch(/is a header row.*\[no header row\]/u);
    editBody(file, onTableLine("no header row"));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(look(file).trPr).not.toContain("<w:tblHeader/>");
    expect((await reopenedLines(file)).find((x) => x.includes("⟦table ·"))).not.toContain(
      "header row",
    );
  });

  it("a layout table's line gives it lines and a header row when it names a table style and [header row]", async () => {
    const file = LEAFLET();
    await runAo(["open", file], {});
    editBody(file, sideBySide);
    expect((await runAo(["save", file], {})).exit).toBe(0);
    editBody(file, onTableLine("Table Grid · header row"));
    const second = await runAo(["save", file], {});
    expect(second.exit).toBe(0);
    const l = look(file);
    expect(l.tblPr).toContain('<w:tblStyle w:val="TableGrid"/>');
    expect(l.trPr).toContain("<w:tblHeader/>");
  });
});
