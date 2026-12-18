// Keeps on cell paragraphs. A paragraph moved into a cell carries the keep it carried and nothing new: a table of the
// document's own lines takes no keep of the engine's, a moved title or heading included. A table's keep taken off its
// line takes the row's own keeps off and writes no w:val 0 on a heading whose style keeps with next: it keeps as its
// style says, and the line reads back with no keep.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, reopenedLines } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const p = (t: string, style?: string): string =>
  `<w:p>${style === undefined ? "" : `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}<w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
/** The first table's paragraphs with a style, each as "style: keep", the keep its own w:keepNext writes or "-". */
function keeps(file: string): string[] {
  // A tracked change's record of the old properties is not the paragraph's keep.
  const t = (/<w:tbl>[\s\S]*?<\/w:tbl>/u.exec(mainXml(file))?.[0] ?? "").replace(
    /<w:pPrChange\b[\s\S]*?<\/w:pPrChange>/gu,
    "",
  );
  return [...t.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].flatMap((m) => {
    const style = /<w:pStyle w:val="([^"]+)"/u.exec(m[0])?.[1];
    const keep = /<w:keepNext(?: w:val="(\w+)")?\/>/u.exec(m[0]);
    return style === undefined ? [] : [`${style}: ${keep === null ? "-" : (keep[1] ?? "on")}`];
  });
}

describe("keeps on cell paragraphs", () => {
  it("a title and headings moved into cells carry no keep of their own", async () => {
    const file = wordFile(
      "Choir notes.docx",
      [
        p("Choir notes", "Title"),
        p("Warm up", "Heading1"),
        p("At home."),
        p("Sing", "Heading1"),
        p("Bye."),
      ].join(""),
    );
    await runAo(["open", file], {});
    // Each line a row behind its anchor, its words beside it in the other language.
    const beside = (_: string, a: string, c: string): string =>
      `${a} | ${c} | ${c.replace(/^(\[Title\] |# )?/u, "$1(fr) ")} |`;
    editBody(file, (ls) => ls.map((l) => l.replace(/^(\{[0-9a-z]{6}\}) (.+)$/u, beside)));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(keeps(file).filter((k) => !k.endsWith(": -"))).toEqual([]);
  });

  for (const track of [false, true])
    it(`a data table's keep taken off leaves no w:val 0 on a heading in a cell${track ? ", tracked" : ""}`, async () => {
      const file = wordFile(
        "Choir rota.docx",
        [p("Choir rota", "Title"), p("Who sings.")].join(""),
      );
      await runAo(["open", file, ...(track ? ["--track"] : [])], {});
      editBody(file, (ls) => [
        ls[0] ?? "",
        ls[1] ?? "",
        "| Name | Part |",
        "| # Altos | Ana |",
        "| Bo | Bass |",
        ...ls.slice(2),
      ]);
      expect((await runAo(["save", file], {})).exit).toBe(0);
      editBody(file, (ls) =>
        ls.map((l) =>
          l.includes("⟦table ·")
            ? l.replace(/cells keep with next · |kept on one page · |last rows kept · /gu, "")
            : l,
        ),
      );
      const saved = await runAo(["save", file], {});
      expect(saved.exit).toBe(0);
      expect(keeps(file)).toEqual(["Heading1: -"]);
      const line = (await reopenedLines(file)).find((l) => l.includes("⟦table ·"));
      expect(line).not.toMatch(/keep|kept/u);
    });
});
