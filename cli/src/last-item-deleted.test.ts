// The list items that end a Word file's body deleted: a document ends with a paragraph, so where a table stands above
// them, or the deletion is tracked, the last one stays, empty, and in no list, as a bullet or a number would else be
// drawn alone on the page. Reject gives the item back in its list.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, pPr = ""): string =>
  `<w:p>${pPr === "" ? "" : `<w:pPr>${pPr}</w:pPr>`}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const TABLE = `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${para("Week one")}</w:tc></w:tr></w:tbl>`;
const TOP = para("Take one week each.");

/** A file of `above` and two list items that end its body, "- " bulleted or "1. " numbered, its folder open. */
async function withItems(above: string, first: "- " | "1. "): Promise<string> {
  const ends = `${para("Rinse the pot.")}${para("Label the jars.")}`;
  const file = wordFile("Tea rota.docx", `${above}${ends}`);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const next = first === "- " ? first : "2. ";
  editBody(file, (ls) =>
    ls.map((l) => l.replace("Rinse the", `${first}Rinse the`).replace("Label the", `${next}Label the`)),
  );
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  expect(lastOf(file)).toMatch(/<w:numPr>[\s\S]*Label the jars/u);
  return file;
}
/** The body's last paragraph, its properties before the turn's change left out. */
const lastOf = (file: string): string =>
  (mainXml(file).match(/<w:p(?: [^>]*)?>(?:(?!<w:p[ >])[\s\S])*?<\/w:p>|<w:p\/>/gu)?.at(-1) ?? "").replace(
    /<w:pPrChange[\s\S]*?<\/w:pPrChange>/u,
    "",
  );
/** The words of a paragraph that stay once its deletions are accepted. */
const live = (p: string): string => [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu)].map((m) => m[1]).join("");
const without = (words: RegExp) => (ls: string[]) => ls.filter((l) => !words.test(l));

describe("the list items that end a body, deleted", () => {
  for (const [name, above, flags] of [
    ["under a table", TABLE, []],
    ["under a table, tracked", TABLE, ["--track"]],
    ["under a paragraph, tracked", TOP, ["--track"]],
  ] as const)
    for (const first of ["- ", "1. "] as const)
      it(`leave no ${first === "- " ? "bullet" : "number"} alone ${name}`, async () => {
        const file = await withItems(above, first);
        const was = mainXml(file);
        editBody(file, without(/Rinse the pot|Label the jars/u));
        const out = await runAo(["save", file, ...flags], {});
        expect(out.exit, out.text).toBe(0);
        expect(live(lastOf(file))).toBe("");
        expect(lastOf(file)).not.toMatch(/<w:numPr>(?![\s\S]*w:numId w:val="0")/u);
        expect(bodyLines(file).join("\n")).not.toMatch(/⟨/u);
        expect(out.text).toContain("Word ends the body, a cell and a note with one");
        // Reject All: the item in its list again.
        if (flags.length > 0)
          expect(/<w:pPrChange[\s\S]*?<\/w:pPrChange>/u.exec(mainXml(file))?.[0]).toContain(
            /<w:numPr>[\s\S]*?<\/w:numPr>/u.exec(was.slice(was.lastIndexOf("<w:p>")))?.[0],
          );
      });

  it("an empty one that ends a body, deleted, takes its bullet with it", async () => {
    const file = await withItems(TABLE, "- ");
    editBody(file, (ls) => ls.map((l) => l.replace("Label the jars.", "")));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(lastOf(file)).toContain("<w:numPr>");
    editBody(file, without(/⟨•⟩ *$/u));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(live(lastOf(file))).toBe("Rinse the pot.");
  });
});
