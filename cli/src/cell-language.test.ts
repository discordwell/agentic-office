// [lang es-ES] at the head of a table's cell says the language its words are in, as it does at a line's head: every
// paragraph of the cell takes it but one that says its own, and words whose braces say another keep that. It stands
// beside the cell's fill and its paragraph's look, in a new table, a new row and an old cell alike.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const cell = (t: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${t}</w:t></w:r></w:p></w:tc>`;
const row = (a: string, b: string): string => `<w:tr>${cell(a)}${cell(b)}</w:tr>`;
const HOURS = `<w:p><w:r><w:t>The hours in two languages.</w:t></w:r></w:p><w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${row("English", "Spanish")}${row("The lantern is lit.", "El farol quema.")}</w:tbl><w:p><w:r><w:t>Ask at the desk.</w:t></w:r></w:p>`;

/** The file saved after `edit` of its body's lines. */
async function saved(
  edit: (lines: string[]) => string[],
  flags: readonly string[] = [],
  body: string = HOURS,
) {
  const file = wordFile("Lantern hours.docx", body);
  await runAo(["open", file], {});
  editBody(file, edit);
  const out = await runAo(["save", file, ...flags], {});
  expect(out.text).not.toMatch(/Not saved|Not written/u);
  expect(out.exit).toBe(0);
  return { file, xml: mainXml(file) };
}
/** The language each run that holds `words` is marked in; "" for none. */
const langOf = (xml: string, words: string): string => {
  const run = new RegExp(`<w:r>(?:(?!</w:r>).)*<w:t[^>]*>${words}<`, "u").exec(xml)?.[0];
  expect(run, words).toBeDefined();
  return /<w:lang w:val="([^"]+)"/u.exec(run ?? "")?.[1] ?? "";
};

describe("[lang es-ES] at the head of a table's cell", () => {
  for (const flags of [[], ["--track"]])
    it(`marks the words of a new table's cell and leaves the others${flags.length === 0 ? "" : ", tracked"}`, async () => {
      const { file, xml } = await saved(
        (ls) =>
          ls.flatMap((l) =>
            l.includes("Ask at the desk")
              ? [l, "| Wick | Mecha |", "| Cut it short. | [lang es-ES] Corte poco. |"]
              : [l],
          ),
        flags,
      );
      expect(langOf(xml, "Corte poco.")).toBe("es-ES");
      expect(langOf(xml, "Cut it short.")).toBe("");
      expect(langOf(xml, "Mecha")).toBe("");
      expect(xml).not.toContain("[lang");
      expect(bodyLines(file).join("\n")).toContain("[Corte poco.]{lang es-ES}");
    });

  it("marks each paragraph of the cell, but one that says its own and words in braces that say another", async () => {
    const { xml } = await saved((ls) =>
      ls.flatMap((l) =>
        l.includes("El farol quema")
          ? [l, "| Two doors. | [shaded E2EFD9 · lang es-ES] Dos puertas. ¶ Una [Tür]{lang de-DE} ancha. ¶ [lang fr-FR] Une porte. |"]
          : [l],
      ),
    );
    expect(langOf(xml, "Dos puertas.")).toBe("es-ES");
    expect(langOf(xml, "Una ")).toBe("es-ES");
    expect(langOf(xml, "Tür")).toBe("de-DE");
    expect(langOf(xml, "Une porte.")).toBe("fr-FR");
    expect(xml).toMatch(/<w:shd [^>]*w:fill="E2EFD9"/u);
  });

  it("marks an old cell's words, and leaves them as they read", async () => {
    const { file, xml } = await saved((ls) =>
      ls.map((l) => l.replace("| El farol quema.", "| [lang es-ES] El farol quema.")),
    );
    expect(langOf(xml, "El farol quema.")).toBe("es-ES");
    expect(langOf(xml, "The lantern is lit.")).toBe("");
    expect(bodyLines(file).join("\n")).toContain("[El farol quema.]{lang es-ES}");
  });

  it("is the cell's words where the file holds it as words, and an edit beside it leaves them", async () => {
    const body = HOURS.replace("El farol quema.", "[lang es-ES] is typed so");
    const { xml } = await saved(
      (ls) => ls.map((l) => l.replace("The lantern is lit.", "The lantern is out.")),
      [],
      body,
    );
    expect(langOf(xml, "\\[lang es-ES\\] is typed so")).toBe("");
  });

  it("is refused with the tag to write where it names a language in words", async () => {
    const file = wordFile("Lantern hours.docx", HOURS);
    await runAo(["open", file], {});
    editBody(file, (ls) => ls.map((l) => l.replace("| El farol quema.", "| [lang Spanish] El farol quema.")));
    const out = await runAo(["save", file], {});
    expect(out.exit).toBe(1);
    expect(out.text).toContain("lang es-ES");
    expect(mainXml(file)).not.toContain("lang Spanish");
  });
});
