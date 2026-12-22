// A new Word file's paper follows the text: A4 where the language set in styles.md, or the language the words are
// plainly in, is of a country that prints on it; US Letter where it is of one that prints on that, and where nothing
// tells, which the first receipt then says with the line that sets the other. A paper the agent wrote stays.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const A4 = 'w:w="11906" w:h="16838"';
const LETTER = 'w:w="12240" w:h="15840"';
const ENGLISH = "The shed is open to all members of the club from nine to five.";

async function made(name: string, body: readonly string[], language?: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (lines) => [...body, ...lines.filter((l) => l.includes("⟦end of the"))]);
  if (language !== undefined) setLanguage(file, language);
  return file;
}
function setLanguage(file: string, language: string): void {
  const at = `${file}.ao/styles.md`;
  writeFileSync(at, readFileSync(at, "utf8").replace(/language "[^"]*"/u, `language "${language}"`));
}
const saved = async (file: string): Promise<string> => {
  const s = await runAo(["save", file], {});
  expect(s.exit, s.text).toBe(0);
  return s.text;
};
const page = (file: string): string =>
  /<w:pgSz ([^>]*?)\/?>/u.exec(mainXml(file, "/word/document.xml"))?.[1]?.trim() ?? "";

describe("a new Word file's paper", () => {
  it.each([
    ["en-GB", ENGLISH],
    ["de-DE", "Lager"],
    ["pt", "Lista"],
  ])("is A4 where the file's language is %s", async (language, words) => {
    const file = await made("Shed.docx", [words], language);
    const text = await saved(file);
    expect(page(file)).toBe(A4);
    expect(text).toContain(
      `The page is A4, as the file's language is ${language}: [Letter portrait · margins 72 pt] on body.md's last line makes it US Letter.`,
    );
  });

  it.each([
    ["Spanish", "La sala abre a las nueve y cierra a las seis de la tarde en el patio."],
    ["German", "Der Schuppen ist für die Mitglieder offen und der Schlüssel liegt in dem Kasten."],
  ])("is A4 where its words are %s", async (name, words) => {
    const file = await made("Shed.docx", [words]);
    expect(await saved(file)).toContain(`The page is A4, as its words are ${name}: `);
    expect(page(file)).toBe(A4);
  });

  it("is A4 where its words are in another script", async () => {
    const file = await made("Shed.docx", ["Сарай открыт для членов клуба с девяти до пяти."]);
    await saved(file);
    expect(page(file)).toBe(A4);
  });

  it.each(["fr-CA", "es-MX", "en-PH"])("stays US Letter where its language is %s", async (language) => {
    const file = await made("Shed.docx", ["La sala abre a las nueve y cierra a las seis de la tarde."], language);
    await saved(file);
    expect(page(file)).toBe(LETTER);
  });

  it("is said once where nothing tells the country, and follows a language set later", async () => {
    const file = await made("Shed.docx", [ENGLISH]);
    expect(await saved(file)).toContain(
      "The page is US Letter, as nothing tells the country of its text: [A4 portrait · margins 72 pt] on body.md's last line makes it A4.",
    );
    expect(page(file)).toBe(LETTER);
    editBody(file, (lines) => lines.map((l) => l.replace("nine", "ten")));
    expect(await saved(file)).not.toContain("The page is");
    setLanguage(file, "en-AU");
    await saved(file);
    expect(page(file)).toBe(A4);
  });

  it("turns every section, and a new table fits the narrower page", async () => {
    const file = await made(
      "Shed.docx",
      ["Shed", "| Item | Place |", "| Saw | Wall |", "[Letter landscape · margins 72 pt] ⟦section break · next page⟧", "Yard"],
      "en-IE",
    );
    await saved(file);
    const xml = mainXml(file, "/word/document.xml");
    expect([...xml.matchAll(/<w:pgSz w:w="(\d+)" w:h="(\d+)"/gu)].map((m) => [m[1], m[2]])).toEqual([
      ["16838", "11906"],
      ["11906", "16838"],
    ]);
    const columns = [...xml.matchAll(/<w:gridCol w:w="(\d+)"/gu)].map((m) => Number(m[1]));
    expect(columns.reduce((a, b) => a + b, 0)).toBeLessThanOrEqual(16838 - 2880);
  });

  it("stays as the agent wrote it, also after a page ao chose", async () => {
    const file = await made("Shed.docx", [ENGLISH], "en-GB");
    editBody(file, (lines) => lines.map((l) => l.replace("[Letter portrait", "[A5 portrait")));
    expect(await saved(file)).not.toContain("The page is");
    expect(page(file)).toBe('w:w="8391" w:h="11906"');
    const other = await made("Yard.docx", [ENGLISH], "en-GB");
    await saved(other);
    editBody(other, (lines) => lines.map((l) => l.replace("[A4 portrait", "[Letter portrait")));
    await saved(other);
    editBody(other, (lines) => lines.map((l) => l.replace("nine", "ten")));
    await saved(other);
    expect(page(other)).toBe(LETTER);
  });

  it("is not said to be A4 by a save that could not write it", async () => {
    const file = await made("Shed.docx", ["Shed", "[Nonsuch] Yard"], "en-GB");
    const s = await runAo(["save", file], {});
    expect(s.exit).toBe(1);
    expect(page(file)).toBe(LETTER);
    expect(s.text).not.toContain("The page is");
  });
});
