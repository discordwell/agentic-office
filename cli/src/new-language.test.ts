// A new Word file whose words are plainly of one other language than ao's English takes that language as its own, so
// Word checks them in it, and the receipt says so once, with the line that sets another. English, a few words, names,
// and a file most of whose words are English leave it; so does a language the agent wrote, and a file ao did not make.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const SPANISH = [
  "# Turnos",
  "La sala abre a las nueve y cierra a las seis de la tarde.",
  "Las llaves están en la caja de la entrada.",
];
const ENGLISH = [
  "The shed is open to all members of the club from nine to five, and the keys are in the box by the door.",
  "Please bring a bag for the parts and sign the book as you leave, as the last of the day.",
];

async function made(body: readonly string[]): Promise<string> {
  const file = written("Shed.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (lines) => [...body, ...lines.filter((l) => l.includes("⟦end of the"))]);
  return file;
}
const stylesOf = (file: string): string => `${file}.ao/styles.md`;
const setLanguage = (file: string, tag: string): void =>
  writeFileSync(
    stylesOf(file),
    readFileSync(stylesOf(file), "utf8").replace(/language "[^"]*"/u, `language "${tag}"`),
  );
async function saved(file: string, flags: readonly string[] = []): Promise<string> {
  const s = await runAo(["save", file, ...flags], {});
  expect(s.exit, s.text).toBe(0);
  return s.text;
}
/** The language the document's defaults give every word. */
const defaults = (file: string): string =>
  /<w:docDefaults>[\s\S]*?<w:lang [^>]*?w:val="([^"]*)"/u.exec(mainXml(file, "/word/styles.xml"))?.[1] ?? "";
const SAID = "The document's language is ";
/** The body with an hour changed in its line, a pending change's own line under it left alone. */
const later = (ls: string[]): string[] =>
  ls.map((l) => (l.includes("↳") ? l : l.replace("nueve", "diez")));

describe("a new Word file's language", () => {
  for (const flags of [[], ["--track"]])
    it(`is the one its words are plainly in, said once${flags.length === 0 ? "" : ", tracked"}`, async () => {
      const file = await made(SPANISH);
      expect(await saved(file, flags)).toContain(
        `The document's language is es-ES, as its words are Spanish: language "en-US" on styles.md's last line makes it English.`,
      );
      expect(defaults(file)).toBe("es-ES");
      expect(mainXml(file)).not.toContain("<w:lang");
      expect(readFileSync(stylesOf(file), "utf8")).toContain('language "es-ES"');
      editBody(file, later);
      expect(await saved(file)).not.toContain(SAID);
    });

  it.each([
    ["German", "de-DE", "Der Schuppen ist für die Mitglieder offen und der Schlüssel liegt in dem Kasten."],
    ["French", "fr-FR", "La porte est fermée et les clés sont dans la boîte avec le livre pour les visites."],
    ["Swedish", "sv-SE", "Boden är öppen för alla som har en nyckel och det är inte långt från torget till den."],
  ])("is %s, as %s, for words in it", async (_name, tag, words) => {
    const file = await made([words]);
    await saved(file);
    expect(defaults(file)).toBe(tag);
  });

  it.each([
    ["English", ENGLISH],
    ["a few words", ["Lista de la compra"]],
    ["mostly English words", [...ENGLISH, ...SPANISH.slice(2)]],
  ])("stays ao's English for %s", async (_what, body) => {
    const file = await made(body);
    expect(await saved(file)).not.toContain(SAID);
    expect(defaults(file)).toBe("en-US");
  });

  it("stays the agent's, as es-MX set in the same save or en-US set after ao's choice", async () => {
    const mexican = await made(SPANISH);
    setLanguage(mexican, "es-MX");
    expect(await saved(mexican)).not.toContain(SAID);
    expect(defaults(mexican)).toBe("es-MX");

    const back = await made(SPANISH);
    await saved(back);
    setLanguage(back, "en-US");
    await saved(back);
    editBody(back, later);
    expect(await saved(back)).not.toContain(SAID);
    expect(defaults(back)).toBe("en-US");
  });

  it("is not set in a file ao did not make", async () => {
    const file = wordFile("Yard.docx", "<w:p><w:r><w:t>Patio</w:t></w:r></w:p>");
    await runAo(["open", file], {});
    editBody(file, (ls) => ls.flatMap((l) => (l.includes("Patio") ? [l, ...SPANISH.slice(1)] : [l])));
    expect(await saved(file)).not.toContain(SAID);
  });
});
