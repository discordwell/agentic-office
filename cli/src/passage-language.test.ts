// Words typed in another language than the document's, several lines of them, a long line or a table's column, are
// marked in it, so Word checks them in it, and the receipt says so once with what sets it back. Names, single words,
// titles in quotes or italics and short lines tell no language; a line that says its own keeps it; and a document
// whose own text is in the passage's language, though marked in another, stays as it is marked.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (t: string, lang?: string): string =>
  `<w:p><w:r>${lang === undefined ? "" : `<w:rPr><w:lang w:val="${lang}"/></w:rPr>`}<w:t>${t}</w:t></w:r></w:p>`;
const ENGLISH =
  para("The shed is open to all members of the club from nine to five.") +
  para("Please sign the book by the door as you leave.");
const FRENCH = [
  "Le hangar est ouvert à tous les membres du club de neuf à cinq heures.",
  "Apportez un sac pour les pièces et signez le livre avec la date.",
];

/** `body` opened, its lines edited and saved. */
async function saved(
  body: string,
  edit: (lines: string[]) => string[],
  flags: readonly string[] = [],
) {
  const file = wordFile("Shed hours.docx", body);
  await runAo(["open", file], {});
  editBody(file, edit);
  const out = await runAo(["save", file, ...flags], {});
  expect(out.exit, out.text).toBe(0);
  return { file, text: out.text, xml: mainXml(file) };
}
/** An edit that puts `lines` after the line that holds `after`. */
const below =
  (after: string, lines: readonly string[]) =>
  (ls: string[]): string[] =>
    ls.flatMap((l) => (l.includes(after) ? [l, ...lines] : [l]));
/** The language the run that holds `words` is marked in; "" for none. */
const langOf = (xml: string, words: string): string => {
  const run = new RegExp(`<w:r>(?:(?!</w:r>).)*<w:t[^>]*>${words}`, "u").exec(xml)?.[0];
  expect(run, words).toBeDefined();
  return /<w:lang w:val="([^"]+)"/u.exec(run ?? "")?.[1] ?? "";
};
const count = (text: string, part: string): number => text.split(part).length - 1;

describe("words typed in another language than the document's", () => {
  for (const flags of [[], ["--track"]])
    it(`are marked in it over several lines, and the receipt says so once${flags.length === 0 ? "" : ", tracked"}`, async () => {
      const { file, text, xml } = await saved(
        ENGLISH,
        below("sign the book", [...FRENCH, "Bring a bag for the parts you take with you."]),
        flags,
      );
      expect(langOf(xml, "Le hangar")).toBe("fr-FR");
      expect(langOf(xml, "Apportez")).toBe("fr-FR");
      expect(langOf(xml, "Bring a bag")).toBe("");
      expect(langOf(xml, "Please sign")).toBe("");
      expect(count(text, "so they are marked")).toBe(1);
      expect(text).toContain(
        "the words are French, so they are marked fr-FR for Word to check them in it, where the document's language is en-US: [lang en-US] at the head of a line or a cell sets it back",
      );
      expect((await runAo(["save", file, ...flags], {})).text).toContain("Nothing to save");
    });

  it("are marked in one long line, and a short line alone is not", async () => {
    const long =
      "Der Schuppen ist für alle offen, die ein Boot haben und mit der Karte an der Tür zeigen, dass sie im Verein sind.";
    const { xml } = await saved(
      ENGLISH,
      (ls) => below("sign the book", ["Der Schuppen ist am Montag zu."])(below("The shed is open", [long])(ls)),
    );
    expect(langOf(xml, "Der Schuppen ist für")).toBe("de-DE");
    expect(langOf(xml, "Der Schuppen ist am")).toBe("");
  });

  it("are marked where they take the place of the lines they translate", async () => {
    const { xml } = await saved(ENGLISH, (ls) =>
      ls.map((l) =>
        l
          .replace(/The shed is open.*$/u, FRENCH[0] ?? "")
          .replace(/Please sign.*$/u, FRENCH[1] ?? ""),
      ),
    );
    expect(langOf(xml, "Le hangar")).toBe("fr-FR");
    expect(langOf(xml, "Apportez")).toBe("fr-FR");
  });

  it("are marked in a table's column, and the column beside it is not", async () => {
    const { xml } = await saved(
      ENGLISH,
      below("sign the book", [
        "| Rule | Regla |",
        "| Close the door as you leave. | Cierre la puerta al salir de la sala. |",
        "| Put the tools back in the box. | Ponga las piezas en la caja con el libro. |",
      ]),
    );
    expect(langOf(xml, "Cierre la puerta")).toBe("es-ES");
    expect(langOf(xml, "Ponga las piezas")).toBe("es-ES");
    expect(langOf(xml, "Close the door")).toBe("");
    expect(langOf(xml, "Put the tools")).toBe("");
  });

  it("take the mark the document has for that language", async () => {
    const { xml } = await saved(
      ENGLISH + para("La porte est fermée.", "fr-CA"),
      below("sign the book", FRENCH),
    );
    expect(langOf(xml, "Le hangar")).toBe("fr-CA");
  });

  it("keep a language their line says, and one set back in a later save", async () => {
    const { file, xml } = await saved(
      ENGLISH,
      below("sign the book", [`[lang fr-BE] ${FRENCH[0] ?? ""}`, ...FRENCH.slice(1), ...FRENCH]),
    );
    expect(langOf(xml, "Le hangar")).toBe("fr-BE");
    expect(langOf(xml, "Apportez")).toBe("fr-BE");
    editBody(file, (ls) => ls.map((l) => l.replace("[lang fr-BE] Apportez", "[lang en-US] Apportez")));
    const again = await runAo(["save", file], {});
    expect(again.exit, again.text).toBe(0);
    expect(again.text).not.toContain("so they are marked");
    expect(langOf(mainXml(file), "Apportez")).not.toBe("fr-BE");
    expect(bodyLines(file).filter((l) => l.includes("[lang fr-BE] Le hangar"))).toHaveLength(2);
  });
});

describe("words that tell no language", () => {
  it("stay as they are: names, single words and titles in quotes or italics", async () => {
    const lines = [
      "- Rue de la Forge et du Pont",
      "- Camino de las Norias",
      "- Merci",
      "- Bonjour",
      'She read "Le vent dans les voiles et la mer" to the club.',
      "*Les clés de la maison et du jardin sont dans la boîte*",
      "*Le livre est sur la table avec les cartes du port*",
    ];
    const { text, xml } = await saved(ENGLISH, below("sign the book", lines));
    expect(text).not.toContain("so they are marked");
    expect(xml).not.toContain("<w:lang ");
  });

  it("nor do new lines in the language the document's own text is in, though it is marked in another", async () => {
    const { text, xml } = await saved(
      para("Le hangar est fermé le lundi et les clés sont dans la boîte.") +
        para("La porte de la cour est ouverte pour les membres du club."),
      below("La porte de la cour", FRENCH),
    );
    expect(text).not.toContain("so they are marked");
    expect(xml).not.toContain("<w:lang ");
  });
});
