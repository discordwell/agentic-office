// deck.md's `language:` line marks the words of the deck's main language, whatever their region: words marked in
// another language stay in it, as a sentence quoted in French does, and the receipt says how many, of which language,
// on which slides, and how to mark them too.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { afterEach, describe, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { box, withShapes } from "./testing/planted-deck.ts";

afterEach(removeCopies);

const run = (lang: string, words: string): string => `<a:r><a:rPr lang="${lang}"/><a:t>${words}</a:t></a:r>`;
const line = (lang: string, words: string): string =>
  `<a:p>${run(lang, words)}<a:endParaRPr lang="${lang}"/></a:p>`;

/** Each run of slide 2's box as the file holds it, `en-US Tide turns`, and the tag of each paragraph's end. */
function marked(file: string): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partXml(opened.doc, "/ppt/slides/slide2.xml" as PartName) : undefined;
  if (read?.ok !== true) throw new Error("slide 2 does not read");
  const xml = /<p:sp><p:nvSpPr><p:cNvPr id="41"[\s\S]*?<\/p:sp>/u.exec(read.xml.text)?.[0] ?? "";
  return [...xml.matchAll(/<a:rPr lang="([^"]*)"[^>]*\/><a:t>([^<]*)|<a:endParaRPr lang="([^"]*)"/gu)].map((m) =>
    m[3] === undefined ? `${m[1] ?? ""} ${m[2] ?? ""}` : `${m[3]} end`,
  );
}

async function set(file: string, language: string): Promise<string> {
  const path = join(`${file}.ao`, "deck.md");
  writeFileSync(path, readFileSync(path, "utf8").replace(/^language:.*$/mu, `language: ${language}`));
  return (await ao("save", file)).text;
}

describe("a deck's language set in deck.md", () => {
  it("leaves words marked in another language in it, and says how many of which", async () => {
    const mixed = `<a:p>${run("en-US", "The crew calls it ")}${run("fr-CA", "la marée basse")}${run("en-US", " at dawn")}</a:p>`;
    const file = await withShapes(
      box(41, 2, 2, line("en-US", "Tide turns at six") + line("fr-CA", "Les barques restent au quai 4") + mixed),
    );
    const text = await set(file, "en-CA");
    expect(marked(file)).toEqual([
      "en-CA Tide turns at six",
      "en-CA end",
      "fr-CA Les barques restent au quai 4",
      "fr-CA end",
      "en-CA The crew calls it ",
      "fr-CA la marée basse",
      "en-CA  at dawn",
    ]);
    expect(text).toContain(
      'language set to "en-CA"\n  8 words stay marked fr-CA, on slide 2: to mark every word en-CA, write `language: en-CA, all words`',
    );
  });

  it("marks every word where the line asks all words", async () => {
    const file = await withShapes(
      box(41, 2, 2, line("en-US", "Tide turns at six") + line("fr-CA", "Les barques restent au quai")),
    );
    const text = await set(file, "en-US, all words");
    expect(text).toContain('language set to "en-US" on all words');
    expect(text).not.toMatch(/Not written|stay marked/u);
    expect(marked(file).filter((x) => !x.startsWith("en-US "))).toEqual([]);
    expect(readFileSync(join(`${file}.ao`, "deck.md"), "utf8")).toMatch(/^language: en-US$/mu);
  });

  it("marks each region of the main language, and says nothing of them", async () => {
    const file = await withShapes(
      box(41, 2, 2, line("en-US", "Tide turns at six") + line("en-GB", "Oars go in the grey shed")),
    );
    expect(await set(file, "en-AU")).not.toContain("stay marked");
    expect(marked(file).filter((x) => !x.startsWith("en-AU "))).toEqual([]);
  });

  it("marks a translated deck's words, still in the old language's tag, and leaves a third language's", async () => {
    const file = await withShapes(
      box(41, 2, 2, line("en-US", "La marée tourne à six heures") + line("de-DE", "Ruder ins Boot")),
    );
    const text = await set(file, "fr-FR");
    expect(marked(file)).toEqual([
      "fr-FR La marée tourne à six heures",
      "fr-FR end",
      "de-DE Ruder ins Boot",
      "de-DE end",
    ]);
    expect(text).toContain("3 words stay marked de-DE, on slide 2: to mark every word fr-FR");
  });

  it("takes the language asked for as the main one in a deck in two languages", async () => {
    const english = line("en-US", "Boats wait at the quay until the tide turns and the harbour bell rings twice");
    const french = line("fr-CA", "Les barques attendent au quai que la marée tourne et que la cloche du port sonne deux fois");
    const file = await withShapes(box(41, 2, 3, english + french));
    expect(await set(file, "en-CA")).toContain("18 words stay marked fr-CA, on slide 2");
    expect(marked(file).map((x) => x.split(" ")[0])).toEqual(["en-CA", "en-CA", "fr-CA", "fr-CA"]);
  });
});
