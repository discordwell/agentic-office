// The lines of deck.md set the deck's title, author and language, and a line that is only ao's own word on the deck
// is put back.
import { readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { afterEach, describe, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";
import { box, withShapes } from "./testing/planted-deck.ts";

afterEach(removeCopies);

describe("a deck with no properties yet", () => {
  const CORE_TYPE = "application/vnd.openxmlformats-package.core-properties+xml";

  const CORE_REL = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";

  /** A part's markup of the deck on disk, "" when it has none. */
  function partOf(file: string, name: string): string {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!opened.ok) throw new Error(opened.refusal.detail);
    const read = partXml(opened.doc, name);
    return read?.ok === true ? read.xml.text : "";
  }

  /** A new deck with deck.md's property lines set as `set` gives them. */
  async function newDeckWith(set: Readonly<Record<string, string>>): Promise<string> {
    const file = written("Plover tally.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const at = join(`${file}.ao`, "deck.md");
    let text = readFileSync(at, "utf8");
    for (const [key, value] of Object.entries(set))
      text = text.replace(new RegExp(`^${key}: *$`, "mu"), `${key}: ${value}`);
    writeFileSync(at, text);
    return file;
  }

  describe("a new deck's title", () => {
    it("is written into a core properties part the save makes", async () => {
      const file = await newDeckWith({
        title: "Plover Tally on the Shingle",
        author: "Ivo Quillan",
      });
      const saved = await ao("save", file);
      expect(saved.text).not.toMatch(/Not written/u);
      expect(saved.exit).toBe(0);
      const core = partOf(file, "/docProps/core.xml");
      expect(core).toContain("<dc:title>Plover Tally on the Shingle</dc:title>");
      expect(core).toContain("<dc:creator>Ivo Quillan</dc:creator>");
      expect(core).toMatch(
        /^<\?xml[^>]*\?>\s*<cp:coreProperties xmlns:cp="http:\/\/schemas\.openxmlformats\.org\/package\/2006\/metadata\/core-properties" xmlns:dc="http:\/\/purl\.org\/dc\/elements\/1\.1\/"/u,
      );
      expect(partOf(file, "/[Content_Types].xml")).toContain(
        `<Override PartName="/docProps/core.xml" ContentType="${CORE_TYPE}"/>`,
      );
      expect(partOf(file, "/_rels/.rels")).toMatch(
        new RegExp(`Type="${CORE_REL}" Target="docProps/core\\.xml"`, "u"),
      );
      expect((await ao("close", file)).exit).toBe(0);
    });
  });
});

describe("a line of ao's own changed", () => {
  /** A new deck, the first line of its deck.md that `find` matches rewritten by `to`, saved: the save and deck.md after. */
  async function changed(
    name: string,
    find: RegExp,
    to: (line: string) => string,
  ): Promise<{ text: string; line: number; was: string; now: string }> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const path = join(`${file}.ao`, "deck.md");
    const lines = readFileSync(path, "utf8").split("\n");
    const k = lines.findIndex((l) => find.test(l));
    expect(k).toBeGreaterThanOrEqual(0);
    const was = lines[k] ?? "";
    lines[k] = to(was);
    writeFileSync(path, lines.join("\n"));
    const saved = await ao("save", file);
    return { text: saved.text, line: k + 1, was, now: readFileSync(path, "utf8").split("\n")[k] ?? "" };
  }

  it("answers a changed line on the text's languages as a line of ao's own, put back", async () => {
    const s = await changed("Plum crates.pptx", /^The text's languages:/u, (l) => `${l} and the notes of slide 1`);
    expect(s.text).toContain(
      `- deck.md line ${s.line}: not written: this line is ao's own and is back as ao writes it: a save reads only deck.md's slide size, title, author, language, footer, slide numbers and look lines`,
    );
    expect(s.text).not.toMatch(/slide list/u);
    expect(s.now).toBe(s.was);
  });

  it("lists it apart from the lines that stay as they were written, which a setting ao does not read is", async () => {
    const STAY = "Not written, to fix and save again (a line you wrote stays as you wrote it; a line you deleted is back):";
    const BACK = "Not written and not kept, as a save reads none of these lines (the file is back as ao writes it there):";
    const own = await changed("Plum crates three.pptx", /^The text's languages:/u, (l) => `${l} and the notes of slide 1`);
    expect(own.text).toContain(`${BACK}\n- deck.md line ${own.line}: `);
    expect(own.text).not.toContain(STAY);
    const set = await changed("Plum crates four.pptx", /^slide numbers:/u, () => "slide numbers: here and there");
    expect(set.text).toContain(`${STAY}\n- deck.md line ${set.line}: `);
    expect(set.text).not.toContain(BACK);
    expect(set.now).toBe("slide numbers: here and there");
  });
});

describe("the deck's language", () => {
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
});

describe("a section renamed in the list alone", () => {
  const slide = (title: string, section: string): string =>
    `# slide · layout "Title Only" · section "${section}"\ntitle: ${title}`;

  /** A deck of two sections, "Peat" of two slides and "Marl" of one, after its cover. */
  async function sectioned(): Promise<string> {
    const { file, saved } = await newDeck(slide("Depth", "Peat"), slide("Width", "Peat"), slide("Weight", "Marl"));
    expect(saved).not.toContain("Not written");
    return file;
  }

  function rewrite(file: string, name: string, from: string, to: string): void {
    const path = join(`${file}.ao`, name);
    const text = readFileSync(path, "utf8");
    expect(text).toContain(`section "${from}"`);
    writeFileSync(path, text.replace(`section "${from}"`, `section "${to}"`));
  }

  const slides = (file: string): string[] =>
    readdirSync(join(`${file}.ao`, "slides"))
      .sort()
      .map((x) => join("slides", x));

  /** The section on each slide's head line, then the sections deck.md lists. */
  function sections(file: string): string {
    const named = (name: string): string[] =>
      [...readFileSync(join(`${file}.ao`, name), "utf8").matchAll(/^#.* section "([^"]*)"/gmu)].map((m) => m[1] ?? "");
    return `${slides(file).flatMap(named).join(" ")} | ${named("deck.md").join(" ")}`;
  }

  it("renames a section by its line in deck.md's list alone", async () => {
    const file = await sectioned();
    rewrite(file, "deck.md", "Peat", "Loam⍽2");
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(s.text).toContain('renamed "Loam');
    expect(sections(file)).toMatch(/Loam⍽2 Loam⍽2 Marl \| .*Loam⍽2 Marl$/u);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });
});
