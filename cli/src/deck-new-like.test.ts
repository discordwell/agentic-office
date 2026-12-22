// ao new <deck> --like <other deck>: a new deck with the other's masters, layouts, theme, size and table styles, and
// none of its words, notes, sections, shows, chart data or properties. It starts with no slide; the first save writes
// the slides its files name, on the layouts of the look. Read from the saved file's own parts.
import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { basename, join } from "node:path";
import { afterAll, describe, expect, test } from "vitest";
import type { PartName } from "@agentic-office/types";
import { box } from "@agentic-office/bench/generator/pptx";
import { ao } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { copied, removeCopies, written } from "./testing/files.ts";
import { deckLine, footOf, savedDeck } from "./testing/foot.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";
import { freeFile, OLD_WORDS, oldDeck, partTexts } from "./testing/like-deck.ts";

afterAll(removeCopies);

const slide = (file: string, name: string, text: string): void => {
  mkdirSync(join(`${file}.ao`, "slides"), { recursive: true });
  writeFileSync(join(`${file}.ao`, "slides", name), text);
};
const texts = (file: string): string[] =>
  savedDeck(file).deck.slides.map((s) =>
    s.pieces.flatMap((p) => p.text?.paragraphs.flatMap((q) => q.runs.map((r) => ("text" in r ? r.text : ""))) ?? []).join("|"),
  );

/** A new deck like `from`, with what the call said. */
async function like(from: string): Promise<{ readonly file: string; readonly text: string }> {
  const file = freeFile("Kelp.pptx");
  const made = await ao("new", file, "--like", from);
  expect(made).toMatchObject({ exit: 0 });
  return { file, text: made.text };
}

describe("a new deck in another deck's look", () => {
  test("keeps the look's parts as they are and none of the old deck's words", async () => {
    const from = written("Ferries.pptx", oldDeck());
    const { file } = await like(from);
    const [was, is] = [partTexts(from), partTexts(file)];
    const held = (texts: ReadonlyMap<string, string>, word: string): string[] =>
      [...texts].flatMap(([name, text]) => (text.includes(word) ? [name] : []));
    // Each is in the old deck, but the show's and the section's names once in its main part alone.
    for (const word of OLD_WORDS) {
      expect(held(was, word), word).not.toEqual([]);
      expect(held(is, word), word).toEqual([]);
    }
    const look = [...was.keys()].filter((n) => /\/(?:slideLayouts|theme|slideMasters\/_rels)\/|tableStyles/u.test(n));
    expect(look.length).toBeGreaterThan(8);
    for (const name of look) expect(is.get(name), name).toBe(was.get(name));
    expect([...is.keys()].filter((n) => /\/(?:slides|notesSlides|charts|embeddings)\/|docProps/u.test(n))).toEqual([]);
    const main = is.get("/ppt/presentation.xml") ?? "";
    for (const gone of ["modifyVerifier", "firstSlideNum", "custShow", "sectionLst"]) expect(main).not.toContain(gone);
    expect(savedDeck(file).deck).toMatchObject({ slides: [], size: savedDeck(from).deck.size });
  });

  test("says what was taken, what was left out and where the new footer goes", async () => {
    const { text, file } = await like(written("Ferries.pptx", oldDeck()));
    const [made = "", taken = "", foot = ""] = text.split("\n");
    expect(made).toBe("Made Kelp.pptx, a new deck in the look of Ferries.pptx, with no slide yet: each file you write in slides/ makes one.");
    expect(taken).toContain("Left out: its 3 slides with their words, 1 chart, the notes of 1, 1 section");
    expect(foot).toBe('Its slides\' footer said "Bolsover pier": write the new one on deck.md\'s `footer:` line.');
    expect(deckLine(file, "slide numbers")).toBe("on");
  });

  test("says how many slides drew a look of their own, which no layout holds", async () => {
    const band = { kind: "shape", name: "Band", box: box(0, 0, 13.33, 0.8), fill: { rgb: "0B3C49" } } as const;
    const bytes = smallDeck("Bands", [
      { layout: "Title Only", pieces: [band, titleOf("Tides")] },
      { layout: "Title Only", pieces: [titleOf("Swell")] },
    ]);
    const { text } = await like(written("Bands.pptx", bytes));
    expect(text).toContain("1 of its 2 slides draw bands, boxes or pictures of their own, which no layout holds");
  });

  test("its slides are the files written in slides/, numbered as the old deck's were, the title slide without", async () => {
    const { file } = await like(written("Ferries.pptx", oldDeck()));
    slide(file, "01.md", '# slide · layout "Title Slide"\ntitle: Kelp on the long lines\n');
    slide(file, "02.md", '# slide · layout "Title and Content"\ntitle: Nine lines held\ncontent:\n  • None broke\nnotes: Say which.\n');
    expect(await ao("save", file)).toMatchObject({ exit: 0 });
    expect(texts(file)).toEqual(["Kelp on the long lines", expect.stringMatching(/^Nine lines held\|None broke/u)]);
    expect(footOf(file).map((f) => f.number)).toEqual([null, "field"]);
  });

  test("takes notes though the old deck had no notes page", async () => {
    const bytes = partsRewritten(oldDeck(), (d) => [d.part], (xml) => xml.replace(/<p:notesMasterIdLst>.*?<\/p:notesMasterIdLst>/u, ""));
    const { file } = await like(written("No notes.pptx", bytes));
    slide(file, "01.md", '# slide · layout "Title Only"\ntitle: Tides\nnotes: Slowly.\n');
    expect(await ao("save", file)).toMatchObject({ exit: 0 });
    const { deck } = savedDeck(file);
    expect(deck.slides[0]?.notes?.body?.paragraphs).toHaveLength(1);
  });

  test("a template gives a plain deck", async () => {
    const types = "/[Content_Types].xml";
    const bytes = partsRewritten(oldDeck(), () => [types as PartName], (xml) =>
      xml.replace("presentationml.presentation.main+xml", "presentationml.template.main+xml"),
    );
    const { file } = await like(written("Ferries.potx", bytes));
    expect(partTexts(file).get(types)).toContain('PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"');
  });

  test("a slide takes a layout of any master of the look", async () => {
    const from = copied(join(import.meta.dirname, "testing/libreoffice-masters.pptx"), "Many.pptx");
    const { file } = await like(from);
    const { masters } = savedDeck(file).deck;
    const names = [...new Set(masters.flatMap((m) => m.layouts.map((l) => l.name)))];
    expect(masters.length).toBeGreaterThan(1);
    expect(masters.every((m) => m.layouts.length > 0)).toBe(true);
    names.forEach((name, i) => slide(file, `0${i + 1}.md`, `# slide · layout "${name}"\n`));
    expect(await ao("save", file)).toMatchObject({ exit: 0 });
    expect(savedDeck(file).deck.slides).toHaveLength(names.length);
  });
});

describe("--like is refused in one line, and nothing is made, where", () => {
  const said = async (from: string): Promise<string> => {
    const file = freeFile("Kelp.pptx");
    const r = await ao("new", file, "--like", from);
    expect(r.exit).toBe(2);
    expect(() => readFileSync(file)).toThrow();
    expect(r.text.split("\n")).toHaveLength(1);
    return r.text;
  };
  test("the other file is no deck, or is damaged", async () => {
    expect(await said(written("Notes.docx", new Uint8Array(4)))).toMatch(/--like takes a deck \(\.pptx or \.potx\) for a new deck/u);
    expect(await said(written("Torn.pptx", oldDeck().slice(0, 900)))).toMatch(/Torn\.pptx gives no look: .+ Nothing was made\.$/u);
  });
  test("it is a deck of an older form, whose line to make one of today's is given", async () => {
    const old = written("Ferries.ppt", new Uint8Array(4));
    expect(await said(old)).toContain(`--from "${old}"`);
    expect(basename(old)).toBe("Ferries.ppt");
  });
});
