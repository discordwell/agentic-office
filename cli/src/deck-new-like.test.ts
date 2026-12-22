// A new deck in the look of another has its masters, layouts and theme and none of its words, and says what it left
// out.
import { readFileSync, writeFileSync } from "node:fs";
import { basename, join } from "node:path";
import { box, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { layoutOf } from "@agentic-office/service/core/pml";
import type { PartName } from "@agentic-office/types";
import { afterAll, describe, expect, it, test } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { copied, removeCopies, written } from "./testing/files.ts";
import { deckLine, savedDeck } from "./testing/foot.ts";
import { freeFile, OLD_WORDS, oldDeck, partTexts } from "./testing/like-deck.ts";
import { contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";

describe("made", () => {
  afterAll(removeCopies);

  const slide = (file: string, name: string, text: string): void => {
    writeFileSync(join(`${file}.ao`, "slides", name), text);
  };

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
});

describe("its layouts' names", () => {
  afterAll(removeCopies);

  const page = (title: string): GSlide => ({ layout: "Title and Content", pieces: [titleOf(title), contentOf(["Oars", "Rope"])] });

  /** The new deck's layouts by name, each with its places, as theme.md lists them. */
  async function made(name: string, from: Uint8Array): Promise<{ readonly file: string; readonly layouts: Map<string, string> }> {
    const file = freeFile(`${name}.pptx`);
    expect(await ao("new", file, "--like", written(`${name} old.pptx`, from))).toMatchObject({ exit: 0 });
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    return { file, layouts: new Map([...theme.matchAll(/^- "([^"]*)": ([^·\n]*)/gmu)].map((m) => [m[1] ?? "", (m[2] ?? "").trim()])) };
  }

  /** A slide on `layout` with a line for each of its places, saved; the layout it stands on in the file. */
  async function onLayout(file: string, layout: string, places: string): Promise<string | undefined> {
    const lines = places.split(", ").map((p) => `${p}: Four new oars`);
    writeFileSync(join(`${file}.ao`, "slides", "01.md"), `# slide · layout "${layout}"\n${lines.join("\n")}\n`);
    expect((await ao("save", file)).text).not.toContain("ot written");
    const { deck } = savedDeck(file);
    return deck.slides[0] === undefined ? undefined : layoutOf(deck, deck.slides[0])?.name;
  }

  test("a kind of slide drawn by hand keeps its name beside the other deck's layout of that name", async () => {
    const words = (name: string, y: number, size: number, text: string): GPiece => ({ kind: "shape", name, textBox: true, box: box(1, y, 9, 1.2), body: { paras: [{ runs: [{ text, size, bold: true }] }] } });
    const cover: GSlide = { layout: "Blank", pieces: [{ kind: "shape", name: "Band", box: box(0, 0, 13.333, 2), fill: { rgb: "7A2E3A" } }, words("Head", 2.6, 44, "The boathouse in spring"), words("Under", 4.2, 20, "Oars, ropes and paint")] };
    const { file, layouts } = await made("Boathouse", smallDeck("Boathouse", [cover, page("What we have"), page("What we lack"), page("What it costs")]));
    expect(layouts.get("Title slide")).toBe("title, subtitle");
    expect(layouts.get("Title Slide 2")).toBe("title, subtitle");
    expect(layouts.has("Title Slide")).toBe(false);
    expect(await onLayout(file, "Title slide", "title, subtitle")).toBe("Title slide");
  });
});

describe("a year its master draws", () => {
  afterAll(removeCopies);

  const STAMP = "Season 2024";

  /** A deck of one slide in the old deck's look, `then` done to its folder, saved: what its close hands over. */
  async function closed(name: string, title: string, then: (folder: string) => void = () => {}): Promise<{ readonly exit: number; readonly text: string }> {
    const file = freeFile(`${name}.pptx`);
    expect(await ao("new", file, "--like", written(`${name} from.pptx`, oldDeck()))).toMatchObject({ exit: 0 });
    const layout = /^- "([^"]+)": title, content/mu.exec(readFileSync(join(`${file}.ao`, "theme.md"), "utf8"))?.[1] ?? "";
    writeFileSync(join(`${file}.ao`, "slides", "01.md"), `# slide · layout "${layout}"\ntitle: ${title}\ncontent:\n  • Lamps lit from the quay\n`);
    then(`${file}.ao`);
    const saved = await ao("save", file);
    expect(saved, saved.text).toMatchObject({ exit: 0 });
    return ao("close", file);
  }

  describe("words of the old deck its master draws on the slides of a new one", () => {
    it("are named once at the close, with their line", async () => {
      const { text } = await closed("Lamps", "Lamp keepers wanted");
      const md = /master\.md line (\d+)/u.exec(text)?.[1];
      expect(md).toBeDefined();
      expect(text).toContain(`the words "${STAMP}", which the master or the layouts draw on the slides: still of the deck this one was made from. Write this deck's own on master.md line ${md ?? ""}, or delete the line.`);
    });
  });
});
