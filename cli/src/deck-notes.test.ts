// A slide's speaker notes are what is typed under its notes line, in any deck, and deck.md says how long they are.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import type { OpenDocument } from "@agentic-office/contracts";
import {
  DEFAULT_LIMITS,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
  withoutParts,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { afterEach, describe, expect, it } from "vitest";
import { bridgeDeck, NOTE } from "./testing/bridge-deck.ts";
import { ao, notesOf, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck, partOf, slideXml } from "./testing/new-deck.ts";

afterEach(removeCopies);

describe("under a line of another name", () => {
  const SLIDE = '# slide · layout "Title Only"\ntitle: Boats\ntext box · x 1.00 y 2.00 w 6.00 h 1.20:\n  Ropes';

  const wordsOf = (xml: string): string[] => [...xml.matchAll(/<a:t>([^<]*)</gu)].map((m) => m[1] ?? "");

  /** The words of the notes of the deck's one slide with any, its number left out. */
  function notesOf(file: string): string[] {
    const words = [1, 2, 3].flatMap((n) => {
      try {
        return wordsOf(partOf(file, `/ppt/notesSlides/notesSlide${n}.xml`));
      } catch {
        return [];
      }
    });
    return words.filter((w) => !/^\d*$/u.test(w));
  }

  const LINES: readonly (readonly [string, string])[] = [
    ["Speaker's Notes: Greet the crew", "Speaker's Notes:"],
    ["Speaker notes\n  Greet the crew", "Speaker notes"],
  ];

  describe("the notes' line by another name", () => {
    it.each(LINES)("starts the notes: %s", async (line, said) => {
      const { file, saved } = await newDeck(`${SLIDE}\n${line}`);
      expect(saved).toContain(`"${said}" is read as the slide's notes`);
      expect(wordsOf(slideXml(file, 2)).join(" ")).not.toMatch(/notes|Greet/iu);
      expect(notesOf(file)).toEqual(["Greet the crew"]);
      const path = slidePath(file, 2);
      writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${line.replace("Greet", "Thank")}\n`);
      const s = await ao("save", file);
      expect(s.exit, s.text).toBe(0);
      expect(s.text).not.toContain("deleted");
      expect(notesOf(file)).toEqual(["Greet the crew", "Thank the crew"]);
    });
  });
});

describe("typed at the left edge", () => {
  const SAID = ["Nibbled hazel shells mean a dormouse.", "Hush for the last stretch.", "Dormouse nests sit low"];

  const BOX = "text box · x 1.00 y 6.40 w 6.00 h 0.50: Hazel walk";

  /** A new deck with `lines` written after its first slide's notes line. */
  async function withNotesLines(lines: readonly string[]): Promise<{ file: string }> {
    const file = written("Dormouse walk.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const path = slidePath(file, 1);
    const text = readFileSync(path, "utf8");
    if (!/^notes \{[a-z0-9]+\}:$/mu.test(text)) throw new Error("the slide's file has no notes line");
    writeFileSync(path, `${text.trimEnd()}\n${lines.join("\n")}\n`);
    return { file };
  }

  /** The notes' paragraphs as slide 1's file shows them after the save. */
  const notesIn = async (file: string): Promise<string[]> =>
    notesOf(await reread(file, 1)).trim().split("\n").slice(1).map((l) => l.replace(/^ {2}\{[a-z0-9]+\} /u, ""));

  describe("speaker notes at the left edge under a slide's notes line", () => {
    it("are the notes, and say so; a piece's line after them is a piece", async () => {
      const { file } = await withNotesLines([...SAID, BOX]);
      const saved = await ao("save", file);
      expect(saved.text).toContain('a text box added: "Hazel walk"');
      expect(saved.text).toMatch(
        /^- slides\/\S+ line \d+: the lines typed at the left edge under this notes line are read as the notes$/mu,
      );
      expect(await notesIn(file)).toEqual(SAID);
    });

    it("keep the paragraphs the notes had, their lines moved to the left edge too", async () => {
      const { file } = await withNotesLines(SAID.map((x) => `  ${x}`));
      await ao("save", file);
      const path = slidePath(file, 1);
      const [head = "", notes = ""] = readFileSync(path, "utf8").split(/^(?=notes \{)/mu);
      writeFileSync(path, `${head}${notes.replace(/^ {2}/gmu, "").trimEnd()}\nHome by dark\n`);
      const saved = await ao("save", file);
      expect(saved.text).toMatch(/^Saved [^\n]*: 1 change written\.$/mu);
      expect({ exit: saved.exit, notes: await notesIn(file) }).toEqual({ exit: 0, notes: [...SAID, "Home by dark"] });
    });
  });
});

describe("the first notes of a deck", () => {
  const PRESENTATION = "/ppt/presentation.xml" as PartName;

  const MASTER = "/ppt/notesMasters/notesMaster1.xml";

  const NOTES = "/ppt/notesSlides/notesSlide1.xml";

  const relsOf = (part: string): PartName => part.replace(/([^/]+)$/u, "_rels/$1.rels") as PartName;

  function opened(bytes: Uint8Array): OpenDocument {
    const o = openPackage(bytes, DEFAULT_LIMITS, ["presentation"]);
    if (!o.ok) throw new Error(o.refusal.reason);
    return o.doc;
  }

  function text(doc: OpenDocument, part: string): string {
    const x = partXml(doc, part as PartName);
    if (x?.ok !== true) throw new Error(`${part} is not in the file`);
    return x.xml.text;
  }

  /** The bridge deck without its notes master and notes; `named`: the presentation still names the master. */
  function bare(named = false): Uint8Array {
    const doc = opened(bridgeDeck());
    const cut = (part: PartName, ...finds: RegExp[]) => ({ part, text: finds.reduce((t, f) => t.replace(f, ""), text(doc, part)) });
    const edits = [
      cut("/[Content_Types].xml" as PartName, /<Override[^>]*notesMaster1\.xml[^>]*>/u, /<Override[^>]*notesSlide1\.xml[^>]*>/u, /<Override[^>]*theme2\.xml[^>]*>/u),
      cut(relsOf("/ppt/slides/slide2.xml"), /<Relationship [^>]*notesSlide1\.xml[^>]*>/u),
      ...(named ? [] : [cut(PRESENTATION, /<p:notesMasterIdLst>.*?<\/p:notesMasterIdLst>/u), cut(relsOf(PRESENTATION), /<Relationship [^>]*notesMaster1\.xml[^>]*>/u)]),
    ];
    const parts = [MASTER, relsOf(MASTER), NOTES, relsOf(NOTES), "/ppt/theme/theme2.xml"] as PartName[];
    const less = replaceParts(doc, edits);
    const out = less.ok ? withoutParts(less.doc, parts) : less;
    if (!out.ok) throw new Error(out.refusal.detail);
    return savePackage(out.doc);
  }

  /** `lines` typed under slide n's notes line. */
  function say(file: string, n: number, ...lines: string[]): void {
    const path = slidePath(file, n);
    const was = readFileSync(path, "utf8");
    expect(was).toMatch(/^notes \{[a-z0-9]+\}:$/mu);
    writeFileSync(path, `${was.trimEnd()}\n${lines.map((l) => `  ${l}`).join("\n")}\n`);
  }

  /** What the saved file holds of notes masters: how many, whether listed after the slide masters, and its body face. */
  function mastersIn(file: string): { files: number; listed: boolean; related: number; face: string } {
    const doc = opened(new Uint8Array(readFileSync(file)));
    const types = text(doc, "/[Content_Types].xml");
    const rels = text(doc, relsOf(PRESENTATION));
    const id = /<\/p:sldMasterIdLst><p:notesMasterIdLst><p:notesMasterId r:id="([^"]+)"\/><\/p:notesMasterIdLst>/u.exec(text(doc, PRESENTATION))?.[1];
    const master = new RegExp(`<Relationship [^>]*Id="${id ?? "none"}"[^>]*Target="([^"]+)"`, "u").exec(rels)?.[1];
    const theme = /theme\d+\.xml/u.exec(text(doc, relsOf(`/ppt/${master ?? "none"}`)))?.[0] ?? "none";
    return {
      files: types.match(/notesMaster\+xml/gu)?.length ?? 0,
      listed: id !== undefined,
      related: rels.match(/relationships\/notesMaster"/gu)?.length ?? 0,
      face: /<a:minorFont>\s*<a:latin typeface="([^"]+)"/u.exec(text(doc, `/ppt/theme/${theme}`))?.[1] ?? "",
    };
  }

  const ONE = { files: 1, listed: true, related: 1, face: "Calibri" };

  describe("the first speaker notes of a deck with no notes master", () => {
    it("are in the file, those of two slides on one notes master, and so are the next save's", async () => {
      const file = written("Footbridge.pptx", bare());
      expect((await ao("open", file)).exit).toBe(0);
      say(file, 2, "Hand the photographs round", "Wait for the back row");
      say(file, 5, "Name who decides");
      expect(await ao("save", file)).toMatchObject({ exit: 0 });
      expect(notesOf(await reread(file, 2))).toMatch(/Hand the photographs round\n.*Wait for the back row/u);
      expect(notesOf(await reread(file, 5))).toContain("Name who decides");
      expect(mastersIn(file)).toEqual(ONE);

      say(file, 3, "Prices are from May");
      expect(await ao("save", file)).toMatchObject({ exit: 0 });
      expect(notesOf(await reread(file, 3))).toContain("Prices are from May");
      expect(mastersIn(file)).toEqual(ONE);
    });

    it("are in the file where it names a notes master it does not hold", async () => {
      const file = written("Footbridge.pptx", bare(true));
      await ao("open", file);
      say(file, 2, NOTE);
      expect(await ao("save", file)).toMatchObject({ exit: 0 });
      expect(notesOf(await reread(file, 2))).toContain(NOTE);
      expect(mastersIn(file)).toEqual(ONE);
    });
  });
});

describe("words moved from the slide", () => {
  /** A deck whose slides 2 and 3 hold three lines each and no notes. */
  async function plots(): Promise<string> {
    const file = written("Plots.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const put = (name: string, title: string, lines: readonly string[]): void =>
      writeFileSync(
        join(`${file}.ao`, "slides", name),
        `${['# slide · layout "Title and Content"', `title: ${title}`, "content:", ...lines.map((l) => `  • ${l}`)].join("\n")}\n`,
      );
    put("01a.md", "Leek rows", ["Two rows by the hedge", "Hoe in **May**", "Lift in October"]);
    put("01b.md", "Bean poles", ["Six poles by the wall", "Tie them twice"]);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    return file;
  }

  const read = (file: string, n: number): string => readFileSync(slidePath(file, n), "utf8");

  /** Puts slide `n`'s line that holds `words` under slide `to`'s notes line, and takes it out of its place where `cut`. */
  function put(file: string, n: number, words: string, to: number, cut = true): void {
    const line = read(file, n).split("\n").find((l) => l.includes(words)) ?? "";
    if (cut) writeFileSync(slidePath(file, n), read(file, n).replace(`${line}\n`, ""));
    writeFileSync(slidePath(file, to), read(file, to).replace(/^notes.*$/mu, (l) => `${l}\n  ${line.trim().replace("• ", "")}`));
  }

  /** The lines under the slide's notes line, without their anchors. */
  const notesOn = (file: string, n: number): string[] =>
    (read(file, n).split(/^notes.*\n/mu)[1] ?? "").trimEnd().split("\n").filter((l) => l !== "").map((l) => l.replace(/\{\w+\} ?/u, "").trim());

  describe("a slide's first notes", () => {
    it("take a line cut from the slide's own content", async () => {
      const file = await plots();
      put(file, 2, "Hoe in", 2);
      const s = await ao("save", file);
      expect(s.exit, s.text).toBe(0);
      expect(notesOn(file, 2)).toEqual(["Hoe in **May**"]);
      expect(read(file, 2).split(/^notes/mu)[0]).not.toContain("Hoe in");
      expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    });
  });
});

describe("their length", () => {
  const slide = (title: string, notes: string | null): string =>
    `# slide · layout "Title and Content"\ntitle: ${title}\ncontent:\n- One ferry a day\n- Two in summer${notes === null ? "" : `\nnotes:\n  ${notes}`}`;

  const words = (n: number): string => Array.from({ length: n }, () => "tide").join(" ");

  const second = (file: string): string | undefined => readFileSync(join(`${file}.ao`, "deck.md"), "utf8").split("\n")[1];

  it("says the words and the minutes of the notes, and names the slide that holds most of them", async () => {
    const { file, saved } = await newDeck(slide("The ferry", words(80)), slide("The pier", words(700)), slide("The dunes", words(60)));
    expect(second(file)).toBe("4 slides · notes on 3 slides, 840 words, about 6 min aloud (slide 3: 700)");
    expect(saved.split("\n")).toContain("The deck now has notes on 3 slides, 840 words, about 6 min aloud (slide 3: 700).");
    // A save of other words says nothing of the notes; one of the notes says them anew.
    const path = slidePath(file, 2);
    const text = readFileSync(path, "utf8");
    writeFileSync(path, text.replace("One ferry a day", "One ferry each day"));
    expect((await ao("save", file)).text).not.toContain("aloud");
    const long = slidePath(file, 3);
    writeFileSync(long, readFileSync(long, "utf8").replace(words(700), words(100)));
    expect((await ao("save", file)).text).toContain("The deck now has notes on 3 slides, 240 words, about 2 min aloud.");
  });

  it("counts Chinese and Japanese notes by their signs", async () => {
    const { file } = await newDeck(slide("渡船", "潮".repeat(720)));
    expect(second(file)).toBe("2 slides · notes on 1 slide, 720 characters, about 3 min aloud");
    const kana = await newDeck(slide("わたし船", "しお".repeat(300)));
    expect(second(kana.file)).toBe("2 slides · notes on 1 slide, 600 characters, about 2 min aloud");
  });
});
