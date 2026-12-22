// A deck made by writing another over a copy of an old one: before it closes, and before the turn ends, what is still
// the old deck's is named once, each with its place and the line that changes it. A deck brought up to date, cut down
// or put into another language is the same deck, and nothing is said of it.
import { copyFileSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { bridgeDeck, CONTACT, CREDIT, GERMAN, NOTE, PIER, READING_ROOM, reworded } from "./testing/bridge-deck.ts";
import { slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { bandPng } from "./testing/png.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

let data = "";
beforeEach(() => {
  data = mkdtempSync(join(tmpdir(), "ao-left-of-old-"));
});
afterEach(() => {
  rmSync(data, { recursive: true, force: true });
  removeCopies();
});
const ao = (...args: string[]): Promise<{ exit: number; text: string }> =>
  runAo(args, { PATH: "", CLAUDE_CODE_SESSION_ID: "left-of-old", AO_DATA: data });

/** The reading room's words but for the lines of the old deck `kept`. */
const but = (...kept: readonly string[]): Readonly<Record<string, string>> =>
  Object.fromEntries(Object.entries(READING_ROOM).filter(([line]) => !kept.includes(line)));

/** The old deck, open, its lines reworded and `then` done, saved. */
async function made(words: Readonly<Record<string, string>>, then: (file: string) => void = () => {}, bytes = bridgeDeck()): Promise<{ readonly file: string; readonly receipt: string }> {
  const file = written("Bridge.pptx", bytes);
  await ao("open", file);
  reworded(file, words);
  then(file);
  const saved = await ao("save", file);
  expect(saved, saved.text).toMatchObject({ exit: 0 });
  return { file, receipt: saved.text };
}
/** Slide n's lines without the one `find` matches and those under it. */
const without = (file: string, n: number, find: RegExp): void => {
  const path = slidePath(file, n);
  const lines = readFileSync(path, "utf8").split("\n");
  const at = lines.findIndex((l) => find.test(l));
  const end = lines.findIndex((l, i) => i > at && !/^\s/u.test(l));
  writeFileSync(path, [...lines.slice(0, at), ...lines.slice(end < 0 ? lines.length : end)].join("\n"));
};
const noImages = (file: string): void => {
  without(file, 2, /^\{\w+\} picture /u);
  without(file, 4, /^\{\w+\} chart/u);
};
/** What a close hands over, a fault a line, the slide files by their number alone. */
const handed = async (file: string): Promise<string[]> =>
  (await ao("close", file)).text.split("\n").flatMap((l) => (l.startsWith("- ") ? [l.slice(2).replace(/slides\/(\d\d)-[a-z0-9]+\.md/gu, "$1.md")] : []));

const OLD = "the deck this one was made from";

describe("a deck about something else written over an old one", () => {
  it("has each line that names the old deck's people, dates or contacts named once, with its place", async () => {
    const { file } = await made(but(CREDIT, CONTACT), noImages);
    expect(await handed(file)).toEqual([
      `slide 1, "${CREDIT}": words of ${OLD}. Write this deck's own in 01.md line 3, or delete the line.`,
      `slide 6, "${CONTACT}": words of ${OLD}. Write this deck's own in 06.md line 3, or delete the line.`,
    ]);
    expect(await ao("close", file)).toMatchObject({ exit: 0 });
  });

  it("has a sum the save printed wrong named beside the old deck's lines", async () => {
    const { file, receipt } = await made({ ...but(CREDIT), "Some 844 people cross it on a market day": "A term: 17 books × 30 = 501 books" }, noImages);
    const sum = "17 books × 30 makes 510, not 501";
    expect(receipt).toContain(sum);
    expect(await handed(file)).toEqual([expect.stringContaining(sum), expect.stringContaining(CREDIT)]);
  });

  it("has a table whose cells are the old ones named once, by how many they are", async () => {
    const { file } = await made(but("New deck", "£62,000", "£140,000"), noImages);
    expect(await handed(file)).toEqual([
      `slide 7, the table's 2 cells with "£62,000" first: words and figures of ${OLD}. Write this deck's own from 07.md line 6 on, or delete the rows.`,
    ]);
  });

  it("has the old notes, pictures, charts and title named, each kind in one line", async () => {
    const { file } = await made(but(NOTE, PIER, "The Brackwold footbridge"), (f) => {
      const path = slidePath(f, 1);
      writeFileSync(path, readFileSync(path, "utf8").replace("The Brackwold footbridge", "A reading room for Alder Road School"));
    });
    expect(await handed(file)).toEqual([
      `the speaker notes of slide 2, "${NOTE}": words of ${OLD}. Write what this deck's speaker says in 02.md line 9, or delete the line.`,
      `the picture on slide 2 ("${PIER}"): still of ${OLD}. Where it is not this deck's too, end 02.md line 6 with \`: photo.png\`, a file beside the deck, or delete the line.`,
      `the chart on slide 4: still of ${OLD}. Write this deck's own figures in 04.md line 3, or delete the line.`,
      `the file's title, "The Brackwold footbridge": the title of ${OLD}. Write this deck's on deck.md line 6.`,
    ]);
  });

  it("has the file's author named where the old slides name that person and the new ones do not", async () => {
    const by = (author: string): Uint8Array =>
      partsRewritten(bridgeDeck(), () => ["/docProps/core.xml" as PartName], (xml) => xml.replace("ao deck generator", author));
    const { file } = await made(READING_ROOM, noImages, by("Ilka Dormund"));
    expect(await handed(file)).toEqual([
      `the file's author, "Ilka Dormund": named on the slides of ${OLD}, and nowhere in this one. Write this deck's on deck.md line 7, or nothing after its colon.`,
    ]);
    const { file: own } = await made(READING_ROOM, noImages, by("Bettina Roske"));
    expect(await handed(own)).toEqual([]);
  });

  it("has a slide nobody touched named as one, not line by line", async () => {
    const { file } = await made(but("Work starts in September 2027", "What the parish decides", "Ilka Dormund asks for the new span"), noImages);
    expect(await handed(file)).toEqual([
      `slide 5, "What the parish decides": still a slide of ${OLD}, no word of it changed. Write this deck's own words in 05.md, or delete the file, which deletes the slide.`,
    ]);
  });

  it("has a new picture under the old one's description named by that description", async () => {
    const { file } = await made(but(PIER), (f) => {
      without(f, 4, /^\{\w+\} chart/u);
      writeFileSync(join(dirname(f), "shelves.png"), bandPng(300, 200, 0, 200));
      const path = slidePath(f, 2);
      writeFileSync(path, readFileSync(path, "utf8").replace(/^(\{\w+\} picture [^\n]*)$/mu, "$1: shelves.png"));
    });
    expect(await handed(file)).toEqual([
      `slide 2, the new picture's description "${PIER}": the one the picture before it had in ${OLD}. Write what this one shows on 02.md line 8.`,
    ]);
  });

  it("says nothing where every line, note, picture and the title are its own", async () => {
    const { file } = await made(READING_ROOM, noImages);
    expect(await ao("close", file)).toMatchObject({ exit: 0 });
  });

  it("says nothing of a line that another file the session opened holds too", async () => {
    const other = written("Clerk.pptx", smallDeck("Clerk", [{ layout: "Title Only", pieces: [titleOf("Who to ask"), boxOf("Ask", 2, CONTACT)] }]));
    await ao("open", other);
    const { file } = await made(but(CREDIT, CONTACT), noImages);
    expect(await handed(file)).toEqual([expect.stringContaining(CREDIT)]);
  });
});

describe("the same deck changed", () => {
  it("is no deck about something else where its figures, dates and some of its lines are new", async () => {
    const { file } = await made({
      "844 people": "901 people",
      "35 mm": "41 mm",
      "12 June 2027": "9 June 2028",
      "September 2027": "September 2028",
      "Three ways to mend it": "Two ways are left",
      "Prop the north pier for £18,000": "Propping is ruled out by the engineer",
    });
    expect(await ao("close", file)).toMatchObject({ exit: 0 });
  });

  it("is none where half of its slides are gone", async () => {
    const { file } = await made({}, (f) => {
      for (const n of [3, 5, 6]) rmSync(slidePath(f, n));
    });
    expect(await ao("close", file)).toMatchObject({ exit: 0 });
  });

  it("is none in another language", async () => {
    const { file } = await made(GERMAN);
    expect(await ao("close", file)).toMatchObject({ exit: 0 });
  });
});

describe("the old deck written over", () => {
  const OVER = /is about something else now/u;

  it("is said once, with what brings it back beside the new one", async () => {
    const { file, receipt } = await made(READING_ROOM, noImages);
    expect(receipt).toContain(
      'Bridge.pptx is about something else now, and no file beside it is the deck it was. If that deck is to stay: cp "Bridge.pptx" "<new name>.pptx", then ao undo "Bridge.pptx", and go on in the new file.',
    );
    reworded(file, { "Where it could go": "Three rooms to choose from" });
    expect((await ao("save", file)).text).not.toMatch(OVER);
  });

  it("is not said where the old deck stands beside its copy", async () => {
    const old = written("Bridge.pptx", bridgeDeck());
    const file = join(dirname(old), "Reading.pptx");
    copyFileSync(old, file);
    await ao("open", file);
    reworded(file, READING_ROOM);
    noImages(file);
    expect((await ao("save", file)).text).not.toMatch(OVER);
    expect(readdirSync(dirname(old))).toContain("Bridge.pptx");
  });
});
