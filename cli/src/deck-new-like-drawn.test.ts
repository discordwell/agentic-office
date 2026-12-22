// ao new <deck> --like <other deck>, the other's look drawn by hand on slides of the blank layout: each kind of slide
// it has is a layout of the new deck that draws what those slides draw, and cards, tables and footers written on one
// come in the other deck's own look, in any number. Read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterAll, beforeAll, describe, expect, test } from "vitest";
import { drawColor, effectiveRun, type DeckModel, type PieceModel, type SlideModel } from "@agentic-office/service/core/pml";
import { ao } from "./testing/deck-folder.ts";
import { BRASS, drawnDeck, LINEN, LOOM_WORDS, ROW, WINE } from "./testing/drawn-deck.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { freeFile, partTexts } from "./testing/like-deck.ts";

afterAll(removeCopies);

const EMU = 914_400;
const inch = (v: number): number => Math.round((v / EMU) * 100) / 100;
const every = (ps: readonly PieceModel[]): PieceModel[] => ps.flatMap((p) => [p, ...every(p.children)]);
const said = (p: PieceModel): string => (p.text?.paragraphs ?? []).flatMap((q) => q.runs.map((r) => ("text" in r ? r.text : ""))).join("");

/** Whether the piece draws its box in `rgb`, by the deck's own theme. */
function filled(deck: DeckModel, p: PieceModel, rgb: string): boolean {
  const [master] = deck.masters;
  if (typeof p.fill !== "object" || master === undefined || master.clrMap === null) return false;
  return drawColor(p.fill, { theme: master.theme.colors, map: master.clrMap }).rgb === rgb;
}

/** How the first run of the piece that says `words` is drawn: its face, size, colour and weight. */
function shown(deck: DeckModel, s: SlideModel, words: string): Readonly<Record<string, unknown>> | null {
  const find = (ps: readonly PieceModel[], path: readonly number[]): ReturnType<typeof shown> => {
    for (const [i, p] of ps.entries()) {
      const at = [...path, i];
      if (said(p).startsWith(words)) {
        const r = effectiveRun(deck, s, { piece: at }, 0, 0);
        return { face: r.face, sizePt: r.sizePt, rgb: r.color.rgb, bold: r.bold };
      }
      const inner = find(p.children, at);
      if (inner !== null) return inner;
    }
    return null;
  };
  return find(s.pieces, []);
}

async function made(): Promise<{ readonly file: string; readonly text: string }> {
  const from = written("Loom.pptx", drawnDeck());
  const file = freeFile("Hives.pptx");
  const r = await ao("new", file, "--like", from);
  expect(r).toMatchObject({ exit: 0 });
  return { file, text: r.text };
}
const slide = (file: string, name: string, text: string): void => writeFileSync(join(`${file}.ao`, "slides", name), text);

const HEADS = ["Feed", "Watch", "Split", "Shade", "Store", "Label"];
const cards = (n: number, text: string): string =>
  HEADS.slice(0, n)
    .map((h) => `  - heading: ${h}\n    text: ${text}\n`)
    .join("");
const row = (title: string, n: number, text = "Sugar water in the first cold week."): string =>
  `# slide · layout "Title and cards"\ntitle: ${title}\ncontent: pieces\n${cards(n, text)}`;

describe("a new deck like one whose look is drawn on its slides", () => {
  let [file, text, receipt] = ["", "", ""];
  let saved: ReturnType<typeof savedDeck>;
  beforeAll(async () => {
    ({ file, text } = await made());
    writeFileSync(join(`${file}.ao`, "deck.md"), readFileSync(join(`${file}.ao`, "deck.md"), "utf8").replace(/^footer:.*$/mu, "footer: Hill apiary"));
    slide(file, "01.md", '# slide · layout "Title slide"\ntitle: Nine hives by June\nsubtitle: The plan for spring\n');
    slide(file, "02.md", row("Two jobs a week", 2));
    slide(file, "03.md", row("Three jobs a week", 3));
    slide(file, "04.md", row("Five jobs a week", 5));
    slide(file, "05.md", '# slide · layout "Title and table"\ntitle: Honey by hive\ncontent: table\n  | Hive | Jars |\n  | Orchard | 31 |\n  | Hedge | 18 |\n');
    receipt = (await ao("save", file)).text;
    saved = savedDeck(file);
  }, 60_000);

  const at = (n: number): SlideModel => {
    expect(saved.deck.slides, receipt).toHaveLength(5);
    const s = saved.deck.slides[n - 1];
    if (s === undefined) throw new Error(`no slide ${n}`);
    return s;
  };
  const cardsOn = (n: number): PieceModel[] => every(at(n).pieces).filter((p) => filled(saved.deck, p, LINEN));

  test("names each kind of slide the other has as a layout, with the slides it stood on", () => {
    expect(text).toContain('"Title slide" (1, 5)');
    expect(text).toContain('"Title and cards" (3)');
    expect(text).toContain('"Title and table" (4)');
    expect(text).toContain('Its slides\' footer said "Wefting shed"');
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    for (const name of ["Title slide", "Title and cards", "Title and table"]) expect(theme).toContain(`- "${name}": title`);
  });

  test("holds none of the other's words in any part", () => {
    const parts = [...partTexts(file)];
    for (const word of LOOM_WORDS) expect(parts.filter(([, t]) => t.includes(word)).map(([n]) => n), word).toEqual([]);
  });

  test("draws the cover from its layout, and the slide's words in the look they had by hand", () => {
    expect(receipt).toMatch(new RegExp(`slides/01[^\\n]* title · [^\\n]*words FFFFFF on ${WINE}`, "u"));
    expect(at(1).pieces.map(said)).toEqual(["Nine hives by June", "The plan for spring"]);
    expect(shown(saved.deck, at(1), "Nine hives")).toEqual({ face: "Arial", sizePt: 44, rgb: "FFFFFF", bold: true });
    expect(shown(saved.deck, at(1), "The plan")).toMatchObject({ face: "Arial", sizePt: 20, rgb: LINEN });
  });

  test.each([
    [2, 2],
    [3, 3],
    [4, 5],
  ])("slide %i: %i cards are the other's own card, side by side over the row it had", (n, count) => {
    const boxes = cardsOn(n).map((p) => p.box).sort((a, b) => a.y - b.y || a.x - b.x);
    expect(boxes).toHaveLength(count);
    expect(every(at(n).pieces).filter((p) => filled(saved.deck, p, BRASS))).toHaveLength(count);
    expect([inch(boxes[0]?.x ?? 0), inch(boxes[0]?.y ?? 0)]).toEqual([ROW.left, ROW.y]);
    for (const b of boxes) expect(inch(b.x + b.w)).toBeLessThanOrEqual(ROW.right);
    for (const [i, b] of boxes.entries()) for (const c of boxes.slice(i + 1)) expect(b.x + b.w <= c.x || b.y + b.h <= c.y).toBe(true);
    for (const h of HEADS.slice(0, count)) expect(shown(saved.deck, at(n), h)).toMatchObject({ face: "Arial", rgb: BRASS, bold: true });
  });

  test("three cards keep the size the other's three had, words and box", () => {
    expect(cardsOn(3).map((p) => [inch(p.box.w), inch(p.box.h)])).toEqual([[3.8, 3], [3.8, 3], [3.8, 3]]);
    expect(shown(saved.deck, at(3), "Feed")).toMatchObject({ sizePt: 18 });
    expect(shown(saved.deck, at(3), "Sugar")).toMatchObject({ sizePt: 14, bold: false });
  });

  test("a footer too pale to read comes in a tint that reads, at its own place", () => {
    const foot = at(3).pieces.find((p) => p.placeholder?.type === "ftr");
    expect(foot === undefined ? null : said(foot)).toBe("Hill apiary");
    expect(foot === undefined ? null : [inch(foot.box.x), inch(foot.box.y)]).toEqual([0.7, 6.95]);
  });

  test("pale words the other deck's cards have are its look, and pale words of another colour are named", async () => {
    expect(receipt).toContain("slides/03");
    expect(receipt).not.toContain("hard to read");
    slide(file, "06.md", `${row("Two more jobs", 2)}text box · x 0.70 y 5.40 w 6.00 h 0.40 · words 9AAE8A on FFFFFF: Bring your own veil\n`);
    expect((await ao("save", file)).text).toMatch(/slides\/06[^\n]* text box: ⚑ these words are hard to read/u);
  });

  test("cards whose words no size of theirs holds are said not to fit", async () => {
    slide(file, "07.md", row("Everything at once", 6, "Feed them, watch the entrance, clear the grass and weigh each hive on the first dry day. ".repeat(5).trim()));
    const r = await ao("save", file);
    expect(r.text).toMatch(/^- slides\/07\.md line 3: [^\n]*Not written: the pieces need/mu);
  });
});
