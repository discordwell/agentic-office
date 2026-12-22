// A new deck like one that weighs two ways side by side and says the same of each on every slide, the way it speaks of
// lit and the other dimmed: what it says of them is no part of its layouts, and new panels are lit and dimmed as its
// own are, by the tone of the one that is lit. Read from the saved file.
import { writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterAll, beforeAll, describe, expect, test } from "vitest";
import { box, writePptx, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { effectiveRun, type PieceModel } from "@agentic-office/service/core/pml";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { freeFile, partTexts } from "./testing/like-deck.ts";

afterAll(removeCopies);

const [INK, DIM, RUST, PALE] = ["26323A", "B4BBBF", "B5462F", "E3DED6"];
const text = (name: string, x: number, y: number, w: number, lines: readonly string[], size: number, rgb: string): GPiece => ({
  kind: "shape",
  name,
  textBox: true,
  box: box(x, y, w, lines.length > 1 ? 2.4 : 0.6),
  body: { paras: lines.map((t) => ({ runs: [{ text: t, size, color: { rgb } }], ...(lines.length > 1 ? { bullet: { char: "•" } } : {}) })) },
});
const WAYS = [
  { mark: "A", head: "Barge again", lines: ["Carries forty crates", "Stops when the lock is shut"] },
  { mark: "B", head: "Carts by road", lines: ["Leave at any hour", "Two drivers a day"] },
] as const;

/** One of the two ways at its side of the slide, lit or dimmed. */
const way = (k: 0 | 1, lit: boolean): GPiece[] => {
  const [x, { mark, head, lines }] = [0.8 + 6.2 * k, WAYS[k]];
  const ink = lit ? INK : DIM;
  return [
    { kind: "shape", name: "Mark", geom: "ellipse", box: box(x, 1.9, 0.55, 0.55), fill: { rgb: lit ? RUST : PALE }, body: { anchor: "ctr", paras: [{ align: "ctr", runs: [{ text: mark, size: 18, bold: true, color: { rgb: lit ? "FFFFFF" : DIM } }] }] } },
    text("Way", x + 0.75, 1.88, 4.7, [head], 24, ink),
    text("Said", x, 2.8, 5.5, lines, 20, ink),
  ];
};
const page = (title: string, ...pieces: readonly GPiece[]): GSlide => ({ layout: "Blank", pieces: [text("Head", 0.8, 0.5, 11.7, [title], 30, INK), ...pieces] });

const weighed = (): Uint8Array =>
  writePptx({
    title: "Crates",
    theme: {
      name: "Office",
      colors: {
        ...{ dk1: "000000", lt1: "FFFFFF", dk2: "44546A", lt2: "E7E6E6", accent1: "4472C4", accent2: "ED7D31" },
        ...{ accent3: "A5A5A5", accent4: "FFC000", accent5: "5B9BD5", accent6: "70AD47", hlink: "0563C1", folHlink: "954F72" },
      },
      major: "Calibri",
      minor: "Calibri",
    },
    sectionTitleSize: 40,
    charts: [],
    media: [],
    slides: [
      { layout: "Blank", pieces: [text("Head", 0.9, 2.6, 11, ["Barge or cart for the crates"], 46, INK)] },
      page("The barge is what we know", ...way(0, true), ...way(1, false)),
      page("Carts go when we like", ...way(0, false), ...way(1, true)),
      page("The yard asks for carts", ...way(0, false), ...way(1, true)),
    ],
  });

const every = (ps: readonly PieceModel[], path: readonly number[] = []): { readonly p: PieceModel; readonly path: readonly number[] }[] =>
  ps.flatMap((p, i) => [{ p, path: [...path, i] }, ...every(p.children, [...path, i])]);
const said = (p: PieceModel): string => (p.text?.paragraphs ?? []).flatMap((q) => q.runs.map((r) => ("text" in r ? r.text : ""))).join("");

describe("a new deck like one that dims the way it does not speak of", () => {
  let [file, told] = ["", ""];
  let saved: ReturnType<typeof savedDeck>;
  const panels = (tones: readonly string[]): string =>
    `content: pieces\n${["Green", "Yard"].map((h, i) => `  - heading: ${h}\n    text: Room for forty stalls\n${tones[i] === "" ? "" : `    tone: ${tones[i] ?? ""}\n`}`).join("")}`;
  beforeAll(async () => {
    file = freeFile("Market.pptx");
    const made = await ao("new", file, "--like", written("Crates.pptx", weighed()));
    expect(made).toMatchObject({ exit: 0 });
    told = made.text;
    [["", ""], ["", "accent"], ["accent", ""]].forEach((tones, i) => writeFileSync(join(`${file}.ao`, "slides", `0${i + 1}.md`), `# slide · layout "Title and two panels"\ntitle: Where the market goes\n${panels(tones)}`));
    expect(await ao("save", file)).toMatchObject({ exit: 0 });
    saved = savedDeck(file);
  }, 60_000);

  /** The colour each heading is drawn in on slide `i`. */
  const inks = (i: number): string[] => {
    const slide = saved.deck.slides[i];
    return slide === undefined ? [] : ["Green", "Yard"].map((h) => {
      const at = every(slide.pieces).find(({ p }) => said(p) === h);
      return at === undefined ? "" : effectiveRun(saved.deck, slide, { piece: at.path }, 0, 0).color.rgb;
    });
  };

  test("holds none of what the other says of the two ways, and names their kind of slide", () => {
    const parts = [...partTexts(file)];
    for (const old of WAYS.flatMap((w) => [w.head, ...w.lines])) expect(parts.filter(([, t]) => t.includes(old)).map(([n]) => n), old).toEqual([]);
    expect(told).toContain('"Title and two panels" (2, 3, 4)');
    expect(told).toContain('On "Title and two panels" it lights the one a slide is about and dims the rest: `tone: accent` on that one does the same here');
  });

  test("lights every panel with no tone, and dims the others beside the one with it", () => {
    expect([0, 1, 2].map(inks)).toEqual([[INK, INK], [DIM, INK], [INK, DIM]]);
  });
});
