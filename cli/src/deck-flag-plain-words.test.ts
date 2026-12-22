// A ⚑ of a look unlike the deck's others says what the piece has and what the others like it have, in words a reader
// of the slides would use: a dash where the other text boxes have no bullet, a size where the other titles are larger.
import { readFileSync } from "node:fs";
import { box, writePptx, type GPiece, type GRun, type GSlide } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { openedAsMade, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const THEME = {
  name: "Office",
  colors: {
    dk1: "000000",
    lt1: "FFFFFF",
    dk2: "44546A",
    lt2: "E7E6E6",
    accent1: "1F5C8A",
    accent2: "ED7D31",
    accent3: "A5A5A5",
    accent4: "FFC000",
    accent5: "5B9BD5",
    accent6: "70AD47",
    hlink: "0563C1",
    folHlink: "954F72",
  },
  major: "Constantia",
  minor: "Calibri",
} as const;

interface Odd {
  /** Its title's look. */
  readonly title?: Omit<GRun, "text">;
  /** Its content's look and alignment. */
  readonly content?: Omit<GRun, "text">;
  readonly align?: "ctr";
  /** Its text box's lines each start with this. */
  readonly bullet?: string;
}

const slide = (o: Odd, n: number): GSlide => {
  const text = (words: string, look: Omit<GRun, "text"> = {}): GRun => ({ text: words, ...look });
  const pieces: GPiece[] = [
    { kind: "shape", name: "Title 1", ph: { type: "title", idx: 0 }, body: { paras: [{ runs: [text(`Tow path ${n}`, o.title)] }] } },
    {
      kind: "shape",
      name: "Content 2",
      ph: { type: "obj", idx: 1 },
      body: {
        paras: [{ runs: [text("Two miles of path", o.content)], ...(o.align === undefined ? {} : { align: o.align }) }],
      },
    },
    {
      kind: "shape",
      name: "TextBox 3",
      textBox: true,
      box: box(0.92, 6.1, 6, 0.8),
      body: {
        paras: ["Mended in May", "Mended in June"].map((t) => ({
          runs: [text(t, { size: 14 })],
          ...(o.bullet === undefined ? {} : { bullet: { char: o.bullet } }),
        })),
      },
    },
  ];
  return { layout: "Title and Content", pieces };
};

/** The ⚑ lines of a look on each slide after the first four, which are alike. */
async function flags(...odd: readonly Odd[]): Promise<string[][]> {
  const slides = [{}, {}, {}, {}, ...odd].map((o, i) => slide(o, i + 1));
  const file = written(
    "Tow path.pptx",
    writePptx({ title: "Tow path", theme: THEME, sectionTitleSize: 40, slides, charts: [], media: [] }),
  );
  expect((await openedAsMade(file)).exit).toBe(0);
  return odd.map((_, i) =>
    readFileSync(slidePath(file, 5 + i), "utf8")
      .split("\n")
      .map((l) => l.trim())
      .filter((l) => /^⚑ .*(?:class|where the deck's)/u.test(l)),
  );
}

it("says what a piece has and what the deck's others like it have", async () => {
  const [dash, title, content] = await flags(
    { bullet: "–" },
    { title: { size: 20, font: "Candara" } },
    { content: { size: 12 }, align: "ctr" },
  );
  const box = `⚑ a "–" bullet where the deck's other text boxes have no bullet`;
  expect(dash).toEqual([box, box]);
  expect(title).toEqual([expect.stringMatching(/^⚑ 20 pt where the deck's titles are \d+ pt$/u)]);
  expect(content).toEqual([expect.stringMatching(/^⚑ 12 pt, centred, where the deck's body text is \d+ pt, left-aligned$/u)]);
});

it("names no other colour where two of the theme's draw the same", async () => {
  const [dk1, dk2] = await flags({ content: { color: { slot: "dk1" } } }, { content: { color: { slot: "dk2" } } });
  expect(dk1).toEqual([]);
  expect(dk2).toEqual(["⚑ in colour dk2 where the deck's body text is in colour tx1"]);
});
