// Words a deck makes pale on purpose: the half of a comparison not under discussion, beside the one that is. deck.md
// names them as the deck's design and not among the words hard to read, and a deck made in its look names none of them.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, writePptx, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { freeFile } from "./testing/like-deck.ts";

afterEach(removeCopies);

const [LIT, DIM, LOST] = ["24303C", "A9B2BA", "D9C9A0"];
const words = (text: string, x: number, y: number, w: number, color: string, size = 20): GPiece => ({
  kind: "shape",
  name: "TextBox 4",
  textBox: true,
  box: box(x, y, w, 0.9),
  body: { paras: [{ runs: [{ text, size, color: { rgb: color } }] }] },
});

/** One half of a comparison: its name and what is said of it, all in one colour. */
const half = (x: number, name: string, about: string, color: string): GPiece[] => [words(name, x, 1.6, 5, color, 28), words(about, x, 2.8, 5, color)];
const slide = (...pieces: readonly GPiece[]): GSlide => ({ layout: "Blank", pieces });

function deck(...more: readonly GPiece[]): string {
  return written(
    "Ferry.pptx",
    writePptx({
      title: "Ferry",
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
        slide(words("Bridge or ferry", 0.9, 3, 9, LIT, 40)),
        slide(...half(0.9, "Bridge", "Open all year", LIT), ...half(7, "Ferry", "Stops for ice", DIM)),
        slide(...half(0.9, "Bridge", "Nine years to build", DIM), ...half(7, "Ferry", "Sails in spring", LIT), ...more),
      ],
    }),
  );
}
const about = (file: string): string[] => readFileSync(join(`${file}.ao`, "deck.md"), "utf8").split("\n").filter((l) => /hard to read|dimming/u.test(l));

it("names what a deck dims beside a piece like it as its design, and only the other pale words as hard to read", async () => {
  const file = deck(words("Prices of last winter", 0.9, 6, 3, LOST));
  await ao("open", file);
  expect(about(file)).toEqual([
    `The deck sets the piece a slide speaks of apart by dimming those like it: text boxes ${LIT}, the dimmed ones ${DIM}, on slides 2-3.`,
    expect.stringMatching(new RegExp(`^Words hard to read [^:]*: text boxes ${LOST} on FFFFFF \\([\\d.]+ to 1\\) on slide 3\\. `, "u")),
  ]);
});

it("names none of the other deck's own pale words in a deck made in its look, and the new ones", async () => {
  const file = freeFile("Tunnel.pptx");
  expect(await ao("new", file, "--like", deck())).toMatchObject({ exit: 0 });
  const layout = /^- "([^"]+)": /mu.exec(readFileSync(join(`${file}.ao`, "theme.md"), "utf8"))?.[1] ?? "";
  const line = (text: string, x: number, colour: string): string => `text box · x ${x}.00 y 5.20 w 4.00 h 0.60 · text 20 pt · words ${colour} on FFFFFF: ${text}`;
  const save = async (...lines: readonly string[]): Promise<string[]> => {
    writeFileSync(join(`${file}.ao`, "slides", "01.md"), [`# slide · layout "${layout}"`, ...lines].join("\n"));
    const r = await ao("save", file);
    expect(r.text).toContain("Saved");
    return about(file);
  };
  expect(await save(line("Dug from both ends", 1, LIT), line("Closed in floods", 7, DIM))).toEqual([]);
  expect(await save(line("Lit all night", 1, LIT), line("Shut at noon", 7, LOST))).toEqual([expect.stringContaining(`${LOST} on FFFFFF`)]);
});
