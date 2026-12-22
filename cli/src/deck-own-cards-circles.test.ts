// Cards of a new deck made in the look of one whose cards are circles with a figure in each: a circle is a circle still
// where the new words are a line and not a figure, its words as small as they need to be to stand in it. Read from the
// saved file.
import { writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterAll, expect, test } from "vitest";
import { box, writePptx, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { effectiveRun, type PieceModel } from "@agentic-office/service/core/pml";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { freeFile } from "./testing/like-deck.ts";

afterAll(removeCopies);

const said = (p: PieceModel): string => (p.text?.paragraphs ?? []).flatMap((q) => q.runs.map((r) => ("text" in r ? r.text : ""))).join("");
const words = (text: string, y: number, size: number): GPiece => ({ kind: "shape", name: "Head", textBox: true, box: box(0.7, y, 10, 0.8), body: { paras: [{ runs: [{ text, size, bold: true, color: { rgb: "2B5EA7" } }] }] } });
const circle = (x: number, text: string, rgb: string): GPiece => ({
  kind: "shape",
  name: "Ring",
  geom: "ellipse",
  box: box(x, 2, 2.7, 2.7),
  fill: { rgb },
  body: { anchor: "ctr", paras: [{ align: "ctr", runs: [{ text, size: 40, bold: true, color: { rgb: "FFFFFF" } }] }] },
});
const slide = (...pieces: readonly GPiece[]): GSlide => ({ layout: "Blank", pieces });

const rings = (): Uint8Array =>
  writePptx({
    title: "Rings",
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
    slides: [slide(words("Cutting up a whole", 2.4, 44)), slide(words("Which is more?", 0.4, 28), circle(0.7, "1/2", "2E8B57"), circle(4.2, "1/3", "C8502D"), circle(7.7, "1/4", "7D5BA6"))],
  });

test("a circle that holds a line in place of a figure stays round, its words standing in it", async () => {
  const file = freeFile("Tides.pptx");
  expect(await ao("new", file, "--like", written("Rings.pptx", rings()))).toMatchObject({ exit: 0 });
  const heads = ["The sea comes in twice a day and goes out again twice", "The moon pulls the water up the beach as it passes over", "A boat in port waits for the water before it can leave"];
  writeFileSync(join(`${file}.ao`, "slides", "01.md"), `# slide · layout "Title and figures"\ntitle: Why the sea moves\ncontent: pieces\n${heads.map((h) => `  - heading: ${h}\n`).join("")}`);
  const receipt = await ao("save", file);
  const { deck } = savedDeck(file);
  const [made] = deck.slides;
  const at = (made?.pieces ?? []).flatMap((p, i) => (p.geometry === "ellipse" ? [{ p, path: [i] }] : p.children.flatMap((q, k) => (q.geometry === "ellipse" ? [{ p: q, path: [i, k] }] : []))));
  expect(at.map(({ p }) => said(p))).toEqual(heads);
  for (const { p, path } of at) {
    expect(Math.abs(p.box.w - p.box.h)).toBeLessThan(9_144);
    if (made !== undefined) expect(effectiveRun(deck, made, { piece: path }, 0, 0).sizePt).toBeGreaterThanOrEqual(14);
  }
  expect(receipt.text).not.toMatch(/its words fill|overflow/u);
});
