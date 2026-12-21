// The receipt's line on a deleted slide's words names none that the kept slides show: a kept slide's title, which the
// properties' list of slide titles holds too, and the words of a chart on a kept slide. A word the saved file holds
// where no kept slide shows it, as in the document's title, is still named.
import { rmSync } from "node:fs";
import { box, writePptx, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const words = (name: string, y: number, text: string): GPiece => ({
  kind: "shape",
  name,
  textBox: true,
  box: box(0.8, y, 10, 0.8),
  body: { paras: [{ runs: [{ text, size: 20 }] }] },
});
const titled = (title: string, pieces: readonly GPiece[]): GSlide => ({
  layout: "Title Only",
  pieces: [
    {
      kind: "shape",
      name: "Title 1",
      ph: { type: "title", idx: 0 },
      body: { paras: [{ runs: [{ text: title }] }] },
    },
    ...pieces,
  ],
});

/**
 * Three slides, the second to delete. Its lines "Quarry Bank" and "Alder Quay" are also in the first slide's title
 * and in a series name of the first slide's chart; its own title is `second`.
 */
const lettings = (title: string, second: string): Uint8Array =>
  writePptx({
    title,
    theme: {
      name: "Office",
      colors: {
        dk1: "000000",
        lt1: "FFFFFF",
        dk2: "44546A",
        lt2: "E7E6E6",
        accent1: "4472C4",
        accent2: "ED7D31",
        accent3: "A5A5A5",
        accent4: "FFC000",
        accent5: "5B9BD5",
        accent6: "70AD47",
        hlink: "0563C1",
        folHlink: "954F72",
      },
      major: "Calibri Light",
      minor: "Calibri",
    },
    sectionTitleSize: 40,
    slides: [
      titled("Quarry Bank site survey", [
        { kind: "chart", name: "Chart 2", box: box(0.9, 1.8, 11, 4.8), chart: 0 },
      ]),
      titled(second, [
        words("Line 2", 2, "Quarry Bank"),
        words("Line 3", 3, "Alder Quay"),
        words("Line 4", 4, "The corner unit holds the lease"),
      ]),
      titled("Next steps", [words("Line 2", 2, "Write to the tenants in May")]),
    ],
    charts: [
      {
        title: "Lettings",
        categories: ["Spring", "Summer"],
        series: [
          { name: "Alder Quay", values: [12, 15] },
          { name: "Cinder Fold", values: [9, 11] },
        ],
      },
    ],
    media: [],
  });

/** The receipt's line on the deleted second slide. */
async function goneLine(bytes: Uint8Array): Promise<string | undefined> {
  const file = written("Lettings.pptx", bytes);
  await ao("open", file);
  rmSync(slidePath(file, 2));
  const save = await ao("save", file);
  return save.text.split("\n").find((l) => l.startsWith("Text of the deleted slide 2"));
}

it("names no word of a deleted slide that a kept slide's title or chart shows", async () => {
  expect(await goneLine(lettings("Lettings", "Private valuation"))).toBe(
    "Text of the deleted slide 2 still in the saved file: none, in any part.",
  );
});

it("still names a deleted slide's title that the document's title holds", async () => {
  expect(await goneLine(lettings("Private valuation", "Private valuation"))).toBe(
    'Text of the deleted slide 2 still in the saved file, to remove: "Private valuation" in /docProps/core.xml.',
  );
});
