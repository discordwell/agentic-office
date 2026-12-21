// A line added to a content placeholder looks like the lines beside it: what all of them state for their words, their
// size, colour and typeface and a weight the folder's lines leave unprinted, the new line states too; what they do not
// agree on is left to the layout. Bold the lines print as marks is theirs, and a new line has it where it is typed so.
import { readFileSync, writeFileSync } from "node:fs";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { effectiveRun, readDeck } from "@agentic-office/service/core/pml";
import { writePptx, type GRun } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const THEME = {
  name: "Office",
  colors: {
    dk1: "1C1C1C",
    lt1: "FFFFFF",
    dk2: "23404A",
    lt2: "EEEEEE",
    accent1: "2B6F5E",
    accent2: "C46A1B",
    accent3: "777777",
    accent4: "5A4B8A",
    accent5: "A33B3B",
    accent6: "3B7DA3",
    hlink: "0563C1",
    folHlink: "954F72",
  },
  major: "Cambria",
  minor: "Calibri",
} as const;

const LINES = ["Eelgrass beds mapped", "Shingle bank surveyed", "Slipway swept"];

/** A slide whose content lists the lines, each in its run's look, with `line` added last and saved: its words as drawn. */
async function added(looks: readonly Omit<GRun, "text">[], line: string): Promise<Record<string, unknown>> {
  const file = written(
    "Tidemill.pptx",
    writePptx({
      title: "Tidemill",
      theme: THEME,
      sectionTitleSize: 40,
      slides: [
        {
          layout: "Title and Content",
          pieces: [
            { kind: "shape", name: "Title 1", ph: { type: "title", idx: 0 }, body: { paras: [{ runs: [{ text: "Tidemill in June" }] }] } },
            {
              kind: "shape",
              name: "Content 2",
              ph: { type: "obj", idx: 1 },
              body: { paras: LINES.map((text, i) => ({ runs: [{ ...looks[i % looks.length], text }] })) },
            },
          ],
        },
      ],
      charts: [],
      media: [],
    }),
  );
  await ao("open", file);
  const path = slidePath(file, 1);
  const lines = readFileSync(path, "utf8").split("\n");
  const last = lines.findIndex((l) => l.includes("Slipway swept"));
  const next = lines.findIndex((l, i) => i > last && !l.trim().startsWith("⚑"));
  lines.splice(next, 0, `  • ${line}`);
  writeFileSync(path, lines.join("\n"));
  const save = await ao("save", file);
  expect(save.exit, save.text).toBe(0);
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const read = readDeck(opened.doc);
  const slide = read.ok ? read.model.slides[0] : undefined;
  if (!read.ok || slide === undefined) throw new Error("the deck does not read");
  const run = effectiveRun(read.model, slide, { piece: [1] }, LINES.length, 0);
  return { pt: run.sizePt, bold: run.bold, rgb: run.color.rgb, face: run.face };
}

const BROWN = { size: 16, color: { rgb: "7A3B12" }, font: "Georgia" } as const;

it("gives a new line the size, colour and typeface the lines beside it share", async () => {
  expect(await added([BROWN], "Mooring rings painted")).toEqual({ pt: 16, bold: false, rgb: "7A3B12", face: "Georgia" });
});

it("leaves to the layout what the lines beside it do not share", async () => {
  const green = { ...BROWN, color: { rgb: "1F5C2E" } } as const;
  expect(await added([BROWN, green], "Mooring rings painted")).toEqual({ pt: 16, bold: false, rgb: "1C1C1C", face: "Georgia" });
});

it.each([
  ["regular where it is typed with no mark", "Mooring rings painted", false],
  ["bold where it is typed bold", "**Mooring rings painted**", true],
])("writes a new line beside bold lines %s", async (_, line, bold) => {
  expect(await added([{ ...BROWN, bold: true }], line)).toEqual({ pt: 16, bold, rgb: "7A3B12", face: "Georgia" });
});
