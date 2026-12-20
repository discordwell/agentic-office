// A chart's `number format:` line deleted takes the format off: the save writes General on the chart's values, says
// so, and the line does not come back. A line changed to another code still writes that code.
import { readFileSync, writeFileSync } from "node:fs";
import { box, writePptx } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { chartXmlOf } from "./testing/chart-xml.ts";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const hauls = (): Uint8Array =>
  writePptx({
    title: "Marlpit loads",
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
      {
        layout: "Title Only",
        pieces: [
          {
            kind: "shape",
            name: "Title 1",
            ph: { type: "title", idx: 0 },
            body: { paras: [{ runs: [{ text: "Marlpit loads" }] }] },
          },
          { kind: "chart", name: "Chart 2", box: box(0.9, 1.8, 11, 4.8), chart: 0 },
        ],
      },
    ],
    charts: [
      {
        title: "Loads hauled",
        categories: ["North pit", "East pit", "West pit"],
        series: [{ name: "Loads", values: [4125, 1800, 706] }],
      },
    ],
    media: [],
  });

/** The slide's file with `edit` applied, saved: the receipt, and the folder's file after it. */
async function saved(file: string, edit: (text: string) => string): Promise<{ out: string; now: string }> {
  const path = slidePath(file, 1);
  writeFileSync(path, edit(readFileSync(path, "utf8")));
  const out = (await ao("save", file)).text;
  return { out, now: readFileSync(path, "utf8") };
}

const codes = (file: string): string[] =>
  [...chartXmlOf(file).matchAll(/formatCode="([^"]*)"|<c:formatCode>([^<]*)<\/c:formatCode>/gu)].map(
    (m) => m[1] ?? m[2] ?? "",
  );

it("takes a chart's number format off when its line is deleted", async () => {
  const file = written("Marlpit loads.pptx", hauls());
  await ao("open", file);
  const set = await saved(file, (t) => t.replace(/^( *)series "Loads": /mu, "$1number format: #,##0.00\n$1series \"Loads\": "));
  expect(set.now).toMatch(/^ *number format: #,##0\.00$/mu);
  expect(codes(file)).toContain("#,##0.00");
  const gone = await saved(file, (t) => t.replace(/^ *number format: #,##0\.00\n/mu, ""));
  expect(gone.out).not.toContain("Nothing to write");
  expect(gone.out).toMatch(/number format set to General/u);
  expect(gone.now).not.toMatch(/number format:/u);
  expect(codes(file)).not.toContain("#,##0.00");
});

it("still writes a number format line changed to another code", async () => {
  const file = written("Marlpit tenths.pptx", hauls());
  await ao("open", file);
  await saved(file, (t) => t.replace(/^( *)series "Loads": /mu, "$1number format: #,##0.00\n$1series \"Loads\": "));
  const changed = await saved(file, (t) => t.replace("number format: #,##0.00", "number format: #,##0"));
  expect(changed.out).toMatch(/number format set to #,##0\b/u);
  expect(codes(file)).toContain("#,##0");
});
