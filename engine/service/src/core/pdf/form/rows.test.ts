// A table whose rows each stack two boxes in one column (a start and an end date) counts its rows by the column beside
// it, so the second date of row 1 is "row 1", not "row 2".
import { describe, expect, test } from "vitest";
import { openObjects } from "../objects/index.ts";
import { buildPdf, streamBody, type BuildObject } from "../objects/testing/build.ts";
import { readPdf } from "../read/index.ts";
import { fakeEngineDoc, type TextRun } from "../read/testing/engine.ts";
import { countingAnchors } from "../read/testing/index.ts";
import { readForm } from "./read.ts";

// Display space: headers at 100; three rows from 110, each 24 points tall; column (a) holds two 12-point boxes a row.
const RUNS: TextRun[] = [
  { text: "(a) Dates", x: 72, baseline: 100 },
  { text: "(b) Code", x: 200, baseline: 100 },
];
const box = (x0: number, top: number, x1: number, bottom: number): string =>
  `${x0} ${792 - bottom} ${x1} ${792 - top}`;
const widgets: { name: string; rect: string }[] = [0, 1, 2].flatMap((r) => [
  { name: `Start${r + 1}`, rect: box(72, 110 + 24 * r, 160, 122 + 24 * r) },
  { name: `End${r + 1}`, rect: box(72, 122 + 24 * r, 160, 134 + 24 * r) },
  { name: `Code${r + 1}`, rect: box(200, 110 + 24 * r, 260, 134 + 24 * r) },
]);
const OBJECTS: BuildObject[] = [
  {
    num: 1,
    body: `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [${widgets.map((_, i) => `${10 + i} 0 R`).join(" ")}] >> >>`,
  },
  { num: 2, body: "<< /Type /Pages /Kids [3 0 R] /Count 1 >>" },
  {
    num: 3,
    body: `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Annots [${widgets.map((_, i) => `${10 + i} 0 R`).join(" ")}] >>`,
  },
  { num: 4, body: streamBody("", "") },
  ...widgets.map((w, i) => ({
    num: 10 + i,
    body: `<< /FT /Tx /T (${w.name}) /Subtype /Widget /P 3 0 R /Rect [${w.rect}] >>`,
  })),
];

describe("a table that stacks two boxes a row in one column", () => {
  test("counts each box's row by the column beside it", async () => {
    const opened = await openObjects(buildPdf(OBJECTS, "/Root 1 0 R"));
    if (!opened.ok) throw new Error(JSON.stringify(opened.refusal));
    const model = await readPdf(
      { doc: opened.doc, engine: fakeEngineDoc([{ runs: RUNS }]) },
      { anchors: countingAnchors(), form: readForm },
    );
    const label = (name: string): string =>
      model.form?.fields.find((f) => f.fullName === name)?.label.text ?? "";
    expect(
      [label("Start1"), label("End1"), label("Start2"), label("End3")].map(
        (l) => l.split(" · ")[0],
      ),
    ).toEqual(["row 1", "row 1", "row 2", "row 3"]);
  });
});
