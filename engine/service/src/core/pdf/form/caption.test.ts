// A several-line answer box set over its question's last line takes its label from that question, as on court forms
// whose answer boxes each start on their question's last printed line. The next question, hung under the box, is not
// its label, and the box's own question is not words "printed in the box".
import { describe, expect, test } from "vitest";
import { openObjects } from "../objects/index.ts";
import { buildPdf, streamBody, type BuildObject } from "../objects/testing/build.ts";
import { readPdf } from "../read/index.ts";
import { fakeEngineDoc, type TextRun } from "../read/testing/engine.ts";
import { countingAnchors } from "../read/testing/index.ts";
import { readForm } from "./read.ts";

// Display space, 9 pt text: question 7 on two lines, its box from 307 to 345 over the second; question 8 hung under
// that box, its box from 363 to 400 over its second line.
const RUNS: TextRun[] = [
  {
    text: "7. Names of all persons who are dependent on me for support, my relationship",
    x: 72,
    baseline: 300,
    size: 9,
  },
  {
    text: "with each person, and how much I contribute to their support.",
    x: 72,
    baseline: 311,
    size: 9,
  },
  {
    text: "8. Any debts or financial obligations (describe the amounts owed and to whom they are",
    x: 72,
    baseline: 356,
    size: 9,
  },
  { text: "payable):", x: 72, baseline: 367, size: 9 },
];
const box = (top: number, bottom: number): string => `${72} ${792 - bottom} ${540} ${792 - top}`;
const OBJECTS: BuildObject[] = [
  { num: 1, body: "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [10 0 R 11 0 R] >> >>" },
  { num: 2, body: "<< /Type /Pages /Kids [3 0 R] /Count 1 >>" },
  {
    num: 3,
    body: "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Annots [10 0 R 11 0 R] >>",
  },
  { num: 4, body: streamBody("", "") },
  {
    num: 10,
    body: `<< /FT /Tx /Ff 4096 /T (Dependents) /Subtype /Widget /P 3 0 R /Rect [${box(307, 345)}] >>`,
  },
  {
    num: 11,
    body: `<< /FT /Tx /Ff 4096 /T (Debts) /Subtype /Widget /P 3 0 R /Rect [${box(363, 400)}] >>`,
  },
];

describe("a several-line box over its question's last line", () => {
  test("is labelled by its own question, not the next one hung under it, and holds no printed words of its own", async () => {
    const opened = await openObjects(buildPdf(OBJECTS, "/Root 1 0 R"));
    if (!opened.ok) throw new Error(JSON.stringify(opened.refusal));
    const model = await readPdf(
      { doc: opened.doc, engine: fakeEngineDoc([{ runs: RUNS }]) },
      { anchors: countingAnchors(), form: readForm },
    );
    const label = (name: string) => model.form?.fields.find((f) => f.fullName === name)?.label;
    const seven = label("Dependents");
    const eight = label("Debts");
    expect(seven?.text?.startsWith("7. Names")).toBe(true);
    expect(seven?.hint).toBeNull();
    expect(eight?.text?.startsWith("8. Any debts")).toBe(true);
    expect(eight?.hint).toBeNull();
  });

  // Display space, 11 pt: boxes from x 39 to 571; question 7's second line flush left and cut by its box's top edge;
  // question 8 on one line set in by its number, its baseline just under its box's top edge and a few points under
  // question 7's box; a declaration hung under question 8's box.
  const SET_IN: TextRun[] = [
    {
      text: "7. Names of all persons who depend on me for support, my relationship",
      x: 74,
      baseline: 353,
      size: 11,
    },
    {
      text: "with each person, and how much I give to their support:",
      x: 38,
      baseline: 365.8,
      size: 11,
    },
    {
      text: "8. Any debts or financial obligations (the amounts and to whom):",
      x: 74,
      baseline: 470.5,
      size: 11,
    },
    {
      text: "Declaration: I declare under penalty of perjury that the above is true and that a false",
      x: 74,
      baseline: 586,
      size: 11,
    },
    { text: "statement may result in a dismissal of my claims.", x: 38, baseline: 598.7, size: 11 },
  ];
  const wide = (top: number, bottom: number): string => `39.4 ${792 - bottom} 571.3 ${792 - top}`;
  const SET_IN_OBJECTS = OBJECTS.map((o) =>
    o.num === 10
      ? {
          num: 10,
          body: `<< /FT /Tx /Ff 4096 /T (Dependents) /Subtype /Widget /P 3 0 R /Rect [${wide(362.7, 456.9)}] >>`,
        }
      : o.num === 11
        ? {
            num: 11,
            body: `<< /FT /Tx /Ff 4096 /T (Debts) /Subtype /Widget /P 3 0 R /Rect [${wide(468.2, 572.4)}] >>`,
          }
        : o,
  );

  test("is labelled by its one-line question set in by its number on the box's top edge, not the words hung under it", async () => {
    const opened = await openObjects(buildPdf(SET_IN_OBJECTS, "/Root 1 0 R"));
    if (!opened.ok) throw new Error(JSON.stringify(opened.refusal));
    const model = await readPdf(
      { doc: opened.doc, engine: fakeEngineDoc([{ runs: SET_IN }]) },
      { anchors: countingAnchors(), form: readForm },
    );
    const label = (name: string) => model.form?.fields.find((f) => f.fullName === name)?.label;
    expect(label("Dependents")?.text?.startsWith("7. Names")).toBe(true);
    expect(label("Debts")?.text?.startsWith("8. Any debts")).toBe(true);
  });
});
