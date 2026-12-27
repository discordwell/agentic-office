// A button's printed words set on two lines beside it read line by line: a filing status printed as "Married
// Filing" over "Jointly ($15,300)", the second line starting a point to the left, reads "Married Filing Jointly
// ($15,300)", so a choice typed as printed matches it.
import { describe, expect, test } from "vitest";
import { openObjects } from "../objects/index.ts";
import { buildPdf, streamBody, type BuildObject } from "../objects/testing/build.ts";
import { readPdf } from "../read/index.ts";
import { fakeEngineDoc, type TextRun } from "../read/testing/engine.ts";
import { countingAnchors } from "../read/testing/index.ts";
import { readForm } from "./read.ts";

// Display space: two buttons from 238 to 254, each with its words on two 7 pt lines at baselines 245 and 253.
const RUNS: TextRun[] = [
  { text: "Single", x: 152, baseline: 245, size: 7 },
  { text: "($7,650)", x: 151.5, baseline: 253, size: 7 },
  { text: "Married Filing", x: 217, baseline: 245, size: 7 },
  { text: "Jointly ($15,300)", x: 216.5, baseline: 253, size: 7 },
];
const widget = (num: number, x0: number, state: string): BuildObject => ({
  num,
  body: `<< /Subtype /Widget /Parent 10 0 R /P 3 0 R /Rect [${x0} 538 ${x0 + 18} 554] /AS /Off /AP << /N << /${state} 20 0 R /Off 20 0 R >> >> >>`,
});
const OBJECTS: BuildObject[] = [
  { num: 1, body: "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [10 0 R] >> >>" },
  { num: 2, body: "<< /Type /Pages /Kids [3 0 R] /Count 1 >>" },
  {
    num: 3,
    body: "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Annots [11 0 R 12 0 R] >>",
  },
  { num: 4, body: streamBody("", "") },
  { num: 10, body: "<< /FT /Btn /Ff 49152 /T (Status) /V /Off /Kids [11 0 R 12 0 R] >>" },
  widget(11, 131, "Single"),
  widget(12, 196, "Joint"),
  { num: 20, body: streamBody("/Type /XObject /Subtype /Form /BBox [0 0 18 16]", "") },
];

describe("a button's words on two lines", () => {
  test("read line by line, as printed", async () => {
    const opened = await openObjects(buildPdf(OBJECTS, "/Root 1 0 R"));
    if (!opened.ok) throw new Error(JSON.stringify(opened.refusal));
    const model = await readPdf(
      { doc: opened.doc, engine: fakeEngineDoc([{ runs: RUNS }]) },
      { anchors: countingAnchors(), form: readForm },
    );
    const status = model.form?.fields.find((f) => f.fullName === "Status");
    expect(status?.choices.map((c) => c.shown)).toEqual([
      "Single ($7,650)",
      "Married Filing Jointly ($15,300)",
    ]);
  });
});

describe("the letters of two boxes under one question", () => {
  const box = (num: number, name: string, kind: string, x0: number, x1: number): BuildObject => ({
    num,
    body: `<< /FT /${kind} /T (${name}) /Subtype /Widget /P 3 0 R /Rect [${x0} 540 ${x1} 552] >>`,
  });
  const FORM = (dateEnds: number): BuildObject[] => [
    { num: 1, body: "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [11 0 R 12 0 R 13 0 R 14 0 R] >> >>" },
    ...OBJECTS.slice(1, 2),
    { num: 3, body: "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Annots [11 0 R 12 0 R 13 0 R 14 0 R] >>" },
    { num: 4, body: streamBody("", "") },
    box(11, "h", "Btn", 54, 64),
    box(12, "m", "Btn", 80, 90),
    box(13, "born", "Tx", 128, dateEnds),
    box(14, "from", "Tx", 303, 543),
  ];
  const runs: TextRun[] = [
    { text: "Sex", x: 54, baseline: 238, size: 7 },
    { text: "Born on (day/month/year)", x: 129, baseline: 238, size: 7 },
    { text: "Comes from", x: 304, baseline: 238, size: 7 },
    { text: "H", x: 66, baseline: 249, size: 9.5 },
    { text: "M", x: 92, baseline: 249, size: 9.5 },
  ];

  test("name those boxes with it, and no field after them, however near the field before it ends", async () => {
    for (const ends of [183, 294]) {
      const opened = await openObjects(buildPdf(FORM(ends), "/Root 1 0 R"));
      if (!opened.ok) throw new Error(JSON.stringify(opened.refusal));
      const model = await readPdf({ doc: opened.doc, engine: fakeEngineDoc([{ runs }]) }, { anchors: countingAnchors(), form: readForm });
      expect(model.form?.fields.map((f) => f.label.text)).toEqual(["Sex: H", "Sex: M", "Born on (day/month/year)", "Comes from"]);
    }
  });
});
