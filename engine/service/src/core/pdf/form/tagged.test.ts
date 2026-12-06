// The label finder's sources that a table's shape and a tag tree give: an option column's grid label, a Lbl, a table
// cell's text and /Alt from the structure tree, a tagged section, and a lone box's ruled cell.
import { describe, expect, test } from "vitest";
import type { EngineDoc } from "@agentic-office/contracts";
import { openObjects } from "../objects/index.ts";
import { buildPdf, streamBody, type BuildObject } from "../objects/testing/build.ts";
import { readPdf, type PdfModel } from "../read/index.ts";
import { fakeEngineDoc, pathObject, type TextRun } from "../read/testing/engine.ts";
import { countingAnchors } from "../read/testing/index.ts";
import { readForm } from "./read.ts";

const widget = (r: string): string => `/Subtype /Widget /P 3 0 R /Rect [${r}]`;
// Display rows [x0, top, x1, bottom] as a widget's PDF /Rect on a 792 pt page.
const rect = (x0: number, top: number, x1: number, bottom: number): string =>
  `${x0} ${792 - bottom} ${x1} ${792 - top}`;

async function modelOf(objects: readonly BuildObject[], engine: EngineDoc): Promise<PdfModel> {
  const opened = await openObjects(buildPdf(objects, "/Root 1 0 R"));
  if (!opened.ok) throw new Error(JSON.stringify(opened.refusal));
  return readPdf({ doc: opened.doc, engine }, { anchors: countingAnchors(), form: readForm });
}

describe("an option column of a table", () => {
  // Rows 24 pt apart, boxes 9 pt high: farther apart than 1.5 box heights, as a table sets its option buttons.
  const tops = [130, 154, 178];
  const fields: BuildObject[] = tops.flatMap((top, i) => [
    {
      num: 10 + 2 * i,
      body: `<< /FT /Btn /T (Yes${i + 1}) ${widget(rect(300, top, 309, top + 9))} >>`,
    },
    {
      num: 11 + 2 * i,
      body: `<< /FT /Btn /T (No${i + 1}) ${widget(rect(340, top, 349, top + 9))} >>`,
    },
  ]);
  const refs = fields.map((f) => `${f.num} 0 R`).join(" ");
  const objects: BuildObject[] = [
    { num: 1, body: `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [${refs}] >> >>` },
    { num: 2, body: "<< /Type /Pages /Kids [3 0 R] /Count 1 >>" },
    {
      num: 3,
      body: `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Annots [${refs}] >>`,
    },
    { num: 4, body: streamBody("", "") },
    ...fields,
  ];

  test("a row's Yes or No answers its column's question, named by the column's item", async () => {
    const runs: TextRun[] = [
      { text: "(d) Was the care provider", x: 295, baseline: 70, size: 7 },
      { text: "your household employee?", x: 295, baseline: 78, size: 7 },
      ...tops.flatMap((top) => [
        { text: "Yes", x: 312, baseline: top + 8, size: 7 },
        { text: "No", x: 352, baseline: top + 8, size: 7 },
      ]),
    ];
    const m = await modelOf(objects, fakeEngineDoc([{ runs }]));
    const label = (n: string): [string | null, string] | undefined => {
      const l = m.form?.fields.find((f) => f.fullName === n)?.label;
      return l === undefined ? undefined : [l.text, l.source];
    };
    expect([label("No2"), label("Yes3")]).toEqual([
      ["row 2 · (d) No", "grid"],
      ["row 3 · (d) Yes", "grid"],
    ]);
  });
});

describe("a tagged form and a ruled cell", () => {
  const box = (num: number, name: string, r: string): BuildObject => ({
    num,
    body: `<< /FT /Tx /T (${name}) ${widget(r)} >>`,
  });
  const objr = (n: number): string => `<< /Type /OBJR /Obj ${n} 0 R >>`;
  const objects: BuildObject[] = [
    {
      num: 1,
      body: "<< /Type /Catalog /Pages 2 0 R /StructTreeRoot 50 0 R /AcroForm << /Fields [10 0 R 11 0 R 12 0 R 13 0 R] >> >>",
    },
    { num: 2, body: "<< /Type /Pages /Kids [3 0 R] /Count 1 >>" },
    {
      num: 3,
      body: "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Annots [10 0 R 11 0 R 12 0 R 13 0 R] >>",
    },
    { num: 4, body: streamBody("", "") },
    box(10, "Name", rect(150, 90, 300, 104)),
    box(11, "Phone", rect(150, 130, 300, 144)),
    box(12, "Signed", rect(150, 170, 300, 184)),
    box(13, "Notes", rect(150, 320, 320, 350)),
    // A Sect whose H1 names it: a Form element with a Lbl sibling, one alone in a TD with its text, one with /Alt.
    { num: 50, body: "<< /Type /StructTreeRoot /K [51 0 R] >>" },
    { num: 51, body: "<< /S /Sect /Pg 3 0 R /K [52 0 R 53 0 R 56 0 R 59 0 R] >>" },
    { num: 52, body: "<< /S /H1 /K 0 >>" },
    { num: 53, body: "<< /S /Div /K [54 0 R 55 0 R] >>" },
    { num: 54, body: "<< /S /Lbl /K 1 >>" },
    { num: 55, body: `<< /S /Form /K ${objr(10)} >>` },
    { num: 56, body: "<< /S /Table /K [57 0 R] >>" },
    { num: 57, body: "<< /S /TR /K [58 0 R] >>" },
    { num: 58, body: "<< /S /TD /K [2 60 0 R] >>" },
    { num: 60, body: `<< /S /Form /K ${objr(11)} >>` },
    { num: 59, body: `<< /S /Form /Alt (Date signed) /K ${objr(12)} >>` },
  ];
  // A run's obj, 100 and up, is the marked-content id it is set in.
  const runs: TextRun[] = [
    { text: "Applicant", x: 72, baseline: 70, obj: 100 },
    { text: "Full name", x: 72, baseline: 101, obj: 101 },
    { text: "Phone number", x: 72, baseline: 141, obj: 102 },
    { text: "Notes", x: 72, baseline: 312 },
  ];
  const engine = (): EngineDoc => {
    const base = fakeEngineDoc([
      {
        runs,
        objects: [pathObject(0, { x0: 70, top: 300, x1: 330, bottom: 360 }, null, "#000000")],
      },
    ]);
    return {
      ...base,
      chars: async (page) =>
        (await base.chars(page)).map((c) => ({ ...c, mcid: c.obj >= 100 ? c.obj - 100 : -1 })),
    };
  };

  test("a Lbl, a cell's text and /Alt name the tagged boxes, H1 its section; a lone box takes its ruled cell's text", async () => {
    const m = await modelOf(objects, engine());
    const labels = Object.fromEntries(
      (m.form?.fields ?? []).map((f) => [f.fullName, [f.label.text, f.label.source]]),
    );
    expect(labels).toEqual({
      Name: ["Full name", "tag"],
      Phone: ["Phone number", "tag"],
      Signed: ["Date signed", "tag"],
      Notes: ["Notes", "cell"],
    });
    expect(m.form?.sections.map((s) => [s.title, s.from, s.fields.length])).toEqual([
      ["Applicant", "tag", 3],
    ]);
  });
});
