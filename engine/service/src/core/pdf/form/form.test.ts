import { describe, expect, test } from "vitest";
import type { FieldModel, FormModel } from "@agentic-office/contracts";
import { openObjects } from "../objects/index.ts";
import { buildPdf, streamBody, type BuildObject } from "../objects/testing/build.ts";
import { readPdf, type PdfModel } from "../read/index.ts";
import { fakeEngineDoc, pathObject, type TextRun } from "../read/testing/engine.ts";
import { countingAnchors } from "../read/testing/index.ts";
import { readForm } from "./read.ts";

async function modelOf(
  objects: readonly BuildObject[],
  runs: readonly TextRun[],
): Promise<PdfModel> {
  const opened = await openObjects(buildPdf(objects, "/Root 1 0 R"));
  if (!opened.ok) throw new Error(JSON.stringify(opened.refusal));
  return readPdf(
    { doc: opened.doc, engine: fakeEngineDoc([{ runs }]) },
    { anchors: countingAnchors(), form: readForm },
  );
}

const PAGE: BuildObject[] = [
  { num: 2, body: "<< /Type /Pages /Kids [3 0 R] /Count 1 >>" },
  {
    num: 3,
    body: "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Annots [10 0 R 11 0 R 13 0 R 14 0 R 15 0 R 16 0 R 17 0 R] >>",
  },
  { num: 4, body: streamBody("", "") },
  { num: 20, body: streamBody("/Type /XObject /Subtype /Form /BBox [0 0 10 10]", "") },
  { num: 30, body: "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>" },
];
const widget = (rect: string): string => `/Subtype /Widget /P 3 0 R /Rect [${rect}]`;
const js = (code: string): string => `<< /S /JavaScript /JS (${code.replace(/[()]/gu, "\\$&")}) >>`;

const FORM: BuildObject[] = [
  {
    num: 1,
    body: "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [10 0 R 11 0 R 12 0 R 15 0 R 16 0 R 17 0 R] /CO [16 0 R 17 0 R] /NeedAppearances true /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 30 0 R >> >> >> >>",
  },
  ...PAGE,
  {
    num: 10,
    body: `<< /FT /Tx /T (Name) /V (12345) /MaxLen 5 /Ff 16777218 /DA (/Helv 9 Tf 0 0 1 rg) /AA << /F ${js("AFSpecial_Format(0);")} >> ${widget("150 690 300 708")} >>`,
  },
  {
    num: 11,
    body: `<< /FT /Btn /T (Agree) /V /Yes /AS /Yes /AP << /N << /Yes 20 0 R /Off 20 0 R >> >> ${widget("72 640 82 650")} >>`,
  },
  { num: 12, body: "<< /FT /Btn /Ff 49152 /T (Color) /V /2 /Kids [13 0 R 14 0 R] >>" },
  {
    num: 13,
    body: `<< /Parent 12 0 R /AS /Off /AP << /N << /1 20 0 R /Off 20 0 R >> >> ${widget("72 590 82 600")} >>`,
  },
  {
    num: 14,
    body: `<< /Parent 12 0 R /AS /2 /AP << /N << /2 20 0 R /Off 20 0 R >> >> ${widget("72 570 82 580")} >>`,
  },
  {
    num: 15,
    body: `<< /FT /Ch /T (Reason) /Opt [[(LI) (Low income)] [(SR) (Senior)]] /V (SR) ${widget("150 500 300 540")} >>`,
  },
  {
    num: 16,
    body: `<< /FT /Tx /T (Total) /Ff 1 /AA << /C ${js('AFSimple_Calculate("SUM", new Array ("Name"));')} >> ${widget("150 450 300 468")} >>`,
  },
  {
    num: 17,
    body: `<< /FT /Tx /T (Copy) /AA << /C ${js('event.value = this.getField("Name").value;')} >> ${widget("150 420 300 438")} >>`,
  },
];
const RUNS: TextRun[] = [
  { text: "1. Name", x: 72, baseline: 100 },
  { text: "I agree", x: 90, baseline: 151 },
  { text: "Favourite colour", x: 72, baseline: 188 },
  { text: "Red", x: 90, baseline: 201 },
  { text: "Blue", x: 90, baseline: 221 },
  { text: "8. Reason", x: 72, baseline: 262 },
  { text: "9. Total", x: 72, baseline: 337 },
  { text: "10. Copy", x: 72, baseline: 367 },
];

describe("labels that dot leaders join to their boxes", () => {
  test("a line's words, its leader line and its line number, and a check-here line whose dots run to its box", async () => {
    const objects: BuildObject[] = [
      { num: 1, body: "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [10 0 R 11 0 R] >> >>" },
      { num: 2, body: "<< /Type /Pages /Kids [3 0 R] /Count 1 >>" },
      {
        num: 3,
        body: "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Annots [10 0 R 11 0 R] >>",
      },
      { num: 4, body: streamBody("", "") },
      { num: 10, body: `<< /FT /Tx /T (Tax) ${widget("450 690 500 704")} >>` },
      { num: 11, body: `<< /FT /Btn /T (New) ${widget("500 640 510 650")} >>` },
    ];
    const dots = (n: number): string => Array.from({ length: n }, () => ".").join(" ");
    const m = await modelOf(objects, [
      { text: "6 Total taxes", x: 72, baseline: 100 },
      { text: dots(20), x: 160, baseline: 100 },
      { text: "6", x: 380, baseline: 100 },
      { text: `If new, check here ${dots(25)}`, x: 72, baseline: 151 },
    ]);
    expect(m.form?.fields.map((f) => [f.fullName, f.label.text, f.label.source])).toEqual([
      ["Tax", "6 Total taxes", "left"],
      ["New", "If new, check here", "left"],
    ]);
  });
});

describe("tables and ruled boxes", () => {
  // Display rows [x0, top, x1, bottom] as a widget's PDF /Rect on a 792 pt page.
  const rect = (x0: number, top: number, x1: number, bottom: number): string =>
    `${x0} ${792 - bottom} ${x1} ${792 - top}`;
  const rows = [94, 106, 118, 138, 150, 162];
  const fields: BuildObject[] = [
    ...rows.map((top, i) => ({
      num: 10 + i,
      body: `<< /FT /Tx /T (Amount${i}) ${widget(rect(300, top, 400, top + 10))} >>`,
    })),
    { num: 20, body: `<< /FT /Tx /T (Phone) ${widget(rect(150, 222, 300, 236))} >>` },
    { num: 21, body: `<< /FT /Tx /T (Email) ${widget(rect(150, 244, 300, 258))} >>` },
  ];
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
  const page = {
    runs: [
      { text: "Amount", x: 300, baseline: 90, size: 7 },
      { text: "Amount paid", x: 300, baseline: 136, size: 7 },
      { text: "Contact details", x: 80, baseline: 212 },
      { text: "Phone", x: 80, baseline: 233 },
      { text: "Email", x: 80, baseline: 255 },
    ],
    objects: [pathObject(0, { x0: 70, top: 200, x1: 320, bottom: 265 }, null, "#000000")],
  };

  test("a row counts within its own table, and a ruled box's title names its fields' section", async () => {
    const opened = await openObjects(buildPdf(objects, "/Root 1 0 R"));
    if (!opened.ok) throw new Error(JSON.stringify(opened.refusal));
    const m = await readPdf(
      { doc: opened.doc, engine: fakeEngineDoc([page]) },
      { anchors: countingAnchors(), form: readForm },
    );
    const label = (n: string): string | null =>
      m.form?.fields.find((f) => f.fullName === n)?.label.text ?? null;
    expect([label("Amount1"), label("Amount4")]).toEqual(["row 2 · Amount", "row 2 · Amount paid"]);
    expect(m.form?.sections.map((s) => [s.title, s.from, s.fields.length])).toEqual([
      ["Contact details", "box", 2],
    ]);
  });
});

describe("option words", () => {
  const rect = (x0: number, top: number, x1: number, bottom: number): string =>
    `${x0} ${792 - bottom} ${x1} ${792 - top}`;
  const fields: BuildObject[] = [
    { num: 10, body: `<< /FT /Btn /T (Indiv) ${widget(rect(130, 100, 140, 110))} >>` },
    { num: 11, body: `<< /FT /Tx /T (FormNo) ${widget(rect(200, 100, 240, 110))} >>` },
    { num: 12, body: `<< /FT /Btn /T (Other) ${widget(rect(250, 100, 260, 110))} >>` },
    { num: 13, body: `<< /FT /Btn /T (Alone) ${widget(rect(72, 150, 82, 160))} >>` },
  ];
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

  test("an option word alone takes its row's question, and is never sure without one", async () => {
    const m = await modelOf(objects, [
      { text: "7. Type of return", x: 36, baseline: 108 },
      { text: "Individual", x: 144, baseline: 108 },
      { text: "Other", x: 263, baseline: 108 },
      { text: "No", x: 86, baseline: 158 },
    ]);
    const label = (n: string): [string | null, boolean] | undefined => {
      const l = m.form?.fields.find((f) => f.fullName === n)?.label;
      return l === undefined ? undefined : [l.text, l.sure];
    };
    expect([label("Indiv")?.[0], label("Other")?.[0], label("Alone")]).toEqual([
      "7. Type of return: Individual",
      "7. Type of return: Other",
      ["No", false],
    ]);
  });
});

describe("a label its tooltip confirms", () => {
  const rect = (x0: number, top: number, x1: number, bottom: number): string =>
    `${x0} ${792 - bottom} ${x1} ${792 - top}`;
  const fields: BuildObject[] = [
    {
      num: 10,
      body: `<< /FT /Tx /T (Family) /TU (Part 2. Your Full Legal Name. 1. A. Enter Family Name.) ${widget(rect(300, 100, 450, 112))} >>`,
    },
    {
      num: 11,
      body: `<< /FT /Tx /T (Other) /TU (Part 2. Other Names Used. 3. A. Enter Family Name.) ${widget(rect(300, 160, 450, 172))} >>`,
    },
    {
      num: 12,
      body: `<< /FT /Tx /T (Birth) /TU (Part 2. 5. Enter Date of Birth.) ${widget(rect(300, 220, 450, 232))} >>`,
    },
  ];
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

  test("printed words and a tooltip that agree on the item and name are sure, wherever the words stand; another item is not", async () => {
    const m = await modelOf(objects, [
      { text: "1.a. Family Name", x: 72, baseline: 110 },
      { text: "2.a. Family Name", x: 72, baseline: 170 },
      { text: "4. Date of birth", x: 200, baseline: 230 },
    ]);
    expect(m.form?.fields.map((f) => [f.label.text, f.label.sure])).toEqual([
      ["1.a. Family Name", true],
      ["2.a. Family Name", false],
      ["4. Date of birth", false],
    ]);
  });
});

describe("the form model of a hand-built form", () => {
  const read = async (): Promise<{ form: FormModel; byName: (n: string) => FieldModel }> => {
    const m = await modelOf(FORM, RUNS);
    const form = m.form;
    if (form === null) throw new Error("no form");
    const byName = (n: string): FieldModel => {
      const f = form.fields.find((x) => x.fullName === n);
      if (f === undefined) throw new Error(`no field ${n}`);
      return f;
    };
    return { form, byName };
  };

  test("kinds, values, flags, MaxLen, a format and a field's look", async () => {
    const { form, byName } = await read();
    expect(form.fields.map((f) => [f.fullName, f.kind])).toEqual([
      ["Name", "text"],
      ["Agree", "checkbox"],
      ["Color", "radio"],
      ["Reason", "list"],
      ["Total", "text"],
      ["Copy", "text"],
    ]);
    const name = byName("Name");
    expect([name.value, name.maxLen, name.flags.comb, name.flags.required, name.format]).toEqual([
      { v: "text", text: "12345" },
      5,
      true,
      true,
      { f: "zip" },
    ]);
    expect(name.widgets[0]?.look).toMatchObject({
      fontName: "Helv",
      size: 9,
      color: "#0000ff",
      font: "30 0",
    });
    expect(form.needAppearances).toBe(true);
  });

  test("a checkbox's and a radio group's states and choices, and a list's options", async () => {
    const { byName } = await read();
    expect([byName("Agree").value, byName("Agree").choices]).toEqual([
      { v: "state", on: true, state: "/Yes" },
      [{ export: "/Yes", shown: "Yes" }],
    ]);
    expect([byName("Color").value, byName("Color").choices]).toEqual([
      { v: "state", on: true, state: "/2" },
      [
        { export: "/1", shown: "Red" },
        { export: "/2", shown: "Blue" },
      ],
    ]);
    expect([byName("Reason").value, byName("Reason").choices]).toEqual([
      { v: "chosen", exports: ["SR"] },
      [
        { export: "LI", shown: "Low income" },
        { export: "SR", shown: "Senior" },
      ],
    ]);
  });

  test("printed labels by place: left of a box, after a checkbox, above a radio group", async () => {
    const { byName } = await read();
    const label = (n: string): [string | null, string] => [
      byName(n).label.text,
      byName(n).label.source,
    ];
    expect([label("Name"), label("Agree"), label("Color"), label("Reason")]).toEqual([
      ["1. Name", "left"],
      ["I agree", "right"],
      ["Favourite colour", "above"],
      ["8. Reason", "left"],
    ]);
  });

  test("a simple calculation over named fields, a script's mentions, and /CO", async () => {
    const { form, byName } = await read();
    const name = byName("Name").anchor;
    expect(byName("Total").calc).toEqual({ kind: "simple", fn: "SUM", of: [name] });
    expect(byName("Copy").calc).toEqual({ kind: "script", mentions: [name] });
    expect(form.calcOrder).toEqual([byName("Total").anchor, byName("Copy").anchor]);
  });
});
