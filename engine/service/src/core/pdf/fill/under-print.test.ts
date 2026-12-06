// A several-line answer is drawn clear of the words printed in its box: some court forms start each answer box over its
// question's last line, where an answer's first line would sit on the question's words. The receipt names the box,
// since a viewer that lays the value out itself starts at the box's top.
import { describe, expect, test } from "vitest";
import type { PdfFillInput, PdfViewSwitches } from "@agentic-office/contracts";
import type { DraftRev, OpId } from "@agentic-office/types";
import { openObjects } from "../objects/index.ts";
import { buildPdf, streamBody, type BuildObject } from "../objects/testing/build.ts";
import { readPdf } from "../read/index.ts";
import { fakeEngineDoc } from "../read/testing/engine.ts";
import { countingAnchors } from "../read/testing/index.ts";
import { readForm } from "../form/index.ts";
import { fillPdf } from "./apply.ts";
import { resolveFill } from "./resolve.ts";

const FB: PdfViewSwitches = { view: "fb", images: "on_request" };
// Display space: the question's line runs from 193 to 200 points down the page; the box from 196 to 240.
const QUESTION = {
  text: "2. If employed, my employer's name and address are:",
  x: 72,
  baseline: 200,
};
const BOX_BOTTOM = 240;

const OBJECTS: BuildObject[] = [
  {
    num: 1,
    body: "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [10 0 R] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 7 0 R >> >> >> >>",
  },
  { num: 2, body: "<< /Type /Pages /Kids [3 0 R] /Count 1 >>" },
  {
    num: 3,
    body: "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Annots [10 0 R] >>",
  },
  { num: 4, body: streamBody("", "") },
  { num: 7, body: "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>" },
  {
    num: 10,
    body: `<< /FT /Tx /Ff 4096 /T (Employer) /DA (/Helv 9 Tf 0 g) /Subtype /Widget /P 3 0 R /Rect [72 ${792 - BOX_BOTTOM} 400 ${792 - 196}] >>`,
  },
];

describe("a several-line value in a box that holds printed words", () => {
  test("starts below the words, and the write names the box", async () => {
    const doc = await openObjects(buildPdf(OBJECTS, "/Root 1 0 R"));
    if (!doc.ok) throw new Error(JSON.stringify(doc.refusal));
    const engine = fakeEngineDoc(
      [{ runs: [QUESTION] }],
      [{ fullName: "Employer", kind: "text", value: "", widgets: 1 }],
    );
    const model = await readPdf(
      { doc: doc.doc, engine },
      { anchors: countingAnchors(), form: readForm },
    );
    const anchor = model.form?.fields[0]?.anchor ?? "";
    const input: PdfFillInput = {
      base: 0,
      fields: [{ field: anchor, value: "Imaginary Bakery LLC" }],
    };
    const resolved = resolveFill(model, input, { view: FB, targets: "anchor" });
    if (!resolved.ok) throw new Error(JSON.stringify(resolved.reason));
    const out = fillPdf(
      {
        base: { doc: doc.doc, model },
        view: FB,
        call: { base: 0 as DraftRev, input: { ...input } },
        pdfium: new Map([["Employer", ""]]),
      },
      [],
      resolved.ops.map((fill, i) => ({ op: (i + 1) as OpId, fill })),
    );
    if (!out.ok) throw new Error(JSON.stringify(out.reason));
    const streams = out.built.changes.flatMap((c) =>
      c.value.t === "stream" ? [new TextDecoder("latin1").decode(c.value.v.raw)] : [],
    );
    const first = streams
      .flatMap((s) => [...s.matchAll(/1 0 0 1 [\d.-]+ ([\d.-]+) Tm/gu)].map((m) => Number(m[1])))
      .sort((a, b) => b - a)[0];
    // The first line's tallest letters, at 9 pt in Helvetica (ascent 718), down the page from the box's bottom.
    const capTop = BOX_BOTTOM - ((first ?? 0) + (718 * 9) / 1000);
    expect(capTop).toBeGreaterThanOrEqual(QUESTION.baseline);
    expect(out.facts.underPrint).toEqual([anchor]);
  });
});
