// A several-line value in a box ruled into rows. The write draws the lines between the rules, which PDFium shows; a
// viewer that lays the value out itself, as Preview does, sets the lines by its own spacing and can draw one over a
// row's rule, so the write names such a box.
import { describe, expect, test } from "vitest";
import type { PdfFillInput, PdfViewSwitches } from "@agentic-office/contracts";
import type { DraftRev, OpId } from "@agentic-office/types";
import { openObjects } from "../objects/index.ts";
import { buildPdf, streamBody, type BuildObject } from "../objects/testing/build.ts";
import { readPdf } from "../read/index.ts";
import { fakeEngineDoc, pathObject } from "../read/testing/engine.ts";
import { countingAnchors } from "../read/testing/index.ts";
import { readForm } from "../form/index.ts";
import { fillPdf } from "./apply.ts";
import { resolveFill } from "./resolve.ts";

const FB: PdfViewSwitches = { view: "fb", images: "on_request" };
// Display space: the box runs from 300 to 345 points down the page, ruled 20 and 30 points under its top. Preview sets
// the second line's baseline 23 points under the top at 9 pt, so its letters cross the first rule.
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
    body: `<< /FT /Tx /Ff 4096 /T (Address) /DA (/Helv 9 Tf 0 g) /Subtype /Widget /P 3 0 R /Rect [72 ${792 - 345} 400 ${792 - 300}] >>`,
  },
];

describe("a several-line value in a box ruled into rows", () => {
  test("is named by the write, as a viewer that lays it out itself may draw it over the rules", async () => {
    const doc = await openObjects(buildPdf(OBJECTS, "/Root 1 0 R"));
    if (!doc.ok) throw new Error(JSON.stringify(doc.refusal));
    const rule = (top: number): ReturnType<typeof pathObject> =>
      pathObject(top, { x0: 72, top, x1: 400, bottom: top + 0.5 }, "#000000");
    const engine = fakeEngineDoc(
      [{ objects: [rule(320), rule(330)] }],
      [{ fullName: "Address", kind: "text", value: "", widgets: 1 }],
    );
    const model = await readPdf(
      { doc: doc.doc, engine },
      { anchors: countingAnchors(), form: readForm },
    );
    const anchor = model.form?.fields[0]?.anchor ?? "";
    const input: PdfFillInput = {
      base: 0,
      fields: [{ field: anchor, value: "12 Elm Street\nSpringfield, OR 97000" }],
    };
    const resolved = resolveFill(model, input, { view: FB, targets: "anchor" });
    if (!resolved.ok) throw new Error(JSON.stringify(resolved.reason));
    const out = fillPdf(
      {
        base: { doc: doc.doc, model },
        view: FB,
        call: { base: 0 as DraftRev, input: { ...input } },
        pdfium: new Map([["Address", ""]]),
      },
      [],
      resolved.ops.map((fill, i) => ({ op: (i + 1) as OpId, fill })),
    );
    if (!out.ok) throw new Error(JSON.stringify(out.reason));
    expect(out.facts.overRules).toEqual([anchor]);
  });
});
