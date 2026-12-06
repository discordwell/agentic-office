// A field that holds blanks alone reads as empty to every view, so its fill needs no expect (every view showed it
// empty, and the fill asked for that space back as an expect).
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

const OBJECTS: BuildObject[] = [
  {
    num: 1,
    body: "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [10 0 R 11 0 R] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 7 0 R >> >> >> >>",
  },
  { num: 2, body: "<< /Type /Pages /Kids [3 0 R] /Count 1 >>" },
  {
    num: 3,
    body: "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Annots [10 0 R 11 0 R] >>",
  },
  { num: 4, body: streamBody("", "") },
  { num: 7, body: "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>" },
  {
    num: 10,
    body: "<< /FT /Ch /Ff 131072 /T (District) /V ( ) /Opt [( ) (North) (South)] /DA (/Helv 9 Tf 0 g) /Subtype /Widget /P 3 0 R /Rect [100 700 300 718] >>",
  },
  {
    num: 11,
    body: "<< /FT /Tx /T (Court) /V (   ) /DA (/Helv 9 Tf 0 g) /Subtype /Widget /P 3 0 R /Rect [100 650 300 668] >>",
  },
];

async function fillWithoutExpect(values: Readonly<Record<string, string>>) {
  const doc = await openObjects(buildPdf(OBJECTS, "/Root 1 0 R"));
  if (!doc.ok) throw new Error(JSON.stringify(doc.refusal));
  const engine = fakeEngineDoc(
    [{}],
    [
      { fullName: "District", kind: "combo", value: " ", widgets: 1 },
      { fullName: "Court", kind: "text", value: "   ", widgets: 1 },
    ],
  );
  const model = await readPdf(
    { doc: doc.doc, engine },
    { anchors: countingAnchors(), form: readForm },
  );
  const anchor = (n: string): string =>
    model.form?.fields.find((f) => f.fullName === n)?.anchor ?? n;
  const input: PdfFillInput = {
    base: 0,
    fields: Object.entries(values).map(([n, value]) => ({ field: anchor(n), value })),
  };
  const resolved = resolveFill(model, input, { view: FB, targets: "anchor" });
  if (!resolved.ok) return resolved;
  const batch = resolved.ops.map((fill, i) => ({ op: (i + 1) as OpId, fill }));
  const pdfium = new Map([
    ["District", " "],
    ["Court", "   "],
  ]);
  return fillPdf(
    {
      base: { doc: doc.doc, model },
      view: FB,
      call: { base: 0 as DraftRev, input: { ...input } },
      pdfium,
    },
    [],
    batch,
  );
}

describe("a value of blanks alone", () => {
  test("is overwritten with no expect, in a list and in a text box", async () => {
    const out = await fillWithoutExpect({ District: "South", Court: "Eastern" });
    expect(out.ok ? out.facts.fields.map((f) => f.stored) : out.reason.code).toEqual([
      "South",
      "Eastern",
    ]);
  });
});
