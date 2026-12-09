// Where Preview runs a several-line value over a printed rule. PDFKit lays /V out itself from the box's top, whatever
// the appearance draws: on a form whose address boxes reach above their rows, Preview drew each address's first line
// over its row's rule. The write names a box exactly when a line PDFKit draws runs over a rule.
import { describe, expect, test } from "vitest";
import type { PdfFillInput, PdfViewSwitches } from "@agentic-office/contracts";
import type { DraftRev, OpId } from "@agentic-office/types";
import { openObjects } from "../objects/index.ts";
import { buildPdf, streamBody } from "../objects/testing/build.ts";
import { readPdf } from "../read/index.ts";
import { fakeEngineDoc, pathObject } from "../read/testing/engine.ts";
import { countingAnchors } from "../read/testing/index.ts";
import { readForm } from "../form/index.ts";
import { fillPdf } from "./apply.ts";
import { resolveFill } from "./resolve.ts";

const FB: PdfViewSwitches = { view: "fb", images: "on_request" };
const ADDRESS = "12 Elm Street\nSpringfield, OR 97000";

/** A form of one several-line box from `top` to `bottom` points down the page, at `size`, ruled at `rules` down. */
async function named(
  box: { readonly top: number; readonly bottom: number },
  size: number,
  rules: readonly number[],
  value: string,
): Promise<boolean> {
  const doc = await openObjects(
    buildPdf(
      [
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
          body: `<< /FT /Tx /Ff 4096 /T (Address) /DA (/Helv ${size} Tf 0 g) /Subtype /Widget /P 3 0 R /Rect [72 ${792 - box.bottom} 400 ${792 - box.top}] >>`,
        },
      ],
      "/Root 1 0 R",
    ),
  );
  if (!doc.ok) throw new Error(JSON.stringify(doc.refusal));
  const engine = fakeEngineDoc(
    [
      {
        objects: rules.map((top, i) =>
          pathObject(i, { x0: 60, top, x1: 420, bottom: top + 0.5 }, "#000000"),
        ),
      },
    ],
    [{ fullName: "Address", kind: "text", value: "", widgets: 1 }],
  );
  const model = await readPdf(
    { doc: doc.doc, engine },
    { anchors: countingAnchors(), form: readForm },
  );
  const anchor = model.form?.fields[0]?.anchor;
  if (anchor === undefined) throw new Error("the form has no field");
  const input: PdfFillInput = { base: 0, fields: [{ field: anchor, value }] };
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
  return out.facts.overRules.includes(anchor);
}

// A 30 pt box whose row starts 6 pt under its top, and ends 1.5 pt above its bottom.
const ABOVE_ITS_ROW = { top: 300, bottom: 330 };
const ROW_RULES = [306, 328.5];

describe("a several-line value in a box crossed by printed rules", () => {
  test("is named when Preview's first line runs over the rule near the box's top", async () => {
    expect(await named(ABOVE_ITS_ROW, 8, ROW_RULES, ADDRESS)).toBe(true);
  });

  test("is not named when every rule lies below the lines Preview draws", async () => {
    // Two 9 pt lines from the top of a 45 pt box reach about 21 pt down; the rule is 40 pt down.
    expect(await named({ top: 300, bottom: 345 }, 9, [340], ADDRESS)).toBe(false);
  });

  test("is not named when the value starts with a line break that sets Preview's lines below the rule", async () => {
    expect(await named(ABOVE_ITS_ROW, 8, ROW_RULES, `\n${ADDRESS}`)).toBe(false);
  });

  test("is not named when only a line Preview does not draw would cross the rule", async () => {
    // Preview draws a third 9 pt line only in a box 39 pt tall, so it draws two of these five in 30 pt; no size down
    // to 4 pt shows all five, so /DA keeps 9 pt. The third line would reach the rule 1.25 pt above the box's bottom.
    expect(await named(ABOVE_ITS_ROW, 9, [328.5], "a\nb\nc\nd\ne")).toBe(false);
  });
});
