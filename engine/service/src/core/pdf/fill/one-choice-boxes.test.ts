// Two printed boxes of one field, each turning on under its own name ("is" and "is not attached"), are one choice:
// the field is listed as one of its boxes' words, and choosing one clears the other. Two fields of one box each
// stay two boxes.
import { describe, expect, test } from "vitest";
import type { PdfFillInput, PdfViewSwitches } from "@agentic-office/contracts";
import type { DraftRev, OpId } from "@agentic-office/types";
import { openObjects } from "../objects/index.ts";
import { buildPdf, streamBody, type BuildObject } from "../objects/testing/build.ts";
import { kindOf } from "../projection/index.ts";
import { readPdf } from "../read/index.ts";
import { fakeEngineDoc, type TextRun } from "../read/testing/engine.ts";
import { countingAnchors } from "../read/testing/index.ts";
import { readForm } from "../form/index.ts";
import { fillPdf } from "./apply.ts";
import { resolveFill } from "./resolve.ts";

const FB: PdfViewSwitches = { view: "fb", images: "on_request" };
const RUNS: TextRun[] = [
  { text: "A statement", x: 72, baseline: 100 },
  { text: "is", x: 214, baseline: 100 },
  { text: "is not attached.", x: 274, baseline: 100 },
];
const OBJECTS: BuildObject[] = [
  { num: 1, body: "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [10 0 R] >> >>" },
  { num: 2, body: "<< /Type /Pages /Kids [3 0 R] /Count 1 >>" },
  {
    num: 3,
    body: "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Annots [11 0 R 12 0 R] >>",
  },
  { num: 4, body: streamBody("", "") },
  { num: 20, body: streamBody("/Type /XObject /Subtype /Form /BBox [0 0 10 10]", "") },
  { num: 10, body: "<< /FT /Btn /T (Attached) /V /Off /Kids [11 0 R 12 0 R] >>" },
  {
    num: 11,
    body: "<< /Parent 10 0 R /AS /Off /AP << /N << /is 20 0 R /Off 20 0 R >> >> /Subtype /Widget /P 3 0 R /Rect [200 692 210 702] >>",
  },
  {
    num: 12,
    body: "<< /Parent 10 0 R /AS /Off /AP << /N << /isnot 20 0 R /Off 20 0 R >> >> /Subtype /Widget /P 3 0 R /Rect [260 692 270 702] >>",
  },
];

describe("two boxes of one field that turn on under different names", () => {
  test("are one choice by their printed words, and the chosen one is the field's value", async () => {
    const opened = await openObjects(buildPdf(OBJECTS, "/Root 1 0 R"));
    if (!opened.ok) throw new Error(JSON.stringify(opened.refusal));
    const engine = fakeEngineDoc(
      [{ runs: RUNS }],
      [{ fullName: "Attached", kind: "checkbox", value: "Off", widgets: 2 }],
    );
    const model = await readPdf(
      { doc: opened.doc, engine },
      { anchors: countingAnchors(), form: readForm },
    );
    const f = model.form?.fields[0];
    if (f === undefined) throw new Error("no field");
    expect(kindOf(f)).toBe("one of (boxes)");
    const stored = (value: string) => {
      const input: PdfFillInput = { base: 0, fields: [{ field: f.anchor, value }] };
      const resolved = resolveFill(model, input, { view: FB, targets: "anchor" });
      if (!resolved.ok) return resolved.reason.code;
      const out = fillPdf(
        {
          base: { doc: opened.doc, model },
          view: FB,
          call: { base: 0 as DraftRev, input: { ...input } },
          pdfium: new Map([["Attached", "Off"]]),
        },
        [],
        resolved.ops.map((fill, i) => ({ op: (i + 1) as OpId, fill })),
      );
      return out.ok ? out.facts.fields.map((x) => x.stored) : out.reason.code;
    };
    expect(stored("is not attached.")).toEqual(["/isnot"]);
    // A choice whose words are also its box's on-state name (as "Yes" and "No" boxes are) is that choice, not a tick.
    expect(stored("is")).toEqual(["/is"]);
  });
});
