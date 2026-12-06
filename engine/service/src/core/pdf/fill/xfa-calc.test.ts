// A hybrid form's XFA calculations and its fields bound to no data. OF 1164 computes its mileage and totals in
// <calculate> scripts, so a save that runs none of them leaves the claim's amount blank; I-765 binds some answers to no
// data, so nothing keeps them in step with the XFA layer. A fill computes the plain arithmetic, lists the scripts it
// leaves stale with what reads them, and a field with no place in the XFA data says so.
import { describe, expect, test } from "vitest";
import type { FieldModel, PdfFillInput, PdfViewSwitches } from "@agentic-office/contracts";
import { ONE_LAYER } from "@agentic-office/contracts/pdf-view";
import type { DraftRev, OpId } from "@agentic-office/types";
import { openObjects } from "../objects/index.ts";
import { buildPdf, streamBody, type BuildObject } from "../objects/testing/build.ts";
import { fieldLine } from "../projection/index.ts";
import { readPdf, type PdfModel } from "../read/index.ts";
import { fakeEngineDoc } from "../read/testing/engine.ts";
import { countingAnchors } from "../read/testing/index.ts";
import { readForm } from "../form/index.ts";
import { fillPdf } from "./apply.ts";
import { resolveFill } from "./resolve.ts";
import type { FillBase } from "./types.ts";

const FB: PdfViewSwitches = { view: "fb", images: "on_request" };
const JS = 'contentType="application/x-javascript"';
const NUMBER = "<ui><numericEdit/></ui>";
const TEMPLATE = `<template xmlns="http://www.xfa.org/schema/xfa-template/3.3/">
<subform name="form1"><subform name="Page1"><bind match="none"/>
  <field name="RATE">${NUMBER}</field>
  <field name="MILES1">${NUMBER}</field>
  <field name="MILEAGE1">${NUMBER}<value><decimal/></value><calculate><script ${JS}>MILEAGE1.rawValue = (RATE.rawValue * MILES1.rawValue)/100
</script></calculate></field>
  <field name="TIPS1">${NUMBER}</field>
  <field name="TOTAL">${NUMBER}<format><picture>num{zzz9.99}</picture></format><calculate><script>Sum(MILEAGE1, TIPS1)</script></calculate></field>
  <field name="CODE"><calculate><script ${JS}>if (TIPS1.rawValue &gt; 0) this.rawValue = "T";</script></calculate></field>
  <field name="CHECK"><calculate><script ${JS}>this.rawValue = CODE.rawValue;</script></calculate></field>
  <field name="OTHER"><bind match="none"/></field>
</subform></subform>
</template>`;
// EXTRA is an AcroForm field that no template field names.
const NAMES = ["RATE", "MILES1", "MILEAGE1", "TIPS1", "TOTAL", "CODE", "CHECK", "OTHER", "EXTRA"];
const DATASETS = `<xfa:datasets xmlns:xfa="http://www.xfa.org/schema/xfa-data/1.0/"><xfa:data><form1>${NAMES.slice(
  0,
  -2,
)
  .map((n) => `<${n}/>`)
  .join("")}</form1></xfa:data></xfa:datasets>`;
const full = (n: string): string => `form1[0].Page1[0].${n}[0]`;

async function opened(): Promise<FillBase> {
  const leaves = NAMES.map((n, i) => ({ num: 20 + i, n }));
  const kids = leaves.map((l) => `${l.num} 0 R`).join(" ");
  const objects: BuildObject[] = [
    {
      num: 1,
      body: "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [10 0 R] /XFA [(template) 5 0 R (datasets) 6 0 R] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 7 0 R >> >> >> >>",
    },
    { num: 2, body: "<< /Type /Pages /Kids [3 0 R] /Count 1 >>" },
    {
      num: 3,
      body: `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Annots [${kids}] >>`,
    },
    { num: 4, body: streamBody("", "") },
    { num: 5, body: streamBody("", TEMPLATE) },
    { num: 6, body: streamBody("", DATASETS) },
    { num: 7, body: "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>" },
    { num: 10, body: "<< /T (form1[0]) /Kids [11 0 R] >>" },
    { num: 11, body: `<< /T (Page1[0]) /Parent 10 0 R /Kids [${kids}] >>` },
    ...leaves.map((l, i) => ({
      num: l.num,
      body: `<< /FT /Tx /T (${l.n}[0]) /Parent 11 0 R /DA (/Helv 9 Tf 0 g) /Subtype /Widget /P 3 0 R /Rect [100 ${700 - 30 * i} 300 ${718 - 30 * i}] >>`,
    })),
  ];
  const doc = await openObjects(buildPdf(objects, "/Root 1 0 R"));
  if (!doc.ok) throw new Error(JSON.stringify(doc.refusal));
  const form = NAMES.map((n) => ({ fullName: full(n), kind: "text", value: "", widgets: 1 }));
  const model: PdfModel = await readPdf(
    { doc: doc.doc, engine: fakeEngineDoc([{}], form) },
    { anchors: countingAnchors(), form: readForm },
  );
  return { doc: doc.doc, model };
}

const field = (base: FillBase, n: string): FieldModel => {
  const f = base.model.form?.fields.find((x) => x.fullName === full(n));
  if (f === undefined) throw new Error(`no field ${n}`);
  return f;
};

function filled(base: FillBase, values: Readonly<Record<string, string>>) {
  const input: PdfFillInput = {
    base: 0,
    fields: Object.entries(values).map(([n, value]) => ({ field: field(base, n).anchor, value })),
  };
  const resolved = resolveFill(base.model, input, { view: FB, targets: "anchor" });
  if (!resolved.ok) return resolved;
  const batch = resolved.ops.map((fill, i) => ({ op: (i + 1) as OpId, fill }));
  const pdfium = new Map(NAMES.map((n) => [full(n), ""]));
  return fillPdf(
    { base, view: FB, call: { base: 0 as DraftRev, input: { ...input } }, pdfium },
    [],
    batch,
  );
}

const short = (fullName: string): string =>
  fullName.replace(/^form1\[0\]\.Page1\[0\]\.|\[0\]$/gu, "");

describe("a hybrid form's XFA calculations", () => {
  test("plain arithmetic is computed in the order it reads, to the places the form stores; a script left stale is listed with what reads it", async () => {
    const base = await opened();
    const out = filled(base, { RATE: "70", MILES1: "40", TIPS1: "12.00" });
    if (!out.ok) throw new Error(JSON.stringify(out.reason));
    expect(out.facts.computed.map((c) => [short(c.fullName), c.stored])).toEqual([
      ["MILEAGE1", "28.00"],
      ["TOTAL", "40.00"],
    ]);
    expect(out.facts.notComputed.map((c) => short(c.fullName)).sort()).toEqual(["CHECK", "CODE"]);
  });

  test("a computed field says so in its line and takes no value", async () => {
    const base = await opened();
    const byAnchor = new Map((base.model.form?.fields ?? []).map((f) => [f.anchor, f]));
    const line = fieldLine(field(base, "MILEAGE1"), base.model, byAnchor, FB);
    expect(line.facts.some((x) => x.endsWith(", computed by the tools"))).toBe(true);
    const out = filled(base, { MILEAGE1: "5" });
    expect(out.ok ? "applied" : out.reason.code).toBe("calculated_field");
  });
});

describe("a hybrid form's field bound to no data", () => {
  test("is written in the AcroForm layer and says, before the write, that the XFA data has no place for it", async () => {
    const base = await opened();
    const byAnchor = new Map((base.model.form?.fields ?? []).map((f) => [f.anchor, f]));
    expect(fieldLine(field(base, "OTHER"), base.model, byAnchor, FB).facts).toContain(ONE_LAYER);
    expect(fieldLine(field(base, "RATE"), base.model, byAnchor, FB).facts).not.toContain(ONE_LAYER);
    const out = filled(base, { OTHER: "Sample" });
    if (!out.ok) throw new Error(JSON.stringify(out.reason));
    expect(out.facts.fields.map((f) => [short(f.fullName), f.stored])).toEqual([
      ["OTHER", "Sample"],
    ]);
  });

  test("one no template field names is written and named the same way", async () => {
    const base = await opened();
    const byAnchor = new Map((base.model.form?.fields ?? []).map((f) => [f.anchor, f]));
    expect(fieldLine(field(base, "EXTRA"), base.model, byAnchor, FB).facts).toContain(ONE_LAYER);
    const out = filled(base, { EXTRA: "Sample" });
    if (!out.ok) throw new Error(JSON.stringify(out.reason));
    expect(out.facts.fields.map((f) => [short(f.fullName), f.stored])).toEqual([
      ["EXTRA", "Sample"],
    ]);
  });
});
