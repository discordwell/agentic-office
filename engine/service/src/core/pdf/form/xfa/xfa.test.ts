import { describe, expect, test } from "vitest";
import type { FieldModel } from "@agentic-office/contracts";
import { openObjects } from "../../objects/index.ts";
import { buildPdf, streamBody, type BuildObject } from "../../objects/testing/build.ts";
import { readPdf } from "../../read/index.ts";
import { fakeEngineDoc } from "../../read/testing/engine.ts";
import { countingAnchors } from "../../read/testing/index.ts";
import { readForm } from "../read.ts";

const TEMPLATE = `<template xmlns="http://www.xfa.org/schema/xfa-template/3.3/">
<subform name="topmostSubform">
  <subform name="Page1"><bind match="none"/>
    <field name="f1_01"/>
    <field name="c1_1"><bind match="global"/></field>
    <field name="c1_1"><bind match="global"/></field>
    <field name="ref1"><bind match="dataRef" ref="$.Group.Item"/></field>
    <field name="nodata"><bind match="none"/></field>
    <field name="missing"/>
    <field name="odd"><bind match="dataRef" ref="$..x"/></field>
  </subform>
  <subform><field name="f1_01"/></subform>
</subform>
</template>`;
const DATASETS = `<xfa:datasets xmlns:xfa="http://www.xfa.org/schema/xfa-data/1.0/"><xfa:data><topmostSubform><f1_01>A</f1_01><f1_01>B</f1_01><c1_1>2</c1_1><Group><Item>x</Item></Group></topmostSubform></xfa:data></xfa:datasets>`;

// Under topmostSubform[0]: Page1[0]'s fields and a field the template lacks; under #subform[1], the unnamed subform's
// f1_01, named by its class as Designer names it: the second subform of topmostSubform, after Page1.
const IN_PAGE = [
  "f1_01[0]",
  "c1_1[0]",
  "c1_1[1]",
  "ref1[0]",
  "nodata[0]",
  "missing[0]",
  "odd[0]",
  "stray[0]",
];
const TOP = ["f1_01[0]"];

async function fields(): Promise<Map<string, FieldModel>> {
  const leaves = [
    ...IN_PAGE.map((leaf, i) => ({ num: 20 + i, leaf, parent: 11 })),
    ...TOP.map((leaf, i) => ({ num: 40 + i, leaf, parent: 12 })),
  ];
  const refs = (xs: readonly { num: number }[]): string => xs.map((x) => `${x.num} 0 R`).join(" ");
  const objects: BuildObject[] = [
    {
      num: 1,
      body: "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [10 0 R] /XFA [(template) 5 0 R (datasets) 6 0 R] >> >>",
    },
    { num: 2, body: "<< /Type /Pages /Kids [3 0 R] /Count 1 >>" },
    {
      num: 3,
      body: `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Annots [${refs(leaves)}] >>`,
    },
    { num: 4, body: streamBody("", "") },
    { num: 5, body: streamBody("", TEMPLATE) },
    { num: 6, body: streamBody("", DATASETS) },
    { num: 10, body: "<< /T (topmostSubform[0]) /Kids [11 0 R 12 0 R] >>" },
    {
      num: 11,
      body: `<< /T (Page1[0]) /Parent 10 0 R /Kids [${refs(leaves.filter((l) => l.parent === 11))}] >>`,
    },
    {
      num: 12,
      body: `<< /T (#subform[1]) /Parent 10 0 R /Kids [${refs(leaves.filter((l) => l.parent === 12))}] >>`,
    },
    ...leaves.map((l, i) => ({
      num: l.num,
      body: `<< /FT /Tx /T (${l.leaf}) /Parent ${l.parent} 0 R /Subtype /Widget /P 3 0 R /Rect [100 ${700 - 30 * i} 300 ${718 - 30 * i}] >>`,
    })),
  ];
  const opened = await openObjects(buildPdf(objects, "/Root 1 0 R"));
  if (!opened.ok) throw new Error(JSON.stringify(opened.refusal));
  const m = await readPdf(
    { doc: opened.doc, engine: fakeEngineDoc([{}]) },
    { anchors: countingAnchors(), form: readForm },
  );
  return new Map(
    (m.form?.fields ?? []).map((f) => [f.fullName.replace(/^topmostSubform\[0\]\./u, ""), f]),
  );
}

const node = (f: FieldModel | undefined): unknown =>
  f?.xfaNode.kind === "bound"
    ? [f.xfaNode.rule, f.xfaNode.path, f.xfaNode.exists, f.xfaNode.shared.length]
    : f?.xfaNode.kind;

describe("XFA binding as the merge binds", () => {
  test("a match=none page adds no level; global fields share a node; a plain dataRef binds; the n-th field takes the n-th node", async () => {
    const f = await fields();
    expect([
      node(f.get("Page1[0].f1_01[0]")),
      node(f.get("Page1[0].c1_1[0]")),
      node(f.get("Page1[0].c1_1[1]")),
      node(f.get("Page1[0].ref1[0]")),
      node(f.get("#subform[1].f1_01[0]")),
    ]).toEqual([
      ["normal", "data/topmostSubform/f1_01", true, 0],
      ["global", "data/topmostSubform/c1_1", true, 1],
      ["global", "data/topmostSubform/c1_1", true, 1],
      ["data_ref", "data/topmostSubform/Group/Item", true, 0],
      ["normal", "data/topmostSubform/f1_01[1]", true, 0],
    ]);
  });

  test("no node by design, a node the data lacks, and what the rules cannot resolve", async () => {
    const f = await fields();
    expect([
      node(f.get("Page1[0].nodata[0]")),
      node(f.get("Page1[0].missing[0]")),
      node(f.get("Page1[0].odd[0]")),
      node(f.get("Page1[0].stray[0]")),
    ]).toEqual([
      "none",
      ["normal", "data/topmostSubform/missing", false, 0],
      "unresolved",
      "unresolved",
    ]);
  });
});
