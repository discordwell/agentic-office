// A field's SOM name as Designer writes the AcroForm full names of USCIS forms: an unnamed container is #class[n], n
// counting every container of its class, and only a page set or a named subform, exclusion group or page area starts
// the count again. A walk that names an unnamed container with nothing, or lets each container count its own, leaves
// most fields of such forms unbound, and a fill of an unbound field is refused.
import { describe, expect, test } from "vitest";
import type { FieldModel } from "@agentic-office/contracts";
import { openObjects } from "../../objects/index.ts";
import { buildPdf, streamBody, type BuildObject } from "../../objects/testing/build.ts";
import { readPdf } from "../../read/index.ts";
import { fakeEngineDoc } from "../../read/testing/engine.ts";
import { countingAnchors } from "../../read/testing/index.ts";
import { readForm } from "../read.ts";

const TEMPLATE = `<template xmlns="http://www.xfa.org/schema/xfa-template/3.3/">
<subform name="form1">
  <pageSet><pageArea name="Page1">
    <field name="Barcode"><bind match="none"/></field>
    <field name="Edition"/>
  </pageArea></pageSet>
  <subform>
    <field name="Name"/>
    <field name="Line1.a"/>
    <area><field name="Alien"/></area>
    <area name="Global"><field name="Alien"/></area>
    <area><field name="Ssn"/></area>
  </subform>
  <subform name="Page1"><field name="Name"/><area><field name="Alien"/></area></subform>
  <subform>
    <subform><field name="Name"/></subform>
    <subform name="Row"><field/><field name="Cell"/></subform>
  </subform>
</subform>
</template>`;
const DATASETS = `<xfa:datasets xmlns:xfa="http://www.xfa.org/schema/xfa-data/1.0/"><xfa:data><form1><Name>a</Name><Line1.a>e</Line1.a><Alien>1</Alien><Alien>2</Alien><Ssn>9</Ssn><Page1><Name>b</Name><Alien>3</Alien></Page1><Name>d</Name><Row><Cell>c</Cell></Row></form1></xfa:data></xfa:datasets>`;

const NAMES = [
  "form1[0].#pageSet[0].Page1[0].Barcode[0]",
  "form1[0].#pageSet[0].Page1[0].Edition[0]",
  "form1[0].#subform[0].Name[0]",
  "form1[0].#subform[0].Line1\\.a[0]",
  "form1[0].#subform[0].#area[0].Alien[0]",
  "form1[0].#subform[0].Global[0].Alien[1]",
  "form1[0].#subform[0].#area[2].Ssn[0]",
  "form1[0].Page1[0].Name[0]",
  "form1[0].Page1[0].#area[0].Alien[0]",
  "form1[0].#subform[2].#subform[3].Name[1]",
  "form1[0].#subform[2].Row[0].#field[0]",
  "form1[0].#subform[2].Row[0].Cell[0]",
];

/** A hybrid form whose AcroForm tree holds a text field at each full name. */
async function fields(): Promise<Map<string, FieldModel>> {
  const objects: BuildObject[] = [];
  const nodes = new Map<string, { num: number; parent: number | null; kids: number[] }>();
  const leaves: number[] = [];
  let next = 10;
  for (const name of NAMES) {
    let parent: number | null = null;
    const parts = name.split(/(?<!\\)\./u);
    for (let i = 0; i < parts.length; i++) {
      const path = parts.slice(0, i + 1).join(".");
      let node = nodes.get(path);
      if (node === undefined) {
        node = { num: next++, parent, kids: [] };
        nodes.set(path, node);
        if (parent !== null) nodes.get(parts.slice(0, i).join("."))?.kids.push(node.num);
        if (i === parts.length - 1) leaves.push(node.num);
      }
      parent = node.num;
    }
  }
  for (const [path, n] of nodes) {
    const t = (path.split(/(?<!\\)\./u).at(-1) ?? "").replaceAll("\\", "\\\\");
    const up = n.parent === null ? "" : ` /Parent ${n.parent} 0 R`;
    const y = 700 - 20 * leaves.indexOf(n.num);
    const body =
      n.kids.length > 0
        ? `<< /T (${t})${up} /Kids [${n.kids.map((k) => `${k} 0 R`).join(" ")}] >>`
        : `<< /FT /Tx /T (${t})${up} /Subtype /Widget /P 3 0 R /Rect [100 ${y} 300 ${y + 15}] >>`;
    objects.push({ num: n.num, body });
  }
  objects.push(
    {
      num: 1,
      body: `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [${nodes.get("form1[0]")?.num ?? 0} 0 R] /XFA [(template) 5 0 R (datasets) 6 0 R] >> >>`,
    },
    { num: 2, body: "<< /Type /Pages /Kids [3 0 R] /Count 1 >>" },
    {
      num: 3,
      body: `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Annots [${leaves.map((l) => `${l} 0 R`).join(" ")}] >>`,
    },
    { num: 4, body: streamBody("", "") },
    { num: 5, body: streamBody("", TEMPLATE) },
    { num: 6, body: streamBody("", DATASETS) },
  );
  const opened = await openObjects(buildPdf(objects, "/Root 1 0 R"));
  if (!opened.ok) throw new Error(JSON.stringify(opened.refusal));
  const m = await readPdf(
    { doc: opened.doc, engine: fakeEngineDoc([{}]) },
    { anchors: countingAnchors(), form: readForm },
  );
  return new Map((m.form?.fields ?? []).map((f) => [f.fullName, f]));
}

const node = (f: FieldModel | undefined): unknown =>
  f?.xfaNode.kind === "bound" ? [f.xfaNode.path, f.xfaNode.exists] : f?.xfaNode.kind;

describe("a field's SOM name", () => {
  test("#class[n] counts every container of the class; an area and an unnamed subform count on through; a page set apart", async () => {
    const f = await fields();
    expect(NAMES.map((n) => node(f.get(n)))).toEqual([
      "none",
      "unresolved",
      ["data/form1/Name", true],
      ["data/form1/Line1.a", true],
      ["data/form1/Alien", true],
      ["data/form1/Alien[1]", true],
      ["data/form1/Ssn", true],
      ["data/form1/Page1/Name", true],
      ["data/form1/Page1/Alien", true],
      ["data/form1/Name[1]", true],
      "unresolved",
      ["data/form1/Row/Cell", true],
    ]);
  });
});
