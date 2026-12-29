// A form whose values stand twice, in its fields and in XFA data: which place in the data each field has, what the
// form's own arithmetic gives, and what a value does that has no place there.
import { expect, test } from "vitest";
import { ONE_LAYER } from "@agentic-office/contracts/pdf-view";
import { streamBody } from "../../objects/testing/build.ts";
import { fieldLine } from "../../projection/index.ts";
import { FB, formOf } from "../../testing/form.ts";

const xfa = (template: string, data: string, names: readonly string[]) =>
  formOf({
    boxes: names.map((name, i) => ({ name, at: [100, 60 + 30 * i, 300, 78 + 30 * i], keys: "/FT /Tx /DA (/Helv 9 Tf 0 g)" })),
    form: "/XFA [(template) 50 0 R (datasets) 51 0 R]",
    more: [
      { num: 50, body: streamBody("", `<template xmlns="http://www.xfa.org/schema/xfa-template/3.3/">${template}</template>`) },
      { num: 51, body: streamBody("", `<xfa:datasets xmlns:xfa="http://www.xfa.org/schema/xfa-data/1.0/"><xfa:data>${data}</xfa:data></xfa:datasets>`) },
    ],
  });

test("each field has the place in the data that the form's template gives it, counted as its names count", async () => {
  const template = `<subform name="top">
    <subform name="Page1"><bind match="none"/>
      <field name="a"/><field name="g"><bind match="global"/></field><field name="g"><bind match="global"/></field>
      <field name="r"><bind match="dataRef" ref="$.Group.Item"/></field><field name="none"><bind match="none"/></field>
      <field name="missing"/><field name="odd"><bind match="dataRef" ref="$..x"/></field>
    </subform>
    <subform><field name="a"/><area><field name="b"/></area><area name="Set"><field name="b"/></area></subform>
  </subform>`;
  const data = "<top><a>A</a><a>B</a><g>2</g><Group><Item>x</Item></Group><b>1</b><b>2</b></top>";
  const places: Readonly<Record<string, unknown>> = {
    "Page1[0].a[0]": ["a", true],
    "Page1[0].g[0]": ["g", true],
    "Page1[0].g[1]": ["g", true],
    "Page1[0].r[0]": ["Group/Item", true],
    "Page1[0].none[0]": "none",
    "Page1[0].missing[0]": ["missing", false],
    "Page1[0].odd[0]": "unresolved",
    "Page1[0].stray[0]": "unresolved",
    "#subform[1].a[0]": ["a[1]", true],
    "#subform[1].#area[0].b[0]": ["b", true],
    "#subform[1].Set[0].b[1]": ["b[1]", true],
  };
  const form = await xfa(template, data, Object.keys(places).map((n) => `top[0].${n}`));
  const got = Object.keys(places).map((n) => {
    const { xfaNode: at } = form.field(`top[0].${n}`);
    return [n, at.kind === "bound" ? [at.path.replace("data/top/", ""), at.exists] : at.kind];
  });
  expect(Object.fromEntries(got)).toEqual(places);
});

const JS = 'contentType="application/x-javascript"';
const NUMBER = "<ui><numericEdit/></ui>";
const CLAIM = `<subform name="f">
  <field name="RATE">${NUMBER}</field><field name="MILES">${NUMBER}</field>
  <field name="MILEAGE">${NUMBER}<value><decimal/></value><calculate><script ${JS}>MILEAGE.rawValue = (RATE.rawValue * MILES.rawValue)/100
</script></calculate></field>
  <field name="TIPS">${NUMBER}</field>
  <field name="TOTAL">${NUMBER}<format><picture>num{zzz9.99}</picture></format><calculate><script>Sum(MILEAGE, TIPS)</script></calculate></field>
  <field name="CODE"><calculate><script ${JS}>if (TIPS.rawValue &gt; 0) this.rawValue = "T";</script></calculate></field>
  <field name="OTHER"><bind match="none"/></field>
</subform>`;
const NAMES = ["RATE", "MILES", "MILEAGE", "TIPS", "TOTAL", "CODE"];
const claim = () => xfa(CLAIM, `<f>${NAMES.map((n) => `<${n}/>`).join("")}</f>`, [...NAMES, "OTHER"].map((n) => `f[0].${n}[0]`));

test("the form's plain arithmetic is worked out, a script that is more than that is named, and a worked out field takes no value", async () => {
  const form = await claim();
  const { facts } = form.filled({ "f[0].RATE[0]": "70", "f[0].MILES[0]": "40", "f[0].TIPS[0]": "12.00" });
  expect(facts.computed.map((c) => [c.fullName, c.stored])).toEqual([["f[0].MILEAGE[0]", "28.00"], ["f[0].TOTAL[0]", "40.00"]]);
  expect(facts.notComputed.map((c) => c.fullName)).toEqual(["f[0].CODE[0]"]);
  expect(form.fill({ "f[0].MILEAGE[0]": "5" })).toMatchObject({ ok: false, reason: { code: "calculated_field" } });
});

test("a field with no place in the data says so on its line, and takes its value all the same", async () => {
  const form = await claim();
  const all = new Map((form.model.form?.fields ?? []).map((f) => [f.anchor, f]));
  const facts = (name: string): readonly string[] => fieldLine(form.field(name), form.model, all, FB).facts;
  expect(facts("f[0].OTHER[0]")).toContain(ONE_LAYER);
  expect(facts("f[0].RATE[0]")).not.toContain(ONE_LAYER);
  expect(form.filled({ "f[0].OTHER[0]": "Sample" }).facts.fields[0]?.stored).toBe("Sample");
});
