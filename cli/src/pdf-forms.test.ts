// A hybrid form through ao's folder: its XFA calculations and its field bound to no data. A form such as OF 1164
// computes its totals in XFA scripts, and one such as I-765 binds some answers to no data. fields.md marks a computed
// box and a box the XFA data has no place for, the save computes the plain arithmetic, and its receipt names each
// field it left to the form's scripts and each value kept in one layer only, never "nothing more needs checking".
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ONE_LAYER } from "@agentic-office/contracts/pdf-view";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const JS = 'contentType="application/x-javascript"';
const NUMBER = "<ui><numericEdit/></ui>";
const TEMPLATE = `<template xmlns="http://www.xfa.org/schema/xfa-template/3.3/">
<subform name="form1"><subform name="Page1"><bind match="none"/>
  <field name="RATE">${NUMBER}</field>
  <field name="MILES1">${NUMBER}</field>
  <field name="MILEAGE1">${NUMBER}<value><decimal/></value><calculate><script ${JS}>MILEAGE1.rawValue = (RATE.rawValue * MILES1.rawValue)/100</script></calculate></field>
  <field name="TIPS1">${NUMBER}</field>
  <field name="TOTAL">${NUMBER}<format><picture>num{zzz9.99}</picture></format><calculate><script ${JS}>TOTAL.rawValue = MILEAGE1.rawValue + TIPS1.rawValue</script></calculate></field>
  <field name="CODE"><calculate><script ${JS}>if (TIPS1.rawValue &gt; 0) this.rawValue = "T";</script></calculate></field>
  <field name="OTHER"><bind match="none"/></field>
</subform></subform>
</template>`;
const FIELDS: readonly (readonly [string, string])[] = [
  ["RATE", "Rate in cents"],
  ["MILES1", "Miles driven"],
  ["MILEAGE1", "Mileage owed"],
  ["TIPS1", "Tips paid"],
  ["TOTAL", "Total claimed"],
  ["CODE", "Office code"],
  ["OTHER", "Other names used"],
];
const DATASETS = `<xfa:datasets xmlns:xfa="http://www.xfa.org/schema/xfa-data/1.0/"><xfa:data><form1>${FIELDS.slice(
  0,
  -1,
)
  .map(([n]) => `<${n}/>`)
  .join("")}</form1></xfa:data></xfa:datasets>`;

function claimForm(): Uint8Array {
  const first = 10;
  const kids = FIELDS.map((_, i) => `${first + i} 0 R`).join(" ");
  const labels = FIELDS.map(
    ([, label], i) => `BT /F1 10 Tf 40 ${704 - 30 * i} Td (${label}) Tj ET`,
  ).join("\n");
  const bodies = [
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [8 0 R] /XFA [(template) 5 0 R (datasets) 6 0 R] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 7 0 R >> >> >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 7 0 R >> >> /Annots [${kids}] >>`,
    stream("", labels),
    stream("", TEMPLATE),
    stream("", DATASETS),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    "<< /T (form1[0]) /Kids [9 0 R] >>",
    `<< /T (Page1[0]) /Parent 8 0 R /Kids [${kids}] >>`,
    ...FIELDS.map(
      ([name], i) =>
        `<< /FT /Tx /T (${name}[0]) /Parent 9 0 R /DA (/Helv 9 Tf 0 g) /Subtype /Widget /P 3 0 R /F 4 /Rect [200 ${700 - 30 * i} 400 ${718 - 30 * i}] >>`,
    ),
  ];
  return pdfBytes(bodies);
}

const fieldsFile = (file: string): string => join(`${file}.ao`, "fields.md");
const lineWith = (file: string, words: string): string =>
  readFileSync(fieldsFile(file), "utf8")
    .split("\n")
    .find((l) => l.startsWith("{") && l.includes(words)) ?? "";
function setValues(file: string, values: Readonly<Record<string, string>>): void {
  const lines = readFileSync(fieldsFile(file), "utf8").split("\n");
  const out = lines.map((l) => {
    const words = Object.keys(values).find((w) => l.startsWith("{") && l.includes(w));
    return words === undefined ? l : `${l.slice(0, l.lastIndexOf(":") + 1)} ${values[words] ?? ""}`;
  });
  writeFileSync(fieldsFile(file), out.join("\n"));
}

describe("a hybrid form's calculations and unbound fields in ao's folder", () => {
  it("marks the computed box and the unbound one, computes the arithmetic, and names what the form's scripts must still do", async () => {
    const file = written("Claim.pdf", claimForm());
    expect((await runAo(["open", file], {})).exit).toBe(0);
    expect(lineWith(file, "Mileage owed")).toMatch(/computed by the tools.*cannot be filled/u);
    expect(lineWith(file, "Other names used")).toContain(ONE_LAYER);
    setValues(file, {
      "Rate in cents": "70",
      "Miles driven": "40",
      "Tips paid": "12.00",
      "Other names used": "Morgan Sample",
    });
    const said = await runAo(["save", file], {});
    expect(said.text).toMatch(/Mileage owed, computed again: [^\n]*→ 28\.00/u);
    expect(said.text).toMatch(/Total claimed, computed again: [^\n]*→ 40\.00/u);
    expect(said.text).toMatch(
      /Office code: the form computes it with a script, which this save did not run/u,
    );
    expect(said.text).toMatch(/Kept only in the form's AcroForm layer[^\n]*Other names used/u);
    expect(said.text).not.toContain("nothing more needs checking");
  });
});
