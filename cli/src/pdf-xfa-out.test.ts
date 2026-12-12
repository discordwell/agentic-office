// One form, one set of values in every viewer. Acrobat and Reader draw a form that carries XFA data from that data,
// every other viewer from its fields; a value the XFA data has no place for (a field bound to no data) would reach
// only the others. So a fill that writes one takes the XFA layer out, and the receipt says so; a fill whose every
// value has a place keeps the XFA data in step.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { lastBody, pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const TEMPLATE = `<template xmlns="http://www.xfa.org/schema/xfa-template/3.3/">
<subform name="form1"><subform name="Page1"><bind match="none"/>
  <field name="NAME"/>
  <field name="REMARK"><bind match="none"/></field>
</subform></subform>
</template>`;
const DATASETS = `<xfa:datasets xmlns:xfa="http://www.xfa.org/schema/xfa-data/1.0/"><xfa:data><form1><NAME/></form1></xfa:data></xfa:datasets>`;
const LABELS = ["Full name", "Remarks"];

/** A hybrid form of two text fields: the name bound to its data node, the remark bound to none. */
function form(): Uint8Array {
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [8 0 R] /XFA [(template) 5 0 R (datasets) 6 0 R] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 7 0 R >> >> >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 7 0 R >> >> /Annots [10 0 R 11 0 R] >>",
    stream("", LABELS.map((l, i) => `BT /F1 10 Tf 40 ${704 - 30 * i} Td (${l}) Tj ET`).join("\n")),
    stream("", TEMPLATE),
    stream("", DATASETS),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    "<< /T (form1[0]) /Kids [9 0 R] >>",
    "<< /T (Page1[0]) /Parent 8 0 R /Kids [10 0 R 11 0 R] >>",
    ...["NAME", "REMARK"].map(
      (name, i) =>
        `<< /FT /Tx /T (${name}[0]) /Parent 9 0 R /DA (/Helv 9 Tf 0 g) /Subtype /Widget /P 3 0 R /F 4 /Rect [200 ${700 - 30 * i} 400 ${718 - 30 * i}] >>`,
    ),
  ]);
}

const fieldsFile = (file: string): string => join(`${file}.ao`, "fields.md");
const lineWith = (file: string, words: string): string =>
  readFileSync(fieldsFile(file), "utf8")
    .split("\n")
    .find((l) => l.startsWith("{") && l.includes(words)) ?? "";
function fill(file: string, values: Readonly<Record<string, string>>): void {
  const lines = readFileSync(fieldsFile(file), "utf8").split("\n");
  writeFileSync(
    fieldsFile(file),
    lines
      .map((l) => {
        const k = Object.keys(values).find((w) => l.startsWith("{") && l.includes(w));
        return k === undefined ? l : `${l.slice(0, l.lastIndexOf(":") + 1)} ${values[k] ?? ""}`;
      })
      .join("\n"),
  );
}

describe("a fill of a form that carries XFA data", () => {
  it("takes the XFA layer out when it writes a value the XFA data has no place for", async () => {
    const file = written("Form.pdf", form());
    await runAo(["open", file], {});
    fill(file, { "Full name": "Ada Sample", Remarks: "Keep the earlier one" });
    const saved = await runAo(["save", file], {});
    await runAo(["open", file], {});
    expect({
      exit: saved.exit,
      said: saved.text.includes("The form's XFA layer is taken out"),
      xfa: lastBody(readFileSync(file), 1).includes("/XFA"),
      name: lineWith(file, "Full name").endsWith(": Ada Sample"),
      remark: lineWith(file, "Remarks").endsWith(": Keep the earlier one"),
    }).toEqual({ exit: 0, said: true, xfa: false, name: true, remark: true });
  });

  it("keeps the XFA layer, in step, when every value it writes has a place there", async () => {
    const file = written("Form.pdf", form());
    await runAo(["open", file], {});
    fill(file, { "Full name": "Ada Sample" });
    const saved = await runAo(["save", file], {});
    expect({
      exit: saved.exit,
      xfa: lastBody(readFileSync(file), 1).includes("/XFA"),
      inStep: lastBody(readFileSync(file), 6).includes("<NAME>Ada Sample</NAME>"),
    }).toEqual({ exit: 0, xfa: true, inStep: true });
  });
});
