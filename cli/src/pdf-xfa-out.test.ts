// One form, one set of values in every viewer. Acrobat and Reader draw a form that carries XFA data from that data,
// every other viewer from its fields; a value the XFA data has no place for (a field bound to no data) would reach
// only the others. So a fill that writes one takes the XFA layer out, with Reader's usage rights signature, and the
// receipt says so, unless the template computes or checks a value with a script of its own; a fill whose every value
// has a place keeps the XFA data in step.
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

/** Reader's usage rights signature, as a server that grants a form's extended rights writes one. */
const UR3 =
  "<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached /Reference [<< /Type /SigRef /TransformMethod /UR3 /TransformParams << /Type /TransformParams /Form [/FillIn] /V /2.2 >> >>] /ByteRange [0 10 20 10] /Contents <00> >>";

/**
 * A hybrid form of two text fields: the name bound to its data node, the remark bound to none. `template`: its XFA
 * template; `rights`: Reader's usage rights signature in the catalog's /Perms.
 */
function form(template = TEMPLATE, rights = false): Uint8Array {
  const perms = rights ? " /Perms << /UR3 12 0 R >>" : "";
  return pdfBytes([
    `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [8 0 R] /XFA [(template) 5 0 R (datasets) 6 0 R] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 7 0 R >> >> >>${perms} >>`,
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 7 0 R >> >> /Annots [10 0 R 11 0 R] >>",
    stream("", LABELS.map((l, i) => `BT /F1 10 Tf 40 ${704 - 30 * i} Td (${l}) Tj ET`).join("\n")),
    stream("", template),
    stream("", DATASETS),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    "<< /T (form1[0]) /Kids [9 0 R] >>",
    "<< /T (Page1[0]) /Parent 8 0 R /Kids [10 0 R 11 0 R] >>",
    ...["NAME", "REMARK"].map(
      (name, i) =>
        `<< /FT /Tx /T (${name}[0]) /Parent 9 0 R /DA (/Helv 9 Tf 0 g) /Subtype /Widget /P 3 0 R /F 4 /Rect [200 ${700 - 30 * i} 400 ${718 - 30 * i}] >>`,
    ),
    ...(rights ? [UR3] : []),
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

  it("takes Reader's usage rights signature out with the XFA layer, and says the rights are gone", async () => {
    const file = written("Form.pdf", form(TEMPLATE, true));
    await runAo(["open", file], {});
    fill(file, { "Full name": "Ada Sample", Remarks: "Keep the earlier one" });
    const saved = await runAo(["save", file], {});
    const catalog = lastBody(readFileSync(file), 1);
    expect({
      exit: saved.exit,
      xfa: catalog.includes("/XFA"),
      rights: catalog.includes("/UR3"),
      said: saved.text.includes("the form no longer carries Reader's extended rights"),
    }).toEqual({ exit: 0, xfa: false, rights: false, said: true });
  });

  // A script the template alone holds: taking the layer out would drop the form's own calculation or check.
  it.each([
    [
      "computes a value",
      '<calculate><script contentType="application/x-formcalc">1 + 1</script></calculate>',
    ],
    [
      "checks a value",
      '<validate><script contentType="application/x-javascript">this.rawValue != null</script></validate>',
    ],
  ])(
    "keeps the XFA layer, its data in step, when the template %s with a script, and names what Acrobat and Reader will not show",
    async (_what, script) => {
      const template = TEMPLATE.replace(
        '<field name="NAME"/>',
        `<field name="NAME"/><field name="SUM">${script}</field>`,
      );
      const file = written("Form.pdf", form(template));
      await runAo(["open", file], {});
      fill(file, { "Full name": "Ada Sample", Remarks: "Keep the earlier one" });
      const saved = await runAo(["save", file], {});
      expect({
        exit: saved.exit,
        xfa: lastBody(readFileSync(file), 1).includes("/XFA"),
        inStep: lastBody(readFileSync(file), 6).includes("<NAME>Ada Sample</NAME>"),
        unseen:
          /Kept only in the form's AcroForm layer[^\n]*Remarks[^\n]*Acrobat and Reader [^\n]*will not show them/u.test(
            saved.text,
          ),
      }).toEqual({ exit: 0, xfa: true, inStep: true, unseen: true });
    },
  );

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
