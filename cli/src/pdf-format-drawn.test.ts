// A form field filled through its format draws its value as the format shows it, as Acrobat's AF scripts write it:
// its decimals and separators, its currency before or after the number, a negative with a minus, in parentheses or in
// red, a percent with its separators, a date in its pattern, a phone number in its mask. Viewers that draw the
// appearance and run no form script (PDFium, Chrome, a print from them) show that; the stored value stays the plain
// number the format's own scripts read. A field whose format is a script is drawn as written, and the save names it.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

/** A field's format script: one call of an AF function, its parentheses escaped for a PDF string. */
const af = (call: string): string =>
  ` /AA << /F << /S /JavaScript /JS (${call.replace(/[()]/gu, "\\$&")};) >> >>`;

/** Each field: its name, its label printed beside it, and its other keys. */
const FIELDS: readonly (readonly [string, string, string])[] = [
  ["deposit", "Deposit paid", af('AFNumber_Format(2, 0, 0, 0, "$", true)')],
  ["fee", "Fee in kronor", af('AFNumber_Format(2, 2, 0, 0, " kr", false)')],
  ["refund", "Refund owed", af('AFNumber_Format(2, 0, 1, 0, "$", true)')],
  ["loss", "Loss carried", af('AFNumber_Format(0, 0, 3, 0, "", true)')],
  ["share", "Share kept", af("AFPercent_Format(1, 2)")],
  ["visit", "Visit date", af('AFDate_FormatEx("dd/mm/yyyy")')],
  ["phone", "Phone", `${af("AFSpecial_Format(2)")} /MaxLen 10`],
  ["zip", "Postal code", af("AFSpecial_Format(0)")],
  [
    "ref",
    "Reference",
    ' /AA << /F << /S /JavaScript /JS (event.value = "No. " + event.value;) >> >>',
  ],
];

/** A Letter page of FIELDS, a label and a box a row, 30 pt apart. */
function form(): Uint8Array {
  const y = (i: number): number => 700 - 30 * i;
  const refs = FIELDS.map((_, i) => `${i + 6} 0 R`).join(" ");
  return pdfBytes([
    `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [${refs}] /DR << /Font << /Helv 5 0 R >> >> /DA (/Helv 0 Tf 0 g) >> >>`,
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [${refs}] >>`,
    stream(
      "",
      FIELDS.map(([, label], i) => `BT /F1 10 Tf 72 ${y(i) + 4} Td (${label}) Tj ET`).join("\n"),
    ),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    ...FIELDS.map(
      ([name, label, more], i) =>
        `<< /FT /Tx /T (${name}) /TU (${label}) /DA (/Helv 10 Tf 0 g)${more} /Subtype /Widget /P 3 0 R /F 4 /Rect [250 ${y(i)} 420 ${y(i) + 16}] >>`,
    ),
  ]);
}

const fieldsPath = (file: string): string => join(`${file}.ao`, "fields.md");

/** fields.md with `value` after the colon of the line whose label holds `label`. */
function setValue(file: string, label: string, value: string): void {
  const text = readFileSync(fieldsPath(file), "utf8");
  const line = text.split("\n").find((l) => l.startsWith("{") && l.includes(label)) ?? "";
  const k = line.lastIndexOf(":");
  if (line === "" || k < 0) throw new Error(`fields.md has no line for ${label}`);
  writeFileSync(fieldsPath(file), text.replace(line, `${line.slice(0, k + 1)} ${value}`));
}

/** The saved file's objects by number, each at its last definition. */
function objectsOf(file: string): Map<number, string> {
  const objects = new Map<number, string>();
  for (const m of readFileSync(file, "latin1").matchAll(/(\d+) 0 obj\b([\s\S]*?)endobj/gu))
    objects.set(Number(m[1]), m[2] ?? "");
  return objects;
}

const unescaped = (s: string): string => s.replace(/\\([()\\])/gu, "$1");

/** Field `name`'s /V, and the text and fill colour its normal appearance draws. */
function savedField(
  file: string,
  name: string,
): { readonly stored: string; readonly drawn: string; readonly colour: string } {
  const objects = objectsOf(file);
  const body = [...objects.values()].find((b) => b.includes(`/T (${name})`)) ?? "";
  const ap = /\/AP\s*<<\s*\/N\s+(\d+)\s+0\s+R/u.exec(body)?.[1];
  const look =
    /stream\r?\n([\s\S]*?)\r?\nendstream/u.exec(objects.get(Number(ap)) ?? "")?.[1] ?? "";
  return {
    stored: unescaped(/\/V\s*\(((?:\\.|[^\\)])*)\)/u.exec(body)?.[1] ?? ""),
    drawn: [...look.matchAll(/\(((?:\\.|[^\\)])*)\) Tj/gu)]
      .map((m) => unescaped(m[1] ?? ""))
      .join(" "),
    colour: (/ Tf ([^\n]*)/u.exec(look)?.[1] ?? "").trim(),
  };
}

/** The form filled with these values by label, and saved; the receipt's text. */
async function filled(
  values: Readonly<Record<string, string>>,
): Promise<{ file: string; said: string }> {
  const file = written("Garden fees.pdf", form());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  for (const [label, value] of Object.entries(values)) setValue(file, label, value);
  const saved = await runAo(["save", file], {});
  expect(saved.exit).toBe(0);
  return { file, said: saved.text };
}

describe("a value filled through its field's format", () => {
  it("is drawn as the format shows it, and stored as the plain number its scripts read", async () => {
    const { file, said } = await filled({
      "Deposit paid": "52817.4",
      "Fee in kronor": "1234,5",
      "Refund owed": "-75",
      "Loss carried": "-1200",
      "Share kept": "12.5%",
      "Visit date": "2027-03-09",
      Phone: "(612) 555-0147",
      "Postal code": "80913",
    });
    const names = ["deposit", "fee", "refund", "loss", "share", "visit", "phone", "zip"];
    const saved = Object.fromEntries(names.map((n) => [n, savedField(file, n)]));
    // AFNumber_Format's sepStyle 0 is 1,234.56 and 2 is 1.234,56; bCurrencyPrepend false puts the sign after; negStyle
    // 1 is red with no minus and 3 red in parentheses. AFPercent_Format(1, 2) is a tenth with a decimal comma.
    expect(Object.fromEntries(names.map((n) => [n, saved[n]?.drawn]))).toEqual({
      deposit: "$52,817.40",
      fee: "1.234,50 kr",
      refund: "$75.00",
      loss: "(1,200)",
      share: "12,5%",
      visit: "09/03/2027",
      phone: "(612) 555-0147",
      zip: "80913",
    });
    expect({
      deposit: saved["deposit"]?.colour,
      refund: saved["refund"]?.colour,
      loss: saved["loss"]?.colour,
    }).toEqual({ deposit: "0 g", refund: "1 0 0 rg", loss: "1 0 0 rg" });
    // In words, where there is no red, a red negative keeps its minus.
    expect(said.split("\n").find((l) => l.includes("Refund owed"))).toContain('"-$75.00"');
    // A currency sign or a group mark would read as no number to the format's scripts.
    expect(Object.fromEntries(names.map((n) => [n, saved[n]?.stored]))).toEqual({
      deposit: "52817.40",
      fee: "1234,50",
      refund: "-75.00",
      loss: "-1200",
      share: "0.125",
      visit: "09/03/2027",
      phone: "6125550147",
      zip: "80913",
    });
  });

  it("is drawn as written where the format is a script, and the save names that field", async () => {
    const { file, said } = await filled({ Reference: "A-17" });
    expect(savedField(file, "ref")).toMatchObject({ stored: "A-17", drawn: "A-17" });
    const line = said.split("\n").find((l) => l.includes("Reference")) ?? "";
    expect(line).toMatch(/format is a script, which this save did not run/u);
  });
});
