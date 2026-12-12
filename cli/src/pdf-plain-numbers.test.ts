// A field that asks for a number takes a plain number. Words sent with one, such as "about", to a field whose format
// stores a number (AFNumber, AFSpecial) or whose label shows a currency sign, are refused: the receipt names the
// field, gives the number alone, and says the words go in a text field of the form or in the reply. A field that takes
// words keeps them, and a plain number goes in.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const field = (name: string, label: string, y: number, extra = ""): string =>
  `<< /FT /Tx /T (${name}) /TU (${label}) /DA (/Helv 10 Tf 0 g) /Subtype /Widget /P 3 0 R /F 4 /Rect [250 ${y} 400 ${y + 16}]${extra} >>`;
const NUMBER =
  ' /AA << /F << /S /JavaScript /JS (AFNumber_Format\\(0, 0, 0, 0, "", true\\);) >> /K << /S /JavaScript /JS (AFNumber_Keystroke\\(0, 0, 0, 0, "", true\\);) >> >>';
const ZIP =
  " /AA << /F << /S /JavaScript /JS (AFSpecial_Format\\(0\\);) >> /K << /S /JavaScript /JS (AFSpecial_Keystroke\\(0\\);) >> >>";

/** A claim form: an amount by its label's £, a count by its number format, a ZIP code, and a box for remarks. */
const claim = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [5 0 R 6 0 R 7 0 R 8 0 R] /DR << /Font << /Helv 9 0 R >> >> /DA (/Helv 0 Tf 0 g) >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 9 0 R >> >> /Annots [5 0 R 6 0 R 7 0 R 8 0 R] >>",
    stream(
      "",
      [
        ["Cost of the new panes (\\243)", 704],
        ["Panes broken", 674],
        ["Postal code", 644],
        ["Anything else", 614],
      ]
        .map(([s, y]) => `BT /F1 10 Tf 72 ${y} Td (${s}) Tj ET`)
        .join("\n"),
    ),
    field("cost", "Cost of the new panes (£)", 700),
    field("panes", "Panes broken", 670, NUMBER),
    field("zip", "Postal code", 640, ZIP),
    field("else", "Anything else", 610),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
  ]);

const fieldsPath = (file: string): string => join(`${file}.ao`, "fields.md");

/** fields.md with `value` after the colon of the line whose label holds `label`. */
function setValue(file: string, label: string, value: string): void {
  const text = readFileSync(fieldsPath(file), "utf8");
  const line = text.split("\n").find((l) => l.startsWith("{") && l.includes(label)) ?? "";
  const k = line.lastIndexOf(":");
  if (line === "" || k < 0) throw new Error(`fields.md has no line for ${label}`);
  writeFileSync(fieldsPath(file), text.replace(line, `${line.slice(0, k + 1)} ${value}`));
}

/** The value fields.md shows for the field whose label holds `label`, as ao open lays it out again. */
const valueOf = (file: string, label: string): string => {
  const line =
    readFileSync(fieldsPath(file), "utf8")
      .split("\n")
      .find((l) => l.startsWith("{") && l.includes(label)) ?? "";
  return line.slice(line.lastIndexOf(":") + 1).trim();
};

/** The receipt's line for a field it did not write, after "Not written:". */
const unwritten = (said: string, label: string): string => {
  const after = said.split("Not written:")[1] ?? "";
  return after.split("\n").find((l) => l.includes(label)) ?? "";
};

it("refuses words with a number in a field that asks for one, naming the field, the number and where words go", async () => {
  const file = written("Claim.pdf", claim());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  setValue(file, "Cost of the new panes", "about 300");
  setValue(file, "Panes broken", "roughly 12");
  setValue(file, "Postal code", "near 97301");
  setValue(file, "Anything else", "The cost is about 300, a guess until the glazier comes.");
  const said = (await runAo(["save", file], {})).text;
  for (const [label, number] of [
    ["Cost of the new panes", "300"],
    ["Panes broken", "12"],
    ["Postal code", "97301"],
  ] as const) {
    const line = unwritten(said, label);
    expect({
      label,
      number: line.includes(number),
      text: /text field/u.test(line),
      reply: /reply/u.test(line),
    }).toEqual({
      label,
      number: true,
      text: true,
      reply: true,
    });
  }
  // The remarks take words; the file holds no value for the refused fields.
  expect({
    remarks: storedIn(file, "else"),
    cost: storedIn(file, "cost"),
    panes: storedIn(file, "panes"),
  }).toEqual({
    remarks: "The cost is about 300, a guess until the glazier comes.",
    cost: null,
    panes: null,
  });
});

/** The /V the saved file's last definition of field `name` holds, null for none. */
function storedIn(file: string, name: string): string | null {
  const bodies = new Map<number, string>();
  for (const m of readFileSync(file, "latin1").matchAll(/(\d+) 0 obj\b([\s\S]*?)endobj/gu))
    bodies.set(Number(m[1]), m[2] ?? "");
  const body = [...bodies.values()].find((b) => b.includes(`/T (${name})`)) ?? "";
  return /\/V\s*\(((?:\\.|[^\\)])*)\)/u.exec(body)?.[1] ?? null;
}

it("takes the plain number in those fields", async () => {
  const file = written("Claim.pdf", claim());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  setValue(file, "Cost of the new panes", "300");
  setValue(file, "Panes broken", "12");
  const said = (await runAo(["save", file], {})).text;
  await runAo(["open", file], {});
  expect({
    refused: said.includes("Not written:"),
    cost: valueOf(file, "Cost of the new panes"),
    panes: valueOf(file, "Panes broken"),
  }).toEqual({ refused: false, cost: "300", panes: "12" });
});
