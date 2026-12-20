// A text box exported with its prompt as its value holds that prompt as the form's own default too (/V and /DV the
// same), and prints it like any answer. fields.md says so on the box's line, so a box the user wants blank is emptied,
// not left printing the prompt; a box whose value differs from its default says nothing.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const LOOK = "/Type /XObject /Sub#74ype /Form /BBox [0 0 220 16] /Resources << /Font << /Helv 4 0 R >> >>";
/** A text box at height `y` named `label`, holding `value`, with `fallback` as its default. */
const box = (label: string, y: number, value: string, fallback: string, look: number): string =>
  `<< /FT /Tx /T (${label.toLowerCase()}) /TU (${label}) /V (${value}) /DV (${fallback}) /DA (0.5 g /Helv 10 Tf) /Sub#74ype /Widget /P 3 0 R /F 4 /R#65ct [160 ${y} 380 ${y + 16}] /AP << /N ${look} 0 R >> >>`;
const drawn = (value: string): string =>
  stream(LOOK, `/Tx BMC q BT 0.5 g /Helv 10 Tf 2 4 Td (${value}) Tj ET Q EMC`);

/** A Letter page asking three things: two boxes still hold the prompt, one holds an answer. */
const renewal = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [5 0 R 6 0 R 7 0 R] /DR << /Font << /Helv 4 0 R >> >> /DA (/Helv 0 Tf 0 g) >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 8 0 R /Resources << /Font << /F1 4 0 R >> >> /Annots [5 0 R 6 0 R 7 0 R] >>",
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    box("Skipper", 700, "Lyddie Ombrell", "Write here", 9),
    box("Callsign", 670, "Write here", "Write here", 10),
    box("Wherry", 640, "Write here", "Write here", 11),
    stream(
      "",
      [
        "BT /F1 15 Tf 60 750 Td (Wherry renewal) Tj ET",
        "BT /F1 10 Tf 60 704 Td (Skipper) Tj ET",
        "BT /F1 10 Tf 60 674 Td (Callsign) Tj ET",
        "BT /F1 10 Tf 60 644 Td (Wherry) Tj ET",
      ].join("\n"),
    ),
    drawn("Lyddie Ombrell"),
    drawn("Write here"),
    drawn("Write here"),
  ]);

const fieldsOf = (file: string): string => readFileSync(join(`${file}.ao`, "fields.md"), "utf8");

describe("a text box that holds the form's own default", () => {
  it("says on its line that it prints the form's default text", async () => {
    const file = written("Renewal.pdf", renewal());
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const text = fieldsOf(file);
    expect(text).toMatch(/^\{\w+\} Callsign \[prints the form's default text\]: Write here$/mu);
    expect(text).toMatch(/^\{\w+\} Wherry \[prints the form's default text\]: Write here$/mu);
    expect(text).toMatch(/^\{\w+\} Skipper: Lyddie Ombrell$/mu);
  });

  it("prints nothing once its line is emptied, and its line then says nothing of the default", async () => {
    const file = written("Renewal.pdf", renewal());
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const text = fieldsOf(file);
    const emptied = text.replace(/^(\{\w+\} Callsign \[[^\]]*\]:).*$/mu, "$1");
    expect(emptied).not.toBe(text);
    writeFileSync(join(`${file}.ao`, "fields.md"), emptied);
    const said = await runAo(["save", file], {});
    expect(said.exit).toBe(0);
    expect(said.text).toMatch(/Callsign: "Write here" → ""/u);
    expect(fieldsOf(file)).toMatch(/^\{\w+\} Callsign:$/mu);
  });
});
