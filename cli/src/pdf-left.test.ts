// A save that leaves a value a viewer draws wrong names it last, with its fix, and does not call the file done, even a
// save of other fields. Preview lays a several-line value out itself from its box's top, so it can draw a line of the
// value over a rule printed in the box.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const DONE = "nothing more needs checking";
const HOME = "12 Elm Street\\nSpringfield, OR 97000";
const WORK = "Imaginary Bakery LLC\\nSpringfield, OR 97000";

/**
 * A Letter page of four fields, each named by a label to its left: a one-line name; several-line boxes for a place of
 * work, whose box prints words along its top, and a home address, whose 30 pt box two rules cross 6 and 28.5 pt down;
 * and a 14 pt box of remarks.
 */
const form = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R 7 0 R 8 0 R 9 0 R] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 5 0 R >> >> >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R 7 0 R 8 0 R 9 0 R] >>",
    stream(
      "",
      [
        "BT /F1 10 Tf 40 683 Td (Full name) Tj ET",
        "BT /F1 10 Tf 40 572 Td (Place of work) Tj ET",
        "BT /F1 8 Tf 204 590 Td (Write the business and its town.) Tj ET",
        "BT /F1 10 Tf 40 474 Td (Home address) Tj ET",
        "0 g 190 485.75 340 0.5 re f 190 463.25 340 0.5 re f",
        "BT /F1 10 Tf 40 382 Td (Remarks) Tj ET",
      ].join("\n"),
    ),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    "<< /FT /Tx /T (Person) /TU (Full name) /DA (/Helv 10 Tf 0 g) /Subtype /Widget /P 3 0 R /F 4 /Rect [200 672 450 692] >>",
    "<< /FT /Tx /Ff 4096 /T (Work) /TU (Place of work) /DA (/Helv 9 Tf 0 g) /Subtype /Widget /P 3 0 R /F 4 /Rect [200 552 520 596] >>",
    "<< /FT /Tx /Ff 4096 /T (Home) /TU (Home address) /DA (/Helv 8 Tf 0 g) /Subtype /Widget /P 3 0 R /F 4 /Rect [200 462 520 492] >>",
    "<< /FT /Tx /Ff 4096 /T (Remarks) /TU (Remarks) /DA (/Helv 10 Tf 0 g) /Subtype /Widget /P 3 0 R /F 4 /Rect [200 378 520 392] >>",
  ]);

const fieldsOf = (file: string): string => join(`${file}.ao`, "fields.md");
/** The fields.md line number of the field whose line holds `words`. */
const lineOf = (file: string, words: string): number =>
  readFileSync(fieldsOf(file), "utf8")
    .split("\n")
    .findIndex((l) => l.startsWith("{") && l.includes(words)) + 1;
function set(file: string, words: string, value: string): void {
  const lines = readFileSync(fieldsOf(file), "utf8").split("\n");
  const k = lines.findIndex((l) => l.startsWith("{") && l.includes(words));
  const l = lines[k] ?? "";
  lines[k] = `${l.slice(0, l.lastIndexOf(":") + 1)} ${value}`;
  writeFileSync(fieldsOf(file), lines.join("\n"));
}
const lastLine = (text: string): string => text.trimEnd().split("\n").at(-1) ?? "";

async function saved(file: string): Promise<string> {
  const said = await runAo(["save", file], {});
  expect(said.exit).toBe(0);
  return said.text;
}

describe("a save that leaves a value a viewer draws wrong", () => {
  it("names a value Preview runs over a rule last, through later saves, until it starts with a line break", async () => {
    const file = written("Form.pdf", form());
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const home = lineOf(file, "Home address");
    set(file, "Home address", HOME);
    const first = await saved(file);
    // A later save of another field leaves the address as Preview draws it.
    set(file, "Full name", "Tamsin Sample");
    for (const text of [first, await saved(file)]) {
      expect(lastLine(text)).toMatch(/^Left to fix in Preview/u);
      expect(lastLine(text)).toContain(`fields.md line ${home} `);
      expect(lastLine(text)).toContain("over a rule");
      expect(text).not.toContain(DONE);
    }
    set(file, "Home address", `\\n${HOME}`);
    const text = await saved(file);
    expect(text).not.toContain("Left to fix");
    expect(text).toContain(DONE);
  });

  it("names a value Preview runs over the words printed in its box, until it starts with a line break", async () => {
    const file = written("Form.pdf", form());
    await runAo(["open", file], {});
    const work = lineOf(file, "Place of work");
    set(file, "Place of work", WORK);
    const first = await saved(file);
    expect(lastLine(first)).toMatch(/^Left to fix in Preview/u);
    expect(lastLine(first)).toContain(`fields.md line ${work} `);
    expect(lastLine(first)).toContain("words printed");
    expect(first).not.toContain(DONE);
    set(file, "Place of work", `\\n${WORK}`);
    const second = await saved(file);
    expect(second).not.toContain("Left to fix");
    expect(second).toContain(DONE);
  });

  it("names a value its box cuts off, with the fix, and does not call the file done", async () => {
    const file = written("Form.pdf", form());
    await runAo(["open", file], {});
    const remarks = lineOf(file, "Remarks");
    set(file, "Remarks", "one\\ntwo\\nthree\\nfour\\nfive\\nsix");
    const text = await saved(file);
    expect(text).toContain("is cut off");
    expect(lastLine(text)).toMatch(/^Left to fix: /u);
    expect(lastLine(text)).toContain(`fields.md line ${remarks} `);
    expect(lastLine(text)).toContain("shorter");
    expect(text).not.toContain(DONE);
  });

  it("hands a value its box cuts off over once at the close, through later saves of other fields, until it is written again", async () => {
    const file = written("Form.pdf", form());
    await runAo(["open", file], {});
    const remarks = lineOf(file, "Remarks");
    const handed = async (): Promise<string[]> =>
      (await runAo(["close", file], {})).text.split("\n").filter((l) => l.startsWith("- "));
    set(file, "Remarks", "one\\ntwo\\nthree\\nfour\\nfive\\nsix");
    await saved(file);
    set(file, "Full name", "Isbet Sample");
    await saved(file);
    expect(await handed()).toEqual([
      expect.stringMatching(
        new RegExp(`^- fields\\.md line ${remarks} Remarks: .*is cut off.*\\. Write it shorter there where that keeps every date`, "u"),
      ),
    ]);
    const again = written("Form.pdf", form());
    await runAo(["open", again], {});
    set(again, "Remarks", "one\\ntwo\\nthree\\nfour\\nfive\\nsix");
    await saved(again);
    set(again, "Remarks", "one");
    await saved(again);
    expect((await runAo(["close", again], {})).text).not.toContain("cut off");
  });
});
