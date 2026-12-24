// A form field's text of several lines in fields.md: each line break stands there as `\n`, as it is typed, so a word
// changed in it leaves the text its lines.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const NOTE = "The boat pays by the tide.\nThe crew of 4 pays by the week.";

const form = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] /DA (/Helv 11 Tf 0 g) /DR << /Font << /Helv 5 0 R >> >> >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R] >>",
    stream("", "BT /F1 11 Tf 60 720 Td (What else we should know) Tj ET"),
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    `<< /Type /An#6eot /Sub#74ype /Widget /FT /Tx /T (note) /TU (What else we should know) /Ff 4096 /V (${NOTE.replace("\n", "\\n")}) /DA (/Helv 11 Tf 0 g) /P 3 0 R /F 4 /Re#63t [60 600 520 700] >>`,
  ]);

/** The text the file's last revision holds in the field. */
const heldIn = (file: string): string | undefined =>
  [...readFileSync(file, "latin1").matchAll(/\/V\s*\(([^)]*)\)/gu)].at(-1)?.[1]?.replace(/\\n|\\r|\r/gu, "\n");

/** Opens the form, writes `typed` over what fields.md holds, saves, and gives what the field holds then. */
async function after(typed: (fields: string) => string): Promise<{ readonly held: string | undefined; readonly said: string }> {
  const file = written("Moorings.pdf", form());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const path = join(`${file}.ao`, "fields.md");
  writeFileSync(path, typed(readFileSync(path, "utf8")));
  const said = await runAo(["save", file], {});
  expect(said.exit, said.text).toBe(0);
  return { held: heldIn(file), said: said.text };
}

it("stands with its line breaks as they are typed, and keeps them where one of its words is changed", async () => {
  const { held } = await after((x) => {
    expect(x).toContain(NOTE.replace("\n", "\\n"));
    return x.replace("crew of 4", "crew of 5");
  });
  expect(held).toBe(NOTE.replace("4", "5"));
});

it("is untouched where a folder laid out before holds its line break as a stroke", async () => {
  const { held, said } = await after((x) => x.replace("tide.\\nThe", "tide. / The"));
  expect(held).toBe(NOTE);
  expect(said).toContain("Nothing to save");
});
