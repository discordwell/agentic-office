// What the form itself sets a box is still known after a save of the page list, which writes the file whole: a value
// written after it starts from the form's size, width and one line, not from those an earlier save fitted a long value
// with. The box's size may be its own or its field's, whose widget then holds none.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { lastBody, pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const LABEL = "Implement lent";
const LONG =
  "Mattock with its spare ash handle, the wedge, both files for the blade and the canvas cover";
const RECT = "120 206 280 222";

/** A two-page slip: one box at 8 pt Helvetica on the first page; object 8 is its field, object 9 its widget if apart. */
const slip = (apart: boolean): Uint8Array => {
  const widget = `/Type /Annot /Subtype /Widget /Rect [${RECT}] /F 4 /P 3 0 R`;
  const field = "/FT /Tx /T (lent) /V (Dibber) /DA (/Helv 8 Tf 0 g)";
  const page = (contents: number, annots: string): string =>
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 400 300] /Contents ${contents} 0 R /Resources << /Font << /F1 7 0 R >> >> ${annots} >>`;
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [8 0 R] /DR << /Font << /Helv 7 0 R >> >> >> >>",
    "<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 >>",
    page(5, `/Annots [${apart ? 9 : 8} 0 R]`),
    page(6, ""),
    stream(
      "",
      `BT /F1 14 Tf 40 250 Td (Lending slip) Tj ET\nBT /F1 9 Tf 40 213 Td (${LABEL}) Tj ET\n0.5 w 120 206 160 16 re S`,
    ),
    stream("", "BT /F1 11 Tf 40 250 Td (Rules of the store) Tj ET"),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    ...(apart
      ? [`<< ${field} /Kids [9 0 R] >>`, `<< ${widget} /Parent 8 0 R >>`]
      : [`<< ${widget} ${field} >>`]),
  ]);
};

/** One line of a file of the folder changed by `to`, then the file saved: what the save says. */
async function save(
  file: string,
  part: string,
  has: string,
  to: (line: string) => string,
): Promise<string> {
  const path = join(`${file}.ao`, part);
  const lines = readFileSync(path, "utf8").split("\n");
  const at = lines.findIndex((l) => l.startsWith("{") && l.includes(has));
  expect(at).toBeGreaterThanOrEqual(0);
  const line = to(lines[at] ?? "");
  writeFileSync(path, [...lines.slice(0, at), line, ...lines.slice(at + 1)].join("\n"));
  const said = await runAo(["save", file], {});
  expect({ exit: said.exit, refused: said.text.includes("Not written") }).toEqual({
    exit: 0,
    refused: false,
  });
  return said.text;
}
const valued =
  (value: string) =>
  (line: string): string =>
    `${line.slice(0, line.includes("]:") ? line.indexOf("]:") + 2 : line.indexOf(":") + 1)} ${value}`;

it.each([
  ["its own", false],
  ["its field's", true],
])("starts a value from the form's size, %s, after a save that turned a page", async (_, apart) => {
  const file = written("Slip.pdf", slip(apart));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  expect(await save(file, "fields.md", LABEL, valued(LONG))).toContain("now set to wrap");
  await save(file, "page-order.md", "} page 2 ", (l) => `${l} · turn right`);

  const said = await save(file, "fields.md", LABEL, valued("Mattock"));
  const body = (n: number): string => lastBody(readFileSync(file), n);
  const widget = body(apart ? 9 : 8);
  expect({
    turned: /\/Rotate\s+90/u.test(body(4)),
    wraps: /\/Ff\b/u.test(body(8)),
    rect: /\/Rect\s*\[\s*([^\]]*?)\s*\]/u.exec(widget)?.[1],
    size: Number(/\/DA\s*\([^)]*?([\d.]+)\s+Tf/u.exec(widget)?.[1]),
  }).toEqual({ turned: true, wraps: false, rect: RECT, size: 8 });
  const line = said.split("\n").find((l) => l.includes(` ${LABEL}: `)) ?? "";
  expect(line).toContain("its box is one line again, as the form had it");
  expect(line).toContain("text size set back to the form's 8 pt");
});
