// A value is drawn from the size the form itself sets its box: the box's own /DA, else its field's, else the form's.
// A value written again starts there, not from a size an earlier save stored smaller, and the receipt says each size
// against the form's. A save that fills boxes holding only the form's own defaults replaces nothing and adds one
// revision, so the form's sizes stay in the file for the next save.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const HELV = "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>";

/** Each fields.md line whose label is a key of `values` given its value: after its facts' "]:", else its ":". */
function fill(file: string, values: Readonly<Record<string, string>>): void {
  const path = join(`${file}.ao`, "fields.md");
  const lines = readFileSync(path, "utf8")
    .split("\n")
    .map((l) => {
      const key = Object.keys(values).find((k) => l.includes(`} ${k} [`) || l.includes(`} ${k}:`));
      const at = l.includes("]:") ? l.indexOf("]:") + 2 : l.indexOf(":") + 1;
      return key === undefined ? l : `${l.slice(0, at)} ${values[key] ?? ""}`;
    });
  writeFileSync(path, lines.join("\n"));
}

/** The size the saved file's /DA of object `n` sets, as its last definition holds it. */
function daSize(file: string, n: number): number {
  const bodies = [...readFileSync(file, "latin1").matchAll(/(\d+) 0 obj\b([\s\S]*?)endobj/gu)];
  const body = bodies.filter((m) => Number(m[1]) === n).at(-1)?.[2] ?? "";
  return Number(/\/DA\s*\([^)]*?([\d.]+)\s+Tf/u.exec(body)?.[1] ?? "0");
}

const lineOf = (text: string, label: string): string =>
  text.split("\n").find((l) => l.includes(` ${label}:`)) ?? "";
const revisions = (file: string): number =>
  readFileSync(file, "latin1").split("startxref").length - 1;

/** Floor and Door: boxes 12.9 pt high that wrap, set at 9.5 pt in Times, holding the form's own placeholder. */
const twoBoxes = (): Uint8Array => {
  const box = (name: string, x: number): string =>
    `<< /FT /Tx /T (${name}) /V (Write here) /DV (Write here) /Ff 4096 /DA (0.5 0.5 0.5 rg /TiRo 9.5 Tf) /Subtype /Widget /P 3 0 R /Rect [${x} 680 ${x + 54.9} 692.9] >>`;
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R 7 0 R] /NeedAppearances true /DR << /Font << /TiRo 5 0 R >> >> >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Contents 4 0 R /Resources << /Font << /F1 8 0 R >> >> /Annots [6 0 R 7 0 R] >>",
    stream("", "BT /F1 9 Tf 20 683 Td (Floor) Tj ET\nBT /F1 9 Tf 160 683 Td (Door) Tj ET"),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Times-Roman /Encoding /WinAnsiEncoding >>",
    box("floor", 52.8),
    box("door", 200),
    HELV,
  ]);
};

it("starts a value written again from the form's size, after a save that filled the form's defaults", async () => {
  const file = written("Boxes.pdf", twoBoxes());
  await runAo(["open", file], {});
  fill(file, { Floor: "GROUND", Door: "QUARTER" });
  const first = await runAo(["save", file, "--close"], {});
  expect(first.exit).toBe(0);
  // Filling the form's own defaults hides nothing: one revision is added, and the form's sizes stay in the first.
  expect(first.text).toMatch(/in one revision added after the file's first/u);
  expect(revisions(file)).toBe(2);
  // QUARTER is stored smaller than the box's height lets GROUND be: the next value must not start from it.
  expect(daSize(file, 7)).toBeLessThan(daSize(file, 6));

  await runAo(["open", file], {});
  fill(file, { Door: "RIGHT" });
  const second = await runAo(["save", file], {});
  expect(second.exit).toBe(0);
  expect(second.text).not.toMatch(/not written/iu);
  // Both boxes start from the form's 9.5 pt and take the size their equal height gives a short value.
  expect(daSize(file, 7)).toBe(daSize(file, 6));
  expect(lineOf(second.text, "Door")).toContain(
    `drawn at ${daSize(file, 7)} pt to fit, smaller than the form's 9.5 pt`,
  );
});

it("sets a size an earlier save stored smaller back to the form's when the new value fits it", async () => {
  const file = written(
    "Code.pdf",
    pdfBytes([
      "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 5 0 R >> >> >> >>",
      "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
      "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R] >>",
      stream("", "BT /F1 10 Tf 72 702 Td (Code) Tj ET"),
      HELV,
      "<< /FT /Tx /T (code) /DA (/Helv 10 Tf 0 g) /Subtype /Widget /P 3 0 R /F 4 /Rect [180 698 240 714] >>",
    ]),
  );
  await runAo(["open", file], {});
  fill(file, { Code: "CODE-123456" });
  expect((await runAo(["save", file, "--close"], {})).exit).toBe(0);
  expect(daSize(file, 6)).toBeLessThan(10);

  await runAo(["open", file], {});
  fill(file, { Code: "A1" });
  const said = await runAo(["save", file], {});
  expect(said.exit).toBe(0);
  expect(daSize(file, 6)).toBe(10);
  expect(lineOf(said.text, "Code")).toContain("text size set back to the form's 10 pt");
});

/** Count: a box 270 by 32 pt that wraps, set at 10.5 pt, holding a value that is not the form's own. */
const countForm = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] /DA (0 g /Helv 10.5 Tf) /DR << /Font << /Helv 5 0 R >> >> >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R] >>",
    stream("", "BT /F1 10.5 Tf 72 702 Td (Count) Tj ET"),
    HELV,
    "<< /FT /Tx /T (count) /Ff 4096 /DA (0 g /Helv 10.5 Tf) /V (half a crate) /Sub#74ype /Widget /P 3 0 R /F 4 /R#65ct [150 690 420 722] >>",
  ]);
const LONG =
  "forty crates of early pears, twelve of late ones, nine of the small sour kind and three more that no one could put a name to";

/** What a save that replaced a value says, true only where no revision of the file holds the earlier one. */
const WHOLE =
  "with the file written whole from what it holds now, so no earlier value or note text that this save or an earlier one replaced or removed stays in it";

it("draws a short value at the form's size again after a long one, written whole, was drawn smaller", async () => {
  const file = written("Count.pdf", countForm());
  await runAo(["open", file], {});
  fill(file, { Count: LONG });
  const long = await runAo(["save", file], {});
  expect(long.text).toContain(WHOLE);
  expect(readFileSync(file, "latin1")).not.toContain("half a crate");
  expect(daSize(file, 6)).toBeLessThan(10.5);

  fill(file, { Count: "six crates" });
  const short = await runAo(["save", file, "--close"], {});
  expect({ exit: short.exit, size: daSize(file, 6) }).toEqual({ exit: 0, size: 10.5 });
  expect(short.text).toContain(WHOLE);
  expect(readFileSync(file, "latin1")).not.toContain("forty crates");
  expect(lineOf(short.text, "Count")).toContain("text size set back to the form's 10.5 pt");

  // The same holds when the folder is closed between the two saves.
  await runAo(["open", file], {});
  fill(file, { Count: LONG });
  expect((await runAo(["save", file, "--close"], {})).exit).toBe(0);
  await runAo(["open", file], {});
  fill(file, { Count: "two crates" });
  const reopened = await runAo(["save", file], {});
  expect(daSize(file, 6)).toBe(10.5);
  expect(lineOf(reopened.text, "Count")).toContain("text size set back to the form's 10.5 pt");
});

it("says the size a value it cuts off is drawn at as the size drawn, which a later value may go under", async () => {
  const file = written("Count.pdf", countForm());
  await runAo(["open", file], {});
  // No size shows fifteen times the long value whole, so it is drawn at the least size a value starts from.
  fill(file, { Count: Array.from({ length: 15 }, () => LONG).join(" ") });
  const cut = lineOf((await runAo(["save", file], {})).text, "Count");
  expect(cut).toMatch(/the box shows ".*" at [\d.]+ pt, the size drawn; ".*" is cut off/u);
  const said = Number(/ at ([\d.]+) pt, the size drawn/u.exec(cut)?.[1]);

  fill(file, { Count: `${LONG} ${LONG} ${LONG}` });
  const later = lineOf((await runAo(["save", file], {})).text, "Count");
  const drawn = Number(/drawn at ([\d.]+) pt to fit/u.exec(later)?.[1] ?? "0");
  expect(drawn).toBeGreaterThan(0);
  expect(drawn).toBeLessThan(said);
});

it("draws a box at the size its own /DA sets, under a larger one of the form or of a box beside it", async () => {
  // The form's /DA sets 12 pt, which Account holder takes; Reference and Account set their own 8 pt.
  const file = written(
    "Sizes.pdf",
    pdfBytes([
      "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R 7 0 R 8 0 R] /DA (/Helv 12 Tf 0 g) /DR << /Font << /Helv 5 0 R >> >> >> >>",
      "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
      "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R 7 0 R 8 0 R] >>",
      stream(
        "",
        [
          "BT /F1 10 Tf 72 702 Td (Reference) Tj ET",
          "BT /F1 10 Tf 72 672 Td (Account) Tj ET",
          "BT /F1 10 Tf 72 642 Td (Account holder) Tj ET",
        ].join("\n"),
      ),
      HELV,
      "<< /FT /Tx /T (reference) /DA (/Helv 8 Tf 0 g) /Subtype /Widget /P 3 0 R /F 4 /Rect [180 698 300 714] >>",
      "<< /FT /Tx /T (account) /DA (/Helv 8 Tf 0 g) /Subtype /Widget /P 3 0 R /F 4 /Rect [180 668 250 684] >>",
      "<< /FT /Tx /T (holder) /Subtype /Widget /P 3 0 R /F 4 /Rect [180 638 480 654] >>",
    ]),
  );
  await runAo(["open", file], {});
  fill(file, { Reference: "Short", Account: "ACCOUNT 12" });
  const said = await runAo(["save", file], {});
  expect(said.exit).toBe(0);
  expect([daSize(file, 6), daSize(file, 7)]).toEqual([8, 8]);
  expect(lineOf(said.text, "Reference")).toContain("drawn at 8 pt as the form sets it");
  expect(lineOf(said.text, "Account")).not.toMatch(/smaller than/u);
});

it("says nothing of a size drawn for a box a save empties, where nothing is drawn", async () => {
  const file = written("Boxes.pdf", twoBoxes());
  await runAo(["open", file], {});
  fill(file, { Floor: "", Door: "QUARTER" });
  const save = await runAo(["save", file], {});
  const [floor, door] = [lineOf(save.text, "Floor"), lineOf(save.text, "Door")];
  expect({
    exit: save.exit,
    emptied: floor.includes('"Write here" → ""'),
    drawn: /drawn at|to fit|say so in your reply/u.test(floor),
    filled: /drawn at [\d.]+ pt to fit/u.test(door),
  }).toEqual({ exit: 0, emptied: true, drawn: false, filled: true });
});
