// The looks a line of format.md gives a range: a font, a line under or through, a place in the row, which a save sets with
// no cell to copy them from; the ways an agent types a look, each read as the word format.md shows; and a number format
// that is no code of Excel's, which is mended or refused, never stored as it stands.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const formatFile = (file: string): string => join(`${file}.ao`, "format.md");

async function ledger(): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Cobles.xlsx");
  await runAo(["new", file], NO_RENDERER);
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), "A1: Coble\nB1: 2027\nA2: Thwart\nB2: 1234.5\nA3: Keelson\nB3: 2\n");
  const s = await runAo(["save", file], NO_RENDERER);
  expect(s.exit, s.text).toBe(0);
  return file;
}

/** Saves with `line` added under the sheet of format.md. */
async function looked(file: string, line: string): Promise<{ exit: number; text: string }> {
  appendFileSync(formatFile(file), `\n## Sheet1\n${line}\n`);
  return runAo(["save", file], NO_RENDERER);
}

/** B2's look as the file holds it. */
function lookOfB2(file: string): Record<string, unknown> {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const c = m.model.sheets[0]?.cells.get(2, 2);
  const look = c === undefined ? undefined : m.model.styles.classOf(c.xf);
  if (look === undefined) throw new Error("B2 has no look");
  const { font, align } = look;
  return {
    face: font.name,
    size: font.size,
    bold: font.bold,
    italic: font.italic,
    underlined: font.underline !== null,
    struck: font.strike,
    color: font.color,
    fill: look.fill,
    number: look.numberFormat.code,
    across: align.horizontal,
    upright: align.vertical,
    wrap: align.wrap,
    turned: align.rotation,
  };
}

const CASES: readonly (readonly [string, Record<string, unknown>, string])[] = [
  ["font Georgia", { face: "Georgia" }, "font Georgia"],
  ["Verdana 12", { face: "Verdana", size: 12 }, "size 12 · font Verdana"],
  ["underlined", { underlined: true }, "underlined"],
  ["strikethrough", { struck: true }, "struck through"],
  ["font red", { color: "FF0000" }, "color FF0000"],
  ["white text", { color: "FFFFFF" }, "color FFFFFF"],
  ["yellow background", { fill: "FFFF00" }, "fill FFFF00"],
  ["currency £", { number: "£#,##0.00" }, "number £#,##0.00"],
  ["comma style", { number: "#,##0.00" }, "number #,##0.00"],
  ["vertical top", { upright: "top" }, "vertical top"],
  ["align middle", { upright: "center" }, "vertical center"],
  ["rotated 90 degrees", { turned: 90 }, "rotate 90"],
  ["rotate -45", { turned: 135 }, "rotate -45"],
  ["all borders", {}, "border"],
  ["border 1 pt", { size: 11 }, "border"],
  ["bold border 2 pt red", { bold: true, size: 11 }, "bold · border medium FF0000"],
  ["bottom border 1px navy", { size: 11 }, "bottom border 002060"],
  ["font size 14", { size: 14 }, "size 14"],
  ["bold, centered", { bold: true, across: "center" }, "bold · align center"],
  ["bold and italic", { bold: true, italic: true }, "bold · italic"],
  ["background FFF2CC", { fill: "FFF2CC" }, "fill FFF2CC"],
  ["fill light gray", { fill: "D9D9D9" }, "fill D9D9D9"],
  ["text color dark red", { color: "C00000" }, "color C00000"],
  ["percent", { number: "0%" }, "number 0%"],
  ["#,##0.00", { number: "#,##0.00" }, "number #,##0.00"],
  ["date dd/mm/yyyy", { number: "dd/mm/yyyy" }, "number dd/mm/yyyy"],
  ["number 2 decimals", { number: "0.00" }, "number 0.00"],
  ["number #,##0 kg", { number: '#,##0" kg"' }, 'number #,##0" kg"'],
];

describe("a look line of format.md", () => {
  it.each(CASES)("%s is set, with no cell that has it, and shown in the folder's own word", async (typed, look, shown) => {
    const file = await ledger();
    const s = await looked(file, `B1:B3: ${typed}`);
    expect(s.exit, s.text).toBe(0);
    expect(lookOfB2(file)).toMatchObject(look);
    expect(readFileSync(formatFile(file), "utf8")).toContain(`B1:B3: ${shown}\n`);
  });

  it("takes a font, a line under and a place in the row off again as their words go", async () => {
    const file = await ledger();
    const plain = lookOfB2(file);
    expect((await looked(file, "B1:B3: font Georgia · underlined · struck through · vertical top · rotate 90 · bold")).exit).toBe(0);
    const text = readFileSync(formatFile(file), "utf8");
    writeFileSync(formatFile(file), text.replace(/^B1:B3: .*$/mu, "B1:B3: bold"));
    const s = await runAo(["save", file], NO_RENDERER);
    expect(s.exit, s.text).toBe(0);
    expect(lookOfB2(file)).toEqual({ ...plain, bold: true, upright: expect.toSatisfy((v) => v === null || v === "bottom") });
  });

  it.each([
    ["number currency", "$#,##0.00"],
    ["currency", "$#,##0.00"],
    ["number date", "d mmm yyyy"],
    ["number short form", "#,##0.00"],
  ])("%s, no code of Excel's, is refused with a code to write", async (typed, code) => {
    const file = await ledger();
    const s = await looked(file, `B1:B3: ${typed}`);
    expect(s.exit).toBe(1);
    expect(s.text).toContain(`number ${code}`);
    expect(lookOfB2(file)["number"]).toBe("General");
  });
});

it("leaves words over a range of a sheet's file that a look may share, as Center or 0%, what its cells say", async () => {
  const file = await ledger();
  appendFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), "D1:D2: Center\nE1:E2: 0%\nF1:F2: Normal\n");
  const s = await runAo(["save", file], NO_RENDERER);
  expect(s.exit, s.text).toBe(0);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const cells = m.model.sheets[0]?.cells;
  expect([4, 5, 6].map((col) => cells?.get(2, col)?.cached)).toMatchObject([
    { kind: "text", s: "Center" },
    { kind: "number", n: 0 },
    { kind: "text", s: "Normal" },
  ]);
});
