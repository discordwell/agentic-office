// A value typed into a one-line box keeps the form's size wherever the box's printed cell has room for it, on either
// side of the box: the box is widened into the free room as far as the value needs, short of the cell's lines and of
// printed labels, before anything is drawn smaller. Only a value its cell has no room for is drawn smaller, and the
// receipt says so.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

type Box = readonly [number, number, number, number];
interface Field {
  readonly name: string;
  readonly label: string;
  /** Its printed cell: the box sits inside it, the label at its top left. */
  readonly cell: Box;
  readonly rect: Box;
}

/**
 * An A4 request form of ruled cells 24 points high, each with an 8 pt label at its top left and a one-line box set at
 * 9.5 pt Helvetica: a box with 32 points free on its left, up to its label, and 105 on its right; a box in the middle
 * of its cell; and a box that reaches its cell's right line, whose cell has no room for a long value.
 */
const FIELDS: readonly Field[] = [
  { name: "keeper", label: "Keeper's full name", cell: [40, 730, 300, 754], rect: [140, 732, 195, 744.9] },
  { name: "wanted", label: "Pressel wanted", cell: [300, 730, 555, 754], rect: [400, 732, 455, 744.9] },
  { name: "note", label: "Warden's note", cell: [40, 700, 300, 724], rect: [110, 702, 298, 714.9] },
];

function form(): Uint8Array {
  const cells = FIELDS.map(({ cell: [x0, y0, x1, y1] }) => `${x0} ${y0} ${x1 - x0} ${y1 - y0} re S`);
  const labels = FIELDS.map((f) => `BT /F1 8 Tf ${f.cell[0] + 2} ${f.cell[1] + 12} Td (${f.label}) Tj ET`);
  const content = ["0.6 G 0.5 w", ...cells, "0 g", ...labels, "BT /F1 14 Tf 40 790 Td (Pressel request) Tj ET"];
  const first = 6;
  const refs = FIELDS.map((_, i) => `${first + i} 0 R`).join(" ");
  const widget = (f: Field): string =>
    `<< /Type /Ann#6Ft /Sub#74ype /Widget /FT /Tx /F 4 /T (${f.name}) /R#65ct [${f.rect.join(" ")}] /P 3 0 R /DA (0 g /Helv 9.5 Tf) /V (Write here) >>`;
  return pdfBytes([
    `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [${refs}] /NeedAppearances true /DR << /Font << /Helv 4 0 R >> >> /DA (0 g /Helv 9.5 Tf) >> >>`,
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Contents 5 0 R /Resources << /Font << /F1 4 0 R >> >> /Annots [${refs}] >>`,
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    stream("", content.join("\n")),
    ...FIELDS.map(widget),
  ]);
}

/** The form saved after each [label, value] of `values` is written on its fields.md line. */
async function filled(values: Readonly<Record<string, string>>): Promise<{ file: string; said: string }> {
  const file = written("Request.pdf", form());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const path = join(`${file}.ao`, "fields.md");
  const lines = readFileSync(path, "utf8")
    .split("\n")
    .map((l) => {
      const label = Object.keys(values).find((k) => l.startsWith("{") && l.includes(`} ${k}: `));
      return label === undefined ? l : `${l.slice(0, l.indexOf(`} ${label}: `) + label.length + 4)}${values[label]}`;
    });
  writeFileSync(path, lines.join("\n"));
  const saved = await runAo(["save", file], {});
  expect(saved.exit).toBe(0);
  return { file, said: saved.text };
}

/** Each object's body as the file's last revision writes it. A key here writes one letter as its hex code. */
function objectsOf(file: string): Map<number, string> {
  const out = new Map<number, string>();
  for (const m of readFileSync(file, "latin1").matchAll(/(\d+) 0 obj\b([\s\S]*?)endobj/gu))
    out.set(Number(m[1]), m[2] ?? "");
  return out;
}

/** The field named `name` as the saved file draws it: its box, its /DA's size and the size its appearance draws at. */
function drawn(file: string, name: string): { box: Box; da: number; ap: number } {
  const objects = objectsOf(file);
  const widget = [...objects.values()].find((b) => b.includes(`/T (${name})`)) ?? "";
  const [x0 = 0, y0 = 0, x1 = 0, y1 = 0] = (/\/R\x65ct\s*\[([^\]]*)\]/u.exec(widget)?.[1] ?? "")
    .trim()
    .split(/\s+/u)
    .map(Number);
  const n = Number(/\/AP\s*<<\s*\/N\s+(\d+)\s+0\s+R/u.exec(widget)?.[1]);
  const look = /stream\r?\n([\s\S]*?)endstream/u.exec(objects.get(n) ?? "")?.[1] ?? "";
  const size = (s: string): number => Number(/([\d.]+)\s+Tf/u.exec(s)?.[1] ?? "0");
  return { box: [x0, y0, x1, y1], da: size(/\/DA\s*\(([^)]*)\)/u.exec(widget)?.[1] ?? ""), ap: size(look) };
}

const lineOf = (said: string, label: string): string =>
  said.split("\n").find((l) => l.includes(` ${label}: "Write here"`)) ?? "";

/** Where an 8 pt Helvetica label printed 2 points into its cell ends: at most 0.6 of its size per character. */
const labelEnd = (f: Field): number => f.cell[0] + 2 + 0.6 * 8 * f.label.length;

describe("a value whose box's printed cell has room for it", () => {
  it("is drawn at the form's size in its box widened into the room on its right, not shrunk", async () => {
    const keeper = FIELDS[0] as Field;
    const { file, said } = await filled({ [keeper.label]: "QUENNA DROSTLE" });
    const { box, da, ap } = drawn(file, keeper.name);
    // QUENNA DROSTLE is about 88 points wide at 9.5 pt Helvetica: more than the box's 55, less than the cell's room.
    expect({ da, ap }).toEqual({ da: 9.5, ap: 9.5 });
    expect({
      clearOfLabel: box[0] > labelEnd(keeper),
      inCell: box[2] < keeper.cell[2] && box[1] >= keeper.cell[1] && box[3] <= keeper.cell[3],
      wideEnough: box[2] - box[0] > 92,
      noWiderThanNeeded: box[2] - box[0] < 140,
    }).toEqual({ clearOfLabel: true, inCell: true, wideEnough: true, noWiderThanNeeded: true });
    const line = lineOf(said, keeper.label);
    expect(line).toContain("its box widened within the printed cell it sits in");
    expect(line).not.toMatch(/to fit|smaller than the form's/u);
  });

  it("is drawn at the form's size where its box sits in the middle of its cell", async () => {
    const wanted = FIELDS[1] as Field;
    const { file, said } = await filled({ [wanted.label]: "TARNBY YARD" });
    const { box, da, ap } = drawn(file, wanted.name);
    expect({ da, ap }).toEqual({ da: 9.5, ap: 9.5 });
    expect(box[0] > labelEnd(wanted) && box[2] < wanted.cell[2]).toBe(true);
    expect(lineOf(said, wanted.label)).not.toMatch(/to fit|smaller than the form's/u);
  });
});

describe("a value whose box's printed cell has no room for it", () => {
  it("is drawn smaller, and the receipt says so", async () => {
    const note = FIELDS[2] as Field;
    const { file, said } = await filled({ [note.label]: "GOSSLE AND YULBECK COME BY THE WEST GATE" });
    const { box, da } = drawn(file, note.name);
    expect(da).toBeLessThan(9.5);
    expect(box[2]).toBeLessThan(note.cell[2]);
    expect(lineOf(said, note.label)).toMatch(/drawn at [\d.]+ pt to fit, .*smaller than the form's 9\.5 pt/u);
  });
});
