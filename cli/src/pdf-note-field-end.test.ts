// A note on a form field has its icon at that field. On a ruled form whose fields fill their printed cells edge to
// edge, a field with no free place in its own cell has its icon over the end of its own box that its value leaves
// empty, clear of the value and of the printed labels, not in the page margin beside the row's last field. Where the
// value fills its box the icon goes further off, and the receipt names the field it then sits beside. A field with
// room in its cell keeps its icon beside it there, as before.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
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
  readonly rect: Box;
  readonly value: string;
  /** Its printed cell's width, when wider than the field's 2 points each side. */
  readonly cell?: number;
}

/** A row of four printed cells whose fields fill them edge to edge, each cell's label printed at its top left. */
const row = (third: string): Field[] => [
  { name: "paddler", label: "Paddler", rect: [38, 688, 204, 702], value: "Vesk Brask" },
  { name: "tiller", label: "Tiller", rect: [208, 688, 304, 702], value: "T-9" },
  { name: "deck", label: "Deck colour", rect: [308, 688, 444, 702], value: third },
  { name: "slot", label: "Launch slot", rect: [448, 688, 574, 702], value: "Westreach" },
];
/** Lower down, a field that leaves room in its own cell. */
const HELM: Field = {
  name: "helm",
  label: "Helm",
  rect: [38, 538, 120, 552],
  value: "Tamsk Lunnet",
  cell: 540,
};

/** A Letter page of ruled cells, one per field, each 2 points round its field and 30 high, its label inside. */
function card(fields: readonly Field[]): Uint8Array {
  const cells = fields.map(
    ({ rect: [x0, y0, x1], cell }) => `${x0 - 2} ${y0 - 2} ${cell ?? x1 - x0 + 4} 30 re S`,
  );
  const labels = fields.map(
    (f) => `BT /F1 7 Tf ${f.rect[0] + 2} ${f.rect[1] + 20} Td (${f.label}) Tj ET`,
  );
  const title = "BT /F1 14 Tf 36 750 Td (Kayak loan card) Tj ET";
  const content = ["0.6 G 0.5 w", ...cells, ...labels, title];
  const first = 6;
  const widget = (f: Field, i: number): string =>
    `<< /Type /Ann#6Ft /Sub#74ype /Widget /FT /Tx /F 4 /T (${f.name}) /R#65ct [${f.rect.join(" ")}] /P 3 0 R /DA (0 g /Helv 9 Tf) /V (${f.value}) /AP << /N ${first + fields.length + i} 0 R >> >>`;
  const look = (f: Field): string =>
    stream(
      `/Type /XObject /Sub#74ype /Form /BBox [0 0 ${f.rect[2] - f.rect[0]} 14] /Resources << /Font << /Helv 4 0 R >> >>`,
      `/Tx BMC q 1 1 ${f.rect[2] - f.rect[0] - 2} 12 re W n BT 0 g /Helv 9 Tf 2 4 Td (${f.value}) Tj ET Q EMC`,
    );
  const refs = fields.map((_, i) => `${first + i} 0 R`).join(" ");
  return pdfBytes([
    `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [${refs}] /DR << /Font << /Helv 4 0 R >> >> /DA (0 g /Helv 9 Tf) >> >>`,
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 5 0 R /Resources << /Font << /F1 4 0 R >> >> /Annots [${refs}] >>`,
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    stream("", content.join("\n")),
    ...fields.map(widget),
    ...fields.map(look),
  ]);
}

/** The anchor fields.md gives the field labelled `label`. */
function anchorOf(file: string, label: string): string {
  const fields = readFileSync(join(`${file}.ao`, "fields.md"), "utf8");
  const anchor = new RegExp(`^\\{([a-z0-9]+)\\} ${label}:`, "mu").exec(fields)?.[1];
  if (anchor === undefined) throw new Error(`${label} is not in fields.md`);
  return anchor;
}

/**
 * Each sticky note ao wrote in the saved file: its text and its icon as viewers draw it, 24 points square at most. A
 * key in these patterns writes one letter as its hex code, as the keys of the files above write it after a #.
 */
function icons(file: string): Map<string, Box> {
  const out = new Map<string, Box>();
  for (const m of readFileSync(file, "latin1").matchAll(/\d+ 0 obj\b([\s\S]*?)endobj/gu)) {
    const body = m[1] ?? "";
    if (!/\/Sub\x74ype \/Text\b/u.test(body)) continue;
    const rect = /\/R\x65ct \[([^\]]+)\]/u.exec(body)?.[1];
    const text = /\/Contents \(([^)]*)\)/u.exec(body)?.[1];
    if (rect === undefined || text === undefined) continue;
    const [x0 = 0, , , y1 = 0] = rect.trim().split(/\s+/u).map(Number);
    out.set(text, [x0, y1 - 24, x0 + 24, y1]);
  }
  return out;
}

const gap = (a: Box, b: Box): number =>
  Math.hypot(Math.max(0, b[0] - a[2], a[0] - b[2]), Math.max(0, b[1] - a[3], a[1] - b[3]));
const overlaps = (a: Box, b: Box): boolean =>
  a[0] < b[2] && b[0] < a[2] && a[1] < b[3] && b[1] < a[3];
/** A 7 pt Helvetica label's line, at most half its size a character wide, from just below its baseline up. */
const labelBox = (f: Field): Box => [
  f.rect[0] + 2,
  f.rect[1] + 19,
  f.rect[0] + 2 + 3.5 * f.label.length,
  f.rect[1] + 27,
];

/** The card saved with a note on each [label, text] of `on`, after `fill` gives each [label, value] its value. */
async function noted(
  fields: readonly Field[],
  on: readonly [string, string][],
  fill: readonly [string, string][] = [],
): Promise<{ file: string; said: string }> {
  const file = written("Card.pdf", card(fields));
  await runAo(["open", file], {});
  const path = join(`${file}.ao`, "fields.md");
  const filled = fill.reduce(
    (text, [label, value]) => text.replace(new RegExp(`(\\} ${label}:).*`, "u"), `$1 ${value}`),
    readFileSync(path, "utf8"),
  );
  writeFileSync(path, filled);
  const lines = on.map(([label, text]) => `on {${anchorOf(file, label)}}: ${text}\n`).join("");
  appendFileSync(join(`${file}.ao`, "notes.md"), lines);
  const saved = await runAo(["save", file], {});
  expect(saved.exit).toBe(0);
  return { file, said: saved.text };
}

/** The save's line for the note added on the field labelled `label`. */
const lineOf = (said: string, label: string): string =>
  said
    .split("\n")
    .find((l) => l.includes("a note added on page 1, on {") && l.includes(`} ${label}`)) ?? "";

describe("a note on a field whose cell has no free place", () => {
  it("has its icon over the empty end of its own box, nearer it than any other field or label", async () => {
    const fields = [...row("Ochre"), HELM];
    const { file, said } = await noted(fields, [["Deck colour", "The log says saffron."]]);
    const icon = icons(file).get("The log says saffron.");
    if (icon === undefined) throw new Error("no icon for the note");
    const deck = fields[2] as Field;
    const others = fields.filter((f) => f !== deck);
    // Ochre at 9 pt Helvetica ends about 27 points into the box; the icon starts past it and ends inside the box.
    expect({
      afterValue: icon[0] >= deck.rect[0] + 30,
      withinBox: icon[2] <= deck.rect[2] + 1,
      overBox: icon[1] < deck.rect[3] && icon[3] > deck.rect[1],
      nearestOwn: others.every((f) => gap(icon, f.rect) > gap(icon, deck.rect)),
      nearestOwnLabel: others.every((f) => gap(icon, labelBox(f)) > gap(icon, deck.rect)),
      coversLabel: fields.some((f) => overlaps(icon, labelBox(f))),
    }).toEqual({
      afterValue: true,
      withinBox: true,
      overBox: true,
      nearestOwn: true,
      nearestOwnLabel: true,
      coversLabel: false,
    });
    const line = lineOf(said, "Deck colour");
    expect(line).toContain("its icon is over the empty end of its box");
    expect(line).not.toMatch(/in away/u);
  });

  it("names the field its icon sits beside where the value fills the box", async () => {
    const full = "Ochre with saffron bands and a white stripe";
    const fields = [...row(full), HELM];
    const { file, said } = await noted(fields, [["Deck colour", "The log says plain ochre."]]);
    const icon = icons(file).get("The log says plain ochre.");
    if (icon === undefined) throw new Error("no icon for the note");
    const deck = fields[2] as Field;
    expect(overlaps(icon, deck.rect)).toBe(false);
    const slot = anchorOf(file, "Launch slot");
    expect(lineOf(said, "Deck colour")).toContain(
      `its icon is beside {${slot}} Launch slot, the nearest free place: a reader may take it for that field`,
    );
  });

  it("measures the value the same save writes in the box", async () => {
    const fields = [...row("Ochre"), HELM];
    const full = "Ochre with saffron bands and a white stripe";
    const fill: [string, string][] = [["Deck colour", full]];
    const { said } = await noted(fields, [["Deck colour", "Check the bands."]], fill);
    expect(lineOf(said, "Deck colour")).toMatch(/its icon is beside \{[a-z0-9]+\} Launch slot/u);
  });
});

describe("a note on a field with room in its cell", () => {
  it("keeps its icon beside the field in that cell, with nothing said of its place", async () => {
    const fields = [...row("Ochre"), HELM];
    const { file, said } = await noted(fields, [["Helm", "Two crew, not one."]]);
    const icon = icons(file).get("Two crew, not one.");
    if (icon === undefined) throw new Error("no icon for the note");
    expect({
      inCell: icon[0] >= HELM.rect[2] && icon[2] <= 36 + 540 && icon[1] >= 536 && icon[3] <= 566,
      clearOfBox: !overlaps(icon, HELM.rect),
    }).toEqual({ inCell: true, clearOfBox: true });
    expect(lineOf(said, "Helm")).toMatch(/on \{[a-z0-9]+\} Helm$/u);
  });
});
