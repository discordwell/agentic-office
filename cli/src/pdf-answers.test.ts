// A form with no fields is filled where it asks. Its pages print the places for answers: boxes by their labels, a row
// of boxes for one character each, a table's column of empty cells, and tick squares. fields.md lists each place; a
// save writes its value inside the place with no border, at the page's text size or smaller, one character to a box
// in a row of boxes, and a cross inside a square. A value too long for its place is refused, so no answer is drawn
// outside its box.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

type Box = readonly [number, number, number, number];
/** Each line from (x0, y0) to (x1, y1), drawn as a path of its own. */
const lines = (ls: readonly (readonly [number, number, number, number])[]): string =>
  ls.map(([a, b, c, d]) => `${a} ${b} m ${c} ${d} l S`).join("\n");
const text = (x: number, y: number, s: string, font = "F1"): string =>
  `BT /${font} 10 Tf ${x} ${y} Td (${s}) Tj ET`;

/** The places this page prints, in user space: two answer boxes, six character boxes, a column's two cells, squares. */
const SURNAME: Box = [172, 700, 432, 724];
const STREET: Box = [172, 676, 432, 700];
const CODE: Box = [172, 640, 292, 656];
const APPLES: Box = [172, 572, 232, 588];
const YES: Box = [150, 520, 159, 529];

const CMAP = [
  "/CIDInit /ProcSet findresource begin 12 dict begin begincmap",
  "/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def",
  "/CMapName /Adobe-Identity-UCS def /CMapType 2 def",
  "1 begincodespacerange <00> <FF> endcodespacerange",
  "1 beginbfchar <6F> <2610> endbfchar",
  "endcmap CMapName currentdict /CMap defineresource pop end end",
].join("\n");

/** A Letter page that prints a form with no fields: ruled boxes, a table, drawn squares and a printed box character. */
function flatForm(): Uint8Array {
  const drawn = [
    "0 0 0 RG 0.75 w",
    lines([
      [72, 724, 432, 724],
      [72, 700, 432, 700],
      [72, 676, 432, 676],
      [72, 676, 72, 724],
      [172, 676, 172, 724],
      [432, 676, 432, 724],
      [72, 656, 292, 656],
      [72, 640, 292, 640],
      ...[72, 172, 192, 212, 232, 252, 272, 292].map((x) => [x, 640, x, 656] as const),
      ...[604, 588, 572, 556].map((y) => [72, y, 232, y] as const),
      ...[72, 172, 232].map((x) => [x, 556, x, 604] as const),
    ]),
    "150 520 9 9 re S 200 520 9 9 re S",
  ];
  const words = [
    text(76, 708, "Surname"),
    text(76, 684, "Street"),
    text(76, 644, "Code"),
    text(76, 592, "Item"),
    text(176, 592, "Rank"),
    text(76, 576, "Apples"),
    text(76, 560, "Pears"),
    text(76, 522, "Member?"),
    text(163, 522, "Yes"),
    text(213, 522, "No"),
    text(76, 490, "o", "F2"),
    text(90, 490, "I accept the terms."),
  ];
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R /F2 6 0 R >> >> >>",
    stream("", [...drawn, ...words].join("\n")),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    "<< /Type /Font /Subtype /Type1 /BaseFont /ZapfDingbats /ToUnicode 7 0 R >>",
    stream("", CMAP),
  ]);
}

const fieldsPath = (file: string): string => join(`${file}.ao`, "fields.md");
const lineWith = (file: string, words: string): string =>
  readFileSync(fieldsPath(file), "utf8")
    .split("\n")
    .find((l) => l.startsWith("{") && l.includes(words)) ?? "";
/** Each line holding a key's words gets that value after its colon, as an agent's editor leaves it. */
function setValues(file: string, values: Readonly<Record<string, string>>): void {
  const out = readFileSync(fieldsPath(file), "utf8")
    .split("\n")
    .map((l) => {
      const key = Object.keys(values).find((w) => l.startsWith("{") && l.includes(w));
      return key === undefined ? l : `${l.slice(0, l.lastIndexOf(":") + 1)} ${values[key] ?? ""}`;
    });
  writeFileSync(fieldsPath(file), out.join("\n"));
}

interface Typed {
  readonly rect: Box;
  readonly contents: string;
  readonly drawing: string;
  readonly border: number | null;
  readonly size: number | null;
}

/** The free-text notes of the saved file that its last revision lists, each object as that revision writes it. */
function typedNotes(file: string): Typed[] {
  const objects = new Map<number, string>();
  for (const m of readFileSync(file, "latin1").matchAll(/(\d+) 0 obj\b([\s\S]*?)endobj/gu))
    objects.set(Number(m[1]), m[2] ?? "");
  const listed = /\/Annots\s*\[([^\]]*)\]/u.exec(objects.get(3) ?? "")?.[1] ?? "";
  return [...listed.matchAll(/(\d+)\s+0\s+R/gu)].flatMap((m) => {
    const body = objects.get(Number(m[1])) ?? "";
    if (!/\/Subtype\s*\/FreeText\b/u.test(body)) return [];
    const ap = /\/AP\s*<<\s*\/N\s+(\d+)\s+0\s+R/u.exec(body)?.[1];
    const rect = (/\/Rect\s*\[([^\]]*)\]/u.exec(body)?.[1] ?? "").trim().split(/\s+/u).map(Number);
    const w = /\/BS\s*<<\s*\/W\s+([\d.]+)/u.exec(body)?.[1];
    const size = /\/Helv\s+([\d.]+)\s+Tf/u.exec(body)?.[1];
    return [
      {
        rect: [rect[0] ?? 0, rect[1] ?? 0, rect[2] ?? 0, rect[3] ?? 0] as const,
        contents: /\/Contents\s*\(([^)]*)\)/u.exec(body)?.[1] ?? "",
        drawing:
          /stream\r?\n([\s\S]*?)\r?\nendstream/u.exec(objects.get(Number(ap)) ?? "")?.[1] ?? "",
        border: w === undefined ? null : Number(w),
        size: size === undefined ? null : Number(size),
      },
    ];
  });
}

/** `inner` lies within `outer`, to a point. */
const within = (outer: Box, inner: Box): boolean =>
  inner[0] >= outer[0] - 1 &&
  inner[1] >= outer[1] - 1 &&
  inner[2] <= outer[2] + 1 &&
  inner[3] <= outer[3] + 1;
const noteOf = (notes: readonly Typed[], contents: string): Typed | undefined =>
  notes.find((n) => n.contents === contents);
/** Each run a drawing places, at its x in the page's space. */
const runsAt = (n: Typed): { readonly x: number; readonly s: string }[] =>
  [...n.drawing.matchAll(/1 0 0 1 ([\d.-]+) [\d.-]+ Tm \((.)\) Tj/gu)].map((m) => ({
    x: n.rect[0] + Number(m[1]),
    s: m[2] ?? "",
  }));

describe("a form with no fields", () => {
  it("lists the places its pages print for answers, and a save writes each value inside its place", async () => {
    const file = written("Form.pdf", flatForm());
    expect((await runAo(["open", file], {})).exit).toBe(0);
    expect(lineWith(file, "Surname")).toMatch(/\[printed box\]:$/u);
    expect(lineWith(file, "Code")).toMatch(/\[6 printed boxes, one character each\]:$/u);
    expect(lineWith(file, "Apples · Rank")).toMatch(/\[printed box\]:$/u);
    expect(lineWith(file, "Member? · Yes")).toMatch(/\[printed square\]: unchecked$/u);
    expect(lineWith(file, "I accept the terms.")).toMatch(/\[printed square\]: unchecked$/u);

    setValues(file, {
      Surname: "Okafor",
      Street: "12 Mill Lane, Upper Town",
      Code: "AB12CD",
      "Apples · Rank": "1",
      "Member? · Yes": "checked",
    });
    const said = await runAo(["save", file], {});
    expect(said.text).not.toMatch(/not written/iu);
    expect(said.exit).toBe(0);
    expect(said.text).toMatch(/Surname: "" → "Okafor"; it is written inside its printed box/u);
    expect(said.text).toMatch(/one character to a box in its 6 printed boxes/u);
    expect(said.text).toMatch(/a cross is drawn inside its printed square/u);

    const notes = typedNotes(file);
    for (const [value, box] of [
      ["Okafor", SURNAME],
      ["12 Mill Lane, Upper Town", STREET],
      ["AB12CD", CODE],
      ["1", APPLES],
    ] as const) {
      const n = noteOf(notes, value);
      expect({ value, inside: n === undefined ? null : within(box, n.rect) }).toEqual({
        value,
        inside: true,
      });
      expect({ value, border: n?.border }).toEqual({ value, border: 0 });
      expect(n?.size ?? 99).toBeLessThanOrEqual(10);
    }
    const code = noteOf(notes, "AB12CD");
    const runs = code === undefined ? [] : runsAt(code);
    expect(runs.map((r) => r.s).join("")).toBe("AB12CD");
    runs.forEach((r, k) => {
      expect(r.x).toBeGreaterThan(CODE[0] + 20 * k);
      expect(r.x).toBeLessThan(CODE[0] + 20 * (k + 1));
    });
    const tick = noteOf(notes, "X");
    expect(tick === undefined ? null : within(YES, tick.rect)).toBe(true);
    expect(tick?.drawing).toMatch(/\bm\b[\s\S]*\bl\b[\s\S]*\bS\b/u);

    await runAo(["open", file], {});
    expect(lineWith(file, "Surname")).toMatch(/: Okafor$/u);
    expect(lineWith(file, "Member? · Yes")).toMatch(/: checked$/u);
    expect(readFileSync(join(`${file}.ao`, "notes.md"), "utf8")).not.toContain("Okafor");
  });

  it("changes, empties and adds values in place, says each as it is, and refuses one too long for its place", async () => {
    const file = written("Form.pdf", flatForm());
    await runAo(["open", file], {});
    setValues(file, { Surname: "Okafor", "Apples · Rank": "1" });
    expect((await runAo(["save", file], {})).exit).toBe(0);
    setValues(file, {
      Surname: "Okafor-Banks",
      "Apples · Rank": "",
      "Pears · Rank": "2",
      Code: "ABCDEFGH",
    });
    const said = await runAo(["save", file], {});
    expect(said.text).toMatch(/Code: it takes at most 6 characters, and the value has 8/u);
    expect(said.text).toMatch(/Surname: "Okafor" → "Okafor-Banks"/u);
    expect(said.text).toMatch(/Apples · Rank: "1" → ""/u);
    expect(said.text).toMatch(/Pears · Rank: "" → "2"/u);
    const notes = typedNotes(file);
    expect(notes.map((n) => n.contents).sort()).toEqual(["2", "Okafor-Banks"]);
    const changed = noteOf(notes, "Okafor-Banks");
    expect(changed === undefined ? null : within(SURNAME, changed.rect)).toBe(true);
    expect(lineWith(file, "Code")).toMatch(/: ABCDEFGH$/u);
  });
});
