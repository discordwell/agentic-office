// A mark's colour says what its note finds: a highlight, an underline or an icon takes the ink its line names, as a
// printed note does, and a note of ours shows its ink after its kind in notes.md, where a changed line changes it, in
// the same save as its text. With no ink named a mark keeps its kind's own colour.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { addNotes, letterPage } from "./testing/pdf-written.ts";

afterEach(removeCopies);

const LINES = [
  "Sample 4: chlorine 0.8 mg per litre.",
  "Sample 5: calcium 1.9 mg per litre.",
  "Sample 6: sulfate 12 mg per litre.",
  "Sample 7: iron 0.1 mg per litre.",
];
/** A well survey's results page in Helvetica, room to the right of each line. */
const results = (): Uint8Array =>
  letterPage(LINES.map((l, i) => `0 g BT /F1 10 Tf 72 ${700 - 40 * i} Td (${l}) Tj ET`));

type Rgb = readonly [number, number, number];

/** Each annotation of `subtype` the saved file defines at its last definition: its text, /C and drawing's fill. */
function annots(file: string, subtype: string): { text: string; c: Rgb; fill: Rgb | null }[] {
  const objects = new Map<number, string>();
  for (const m of readFileSync(file, "latin1").matchAll(/(\d+) 0 obj\b([\s\S]*?)endobj/gu))
    objects.set(Number(m[1]), m[2] ?? "");
  const rgb = (s: string | undefined): Rgb => {
    const n = (s ?? "").trim().split(/\s+/u).map(Number);
    return [n[0] ?? -1, n[1] ?? -1, n[2] ?? -1];
  };
  return [...objects.values()]
    .filter((b) => new RegExp(`/Subtype\\s*/${subtype}\\b`, "u").test(b))
    .map((body) => {
      const ap = Number(/\/AP\s*<<\s*\/N\s+(\d+)\s+0\s+R/u.exec(body)?.[1]);
      const drawing = /stream\r?\n([\s\S]*?)\r?\nendstream/u.exec(objects.get(ap) ?? "")?.[1] ?? "";
      const fill = /([\d.]+ [\d.]+ [\d.]+) (?:rg|RG)/u.exec(drawing)?.[1];
      return {
        text: (/\/Contents\s*\(((?:\\.|[^\\)])*)\)/u.exec(body)?.[1] ?? "").replace(
          /\\(.)/gu,
          "$1",
        ),
        c: rgb(/\/C\s*\[([^\]]*)\]/u.exec(body)?.[1]),
        fill: fill === undefined ? null : rgb(fill),
      };
    });
}

/** The hue a reader names: the strongest component, or yellow where red and green lead together. */
function hue([r, g, b]: Rgb): string {
  if (r > 0.9 && g > 0.75 && b < 0.5) return "yellow";
  if (b > r && b > g) return "blue";
  if (g > r && g > b) return "green";
  return r > g && r > b ? "red" : "other";
}

const notesPath = (file: string): string => join(`${file}.ao`, "notes.md");

describe("a mark or an icon", () => {
  it("takes the ink its line names, and its kind's own colour with none", async () => {
    const file = written("Well survey.pdf", results());
    expect((await runAo(["open", file], {})).exit).toBe(0);
    addNotes(file, [
      'highlight in red on page 1 "calcium 1.9 mg": Over the limit.',
      'underline in green on page 1 "sulfate 12 mg": Within the limit.',
      'icon in blue on page 1 "iron 0.1 mg": Retested on site.',
      'on page 1 "chlorine 0.8 mg": As expected.',
    ]);
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    const of = (subtype: string, text: string) =>
      annots(file, subtype).find((a) => a.text === text) ?? { c: [0, 0, 0] as Rgb, fill: null };
    const red = of("Highlight", "Over the limit.");
    const green = of("Underline", "Within the limit.");
    const blue = of("Text", "Retested on site.");
    const plain = of("Highlight", "As expected.");
    expect({
      red: [hue(red.c), red.fill === null ? null : hue(red.fill)],
      green: [hue(green.c), green.fill === null ? null : hue(green.fill)],
      blue: [hue(blue.c), blue.fill === null ? null : hue(blue.fill)],
      plain: hue(plain.c),
    }).toEqual({
      red: ["red", "red"],
      green: ["green", "green"],
      blue: ["blue", "blue"],
      plain: "yellow",
    });
    // A highlight multiplies into the words under it: its ink is a light tint, so they stay dark.
    expect(Math.min(...red.c)).toBeGreaterThan(0.4);
    expect(readFileSync(notesPath(file), "utf8")).toMatch(
      /, highlight in red on "calcium 1\.9 mg"/u,
    );
  });
});

describe("a note whose finding changes", () => {
  it("changes its mark's colour with its text, in the same save, by the ink after its kind", async () => {
    const file = written("Well survey.pdf", results());
    expect((await runAo(["open", file], {})).exit).toBe(0);
    addNotes(file, ['on page 1 "calcium 1.9 mg": Fails: over the limit.']);
    expect((await runAo(["save", file], {})).exit).toBe(0);
    const text = readFileSync(notesPath(file), "utf8");
    writeFileSync(
      notesPath(file),
      text
        .split("\n")
        .map((l) =>
          l.includes("Fails: over the limit.")
            ? l
                .replace(", highlight on ", ", highlight in green on ")
                .replace("Fails: over the limit.", "Passes: the retest reads 0.9 mg.")
            : l,
        )
        .join("\n"),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    const marks = annots(file, "Highlight");
    expect(marks.map((m) => [m.text, hue(m.c), m.fill === null ? null : hue(m.fill)])).toEqual([
      ["Passes: the retest reads 0.9 mg.", "green", "green"],
    ]);
    expect(readFileSync(notesPath(file), "utf8")).toMatch(
      /, highlight in green on "calcium 1\.9 mg".*: Passes: the retest reads 0\.9 mg\./u,
    );
  });
});
