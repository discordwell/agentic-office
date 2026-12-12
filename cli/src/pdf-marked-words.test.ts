// A note about particular words marks those words: `on page 1 "words": text` highlights them, and `underline on ...`
// underlines them, with the note's text on that mark, so a viewer shows the words marked and the text on hover or in
// its list of comments. The mark covers the quoted words on each line they cross, and no more. An icon stays for a
// remark about an area: a line starting `icon`, or a note at a place on a page. A mark of the agent's is changed by
// its text and taken out with its line, as any note of its own.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

/** Courier: every character is 0.6 of the size across (its AFM), so the test knows where each one sits. */
const SIZE = 11;
const CHAR = 0.6 * SIZE;
const LEFT = 72;
const TOP_BASELINE = 700;
const LEADING = 13;
/** One paragraph of two lines. */
const LINES = [
  "The shed roof needs new felt before the rains come in",
  "late in the year, and the gutter on the north side leaks.",
];

/** A Letter page of LINES in Courier, or turned by 90 with the lines drawn to read across it as it is shown. */
function roof(rotate: 0 | 90 = 0): Uint8Array {
  const shown = LINES.map((l, i) => {
    const base = TOP_BASELINE - LEADING * i;
    // On a page turned by 90, a shown point (x, top) is the user point (top, x), and a line runs up the page.
    const m = rotate === 0 ? `1 0 0 1 ${LEFT} ${base}` : `0 1 -1 0 ${792 - base} ${LEFT}`;
    return `BT /F1 ${SIZE} Tf ${m} Tm (${l}) Tj ET`;
  });
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Rotate ${rotate} /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>`,
    stream("", shown.join("\n")),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Courier /Encoding /WinAnsiEncoding >>",
  ]);
}

const addLine = (file: string, line: string): void => {
  const notes = join(`${file}.ao`, "notes.md");
  writeFileSync(notes, `${readFileSync(notes, "utf8").trimEnd()}\n${line}\n`);
};
const notesOf = (file: string): string => readFileSync(join(`${file}.ao`, "notes.md"), "utf8");

interface Marked {
  readonly text: string;
  /** Each quad as its corners' extent in the page's space. */
  readonly quads: readonly { x0: number; y0: number; x1: number; y1: number }[];
  readonly popup: boolean;
  /** Its appearance's drawing. */
  readonly drawing: string;
}

/** Each annotation of `subtype` the saved file defines, at its last definition. */
function marked(file: string, subtype: string): Marked[] {
  const objects = new Map<number, string>();
  for (const m of readFileSync(file, "latin1").matchAll(/(\d+) 0 obj\b([\s\S]*?)endobj/gu))
    objects.set(Number(m[1]), m[2] ?? "");
  return [...objects.values()]
    .filter((b) => new RegExp(`/Subtype\\s*/${subtype}\\b`, "u").test(b))
    .map((body) => {
      const q = (/\/QuadPoints\s*\[([^\]]*)\]/u.exec(body)?.[1] ?? "").trim().split(/\s+/u);
      const n = q.map(Number);
      const quads = [];
      for (let i = 0; i + 7 < n.length; i += 8) {
        const xs = [n[i], n[i + 2], n[i + 4], n[i + 6]].map((v) => v ?? 0);
        const ys = [n[i + 1], n[i + 3], n[i + 5], n[i + 7]].map((v) => v ?? 0);
        quads.push({
          x0: Math.min(...xs),
          y0: Math.min(...ys),
          x1: Math.max(...xs),
          y1: Math.max(...ys),
        });
      }
      const ap = Number(/\/AP\s*<<\s*\/N\s+(\d+)\s+0\s+R/u.exec(body)?.[1]);
      const form = objects.get(ap) ?? "";
      return {
        text: (/\/Contents\s*\(((?:\\.|[^\\)])*)\)/u.exec(body)?.[1] ?? "").replace(
          /\\(.)/gu,
          "$1",
        ),
        quads,
        popup: /\/Popup\s+\d+\s+0\s+R/u.test(body),
        drawing: /stream\r?\n([\s\S]*?)\r?\nendstream/u.exec(form)?.[1] ?? "",
      };
    });
}

/** Where `words` sit on line `k` of LINES, in the page's space: their left and right ends, and their baseline. */
function wordsAt(k: number, words: string): { x0: number; x1: number; base: number } {
  const at = (LINES[k] ?? "").indexOf(words);
  if (at < 0) throw new Error(`"${words}" is not on line ${k}`);
  return {
    x0: LEFT + at * CHAR,
    x1: LEFT + (at + words.length) * CHAR,
    base: TOP_BASELINE - LEADING * k,
  };
}

/** How far inside a word's first or last character a mark may start or end: a letter's ink is narrower than its cell. */
const INK = CHAR / 4;

/**
 * The quad covers the words across, reaching no further than the space each side of them, and covers their letters'
 * height on their own line, short of the letters of the lines above and below.
 */
function expectCovers(
  quad: Marked["quads"][number] | undefined,
  w: ReturnType<typeof wordsAt>,
): void {
  expect(quad).toBeDefined();
  if (quad === undefined) return;
  expect({
    left: quad.x0 <= w.x0 + INK && quad.x0 >= w.x0 - CHAR,
    right: quad.x1 >= w.x1 - INK && quad.x1 <= w.x1 + CHAR,
    foot: quad.y0 <= w.base + 0.5 && quad.y0 > w.base - LEADING + SIZE / 2,
    head: quad.y1 >= w.base + SIZE / 2 && quad.y1 < w.base + LEADING,
  }).toEqual({ left: true, right: true, foot: true, head: true });
}

describe("a note about quoted words", () => {
  it("highlights them on each line they cross, its text on the highlight", async () => {
    const file = written("Roof.pdf", roof());
    await runAo(["open", file], {});
    addLine(file, 'on page 1 "the rains come in late": Which month exactly?');
    const saved = await runAo(["save", file], {});
    const marks = marked(file, "Highlight");
    expect({
      exit: saved.exit,
      highlights: marks.length,
      icons: marked(file, "Text").length,
    }).toEqual({ exit: 0, highlights: 1, icons: 0 });
    const m = marks[0];
    expect({ text: m?.text, popup: m?.popup, quads: m?.quads.length }).toEqual({
      text: "Which month exactly?",
      popup: true,
      quads: 2,
    });
    expectCovers(m?.quads[0], wordsAt(0, "the rains come in"));
    expectCovers(m?.quads[1], wordsAt(1, "late"));
    // Its drawing fills each quad, multiplied into the page so the words stay as dark as they were.
    expect((m?.drawing.match(/\bf\b/gu) ?? []).length).toBe(2);
    expect(readFileSync(file, "latin1")).toMatch(/\/BM\s*\/Multiply/u);
    // Read again, the file lists it as a highlight over those words, the agent's own.
    await runAo(["open", file], {});
    expect(notesOf(file)).toMatch(
      /^\{\w{6}\} page 1, highlight on "the rains come in late"[^\n]*: Which month exactly\?$/mu,
    );
  });

  it("underlines them when its line starts `underline`", async () => {
    const file = written("Roof.pdf", roof());
    await runAo(["open", file], {});
    addLine(file, 'underline on page 1 "new felt": Felt or slate?');
    const saved = await runAo(["save", file], {});
    const marks = marked(file, "Underline");
    expect({
      exit: saved.exit,
      underlines: marks.length,
      highlights: marked(file, "Highlight").length,
    }).toEqual({
      exit: 0,
      underlines: 1,
      highlights: 0,
    });
    expect(marks[0]?.text).toBe("Felt or slate?");
    expectCovers(marks[0]?.quads[0], wordsAt(0, "new felt"));
    // The underline is a stroke along the words' foot.
    expect(marks[0]?.drawing).toMatch(/\bS\b/u);
  });

  it("marks the words it quotes on a page turned by 90, as the page is shown", async () => {
    const file = written("Turned.pdf", roof(90));
    await runAo(["open", file], {});
    addLine(file, 'on page 1 "the gutter on the north side": Since when?');
    expect((await runAo(["save", file], {})).exit).toBe(0);
    await runAo(["open", file], {});
    expect(notesOf(file)).toMatch(
      /page 1, highlight on "the gutter on the north side"[^\n]*: Since when\?$/mu,
    );
  });
});

describe("a note about an area", () => {
  it("is an icon: a line starting `icon` at words that name it, or a note at a place on a page", async () => {
    const file = written("Roof.pdf", roof());
    await runAo(["open", file], {});
    addLine(file, 'icon on page 1 "shed roof": The whole roof, not one part.');
    addLine(file, "on page 1, 50% down: Photos of the loft to follow.");
    const saved = await runAo(["save", file], {});
    expect({
      exit: saved.exit,
      icons: marked(file, "Text").length,
      marks: marked(file, "Highlight").length + marked(file, "Underline").length,
    }).toEqual({ exit: 0, icons: 2, marks: 0 });
  });
});

describe("a highlight of the agent's", () => {
  it("is changed by its text and taken out with its line", async () => {
    const file = written("Roof.pdf", roof());
    await runAo(["open", file], {});
    addLine(file, 'on page 1 "gutter": Clear it first.');
    expect((await runAo(["save", file], {})).exit).toBe(0);
    const notes = join(`${file}.ao`, "notes.md");
    writeFileSync(notes, notesOf(file).replace("Clear it first.", "Clear and refix it first."));
    const changed = await runAo(["save", file], {});
    expect({ exit: changed.exit, text: marked(file, "Highlight").map((m) => m.text) }).toEqual({
      exit: 0,
      text: ["Clear and refix it first."],
    });
    writeFileSync(
      notes,
      notesOf(file)
        .split("\n")
        .filter((l) => !l.includes("Clear and refix it first."))
        .join("\n"),
    );
    const removed = await runAo(["save", file], {});
    await runAo(["open", file], {});
    expect({ exit: removed.exit, listed: notesOf(file).includes("highlight on") }).toEqual({
      exit: 0,
      listed: false,
    });
  });
});
