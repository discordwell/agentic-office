// A widget's appearance and its read-back: what appearance() draws, decoded by decode.ts through the font, spells the
// value; a comb puts one character in each cell; /Q places the line; a multiline value wraps inside the box, at a size
// PDFKit shows whole too. The font is a stand-in with fixed widths, so the places are checkable.
import { describe, expect, test } from "vitest";
import type { FieldModel } from "@agentic-office/contracts";
import type { AnchorId, ObjRef, PageKey } from "@agentic-office/types";
import type { ObjectDoc } from "../objects/index.ts";
import { appearance, type Drawing } from "./appearance.ts";
import { drawingProblem, drawnRuns } from "./decode.ts";
import type { DrawFont } from "./fonts.ts";

const FONT: DrawFont = {
  name: "Helv",
  entry: { t: "ref", v: "5 0" as ObjRef },
  baseFont: "Helvetica",
  twoByte: false,
  ascent: 718,
  descent: -207,
  encode: (text) => {
    const chars = Array.from(text);
    return {
      codes: chars.filter((c) => c.charCodeAt(0) < 128).map((c) => c.charCodeAt(0)),
      missing: chars.filter((c) => c.charCodeAt(0) >= 128),
    };
  },
  width: () => 500,
  char: (code) => String.fromCharCode(code),
};
const NO_DOC = { get: () => null } as unknown as ObjectDoc;

function widget(
  box: readonly [number, number, number, number],
  q: 0 | 1 | 2,
): FieldModel["widgets"][number] {
  return {
    ref: "9 0" as ObjRef,
    page: "o3" as PageKey,
    box,
    rect: { x0: box[0], top: 0, x1: box[2], bottom: box[3] - box[1] },
    visible: "yes",
    onState: null,
    appearance: "present",
    look: {
      da: "/Helv 10 Tf 0 g",
      font: null,
      fontName: "Helv",
      size: 10,
      color: "#000000",
      quadding: q,
      rotate: 0,
      border: null,
      fill: null,
    },
  };
}
function field(over: Partial<FieldModel["flags"]> & { maxLen?: number } = {}): FieldModel {
  const { maxLen, ...flags } = over;
  return {
    anchor: "k7m2qx" as AnchorId,
    ref: "8 0" as ObjRef,
    fullName: "Field",
    kind: "text",
    value: { v: "empty" },
    defaultValue: null,
    flags: {
      readOnly: false,
      required: false,
      noExport: false,
      multiline: false,
      comb: false,
      password: false,
      fileSelect: false,
      richText: false,
      editable: false,
      multiSelect: false,
      noToggleToOff: false,
      radiosInUnison: false,
      ...flags,
    },
    maxLen: maxLen ?? null,
    choices: [],
    format: null,
    calc: null,
    label: { text: null, source: "name", sure: true, alsoTooltip: null, hint: null },
    tooltip: null,
    widgets: [],
    lockedBy: [],
    xfaNode: { kind: "none" },
    readersAgree: true,
  };
}

function drawn(f: FieldModel, w: FieldModel["widgets"][number], d: Drawing) {
  const { stream } = appearance(NO_DOC, null, f, w, FONT, d);
  if (stream.t !== "stream") throw new Error("not a stream");
  return drawnRuns(stream.v.raw, () => FONT);
}

describe("an appearance read back through its font", () => {
  test("spells a single line, and sits right-aligned under /Q 2", () => {
    const runs = drawn(field(), widget([0, 0, 200, 20], 2), {
      kind: "text",
      text: "Dana Whitfield",
    });
    expect(drawingProblem(runs, "Dana Whitfield", null)).toBeNull();
    const width = 14 * 5;
    expect(runs[0]?.x).toBeCloseTo(200 - 2 - width, 3);
  });

  test("puts one character in each cell of a comb", () => {
    const runs = drawn(field({ comb: true, maxLen: 5 }), widget([0, 0, 100, 20], 0), {
      kind: "text",
      text: "97301",
    });
    expect(runs.map((r) => r.text)).toEqual(["9", "7", "3", "0", "1"]);
    expect(drawingProblem(runs, "97301", { width: 20, count: 5 })).toBeNull();
  });

  test("wraps a multiline value inside the box and keeps every word", () => {
    const text = "418 Alder Way, Marlow, Oregon 97301, United States";
    const runs = drawn(field({ multiline: true }), widget([0, 0, 120, 60], 0), {
      kind: "text",
      text,
    });
    expect(runs.length).toBeGreaterThan(1);
    expect(drawingProblem(runs, text, null)).toBeNull();
  });

  test("an automatic multi-line size PDFKit cuts at its 12 pt is drawn and stored at the largest size it shows whole", () => {
    // PDFKit lays /V out at 12 pt for an automatic size, and at /DA's size rounded half up to a whole point, and draws
    // two lines only in a box at least 30 pt tall at 10 pt, 32 pt at 11 and 34 pt at 12 (macOS PDFKit, 2026-12-09).
    // Twelve words of four characters, 0.5 em each, in a 200 by 30 pt box take two lines. So 10.4 pt, the largest
    // that rounds to 10.
    const auto = widget([0, 0, 200, 30], 0);
    const w = { ...auto, look: { ...auto.look, da: "/Helv 0 Tf 0 g", size: 0 } };
    const text = Array.from({ length: 12 }, () => "abcd").join(" ");
    const { size, store, cut } = appearance(NO_DOC, null, field({ multiline: true }), w, FONT, {
      kind: "text",
      text,
    });
    expect({ size, store, cut }).toEqual({ size: 10.4, store: true, cut: null });
  });

  test("says what PDFKit shows and cuts when no size down to the floor shows the value whole there", () => {
    // Five lines in a 200 by 26.5 pt box: this drawing fits them only at its least automatic size, 4 pt (22 pt of
    // 22.5); five 4 pt lines need 31 pt in PDFKit by the measured rule's sum, and at its own 12 pt it shows the first.
    const auto = widget([0, 0, 200, 26.5], 0);
    const w = { ...auto, look: { ...auto.look, da: "/Helv 0 Tf 0 g", size: 0 } };
    const { size, store, cut } = appearance(NO_DOC, null, field({ multiline: true }), w, FONT, {
      kind: "text",
      text: "a\nb\nc\nd\ne",
    });
    expect({ size, store, cut }).toEqual({
      size: 4,
      store: false,
      cut: 'in viewers that lay the value out themselves, such as Apple Preview, the box shows "a" at 12 pt; "b c d e" is cut off, and no size down to 4 pt shows it whole there',
    });
  });

  test("a drawing that spells another value is named", () => {
    const runs = drawn(field(), widget([0, 0, 200, 20], 0), { kind: "text", text: "Dana" });
    expect(drawingProblem(runs, "Dana Whitfield", null)).toMatch(/draws "Dana"/u);
  });
});

// The least height of a several-line box at which PDFKit (Preview's engine) shows every line of 2 and of 3, by the
// whole-point size it draws at, which is /DA's rounded half up (macOS PDFKit, Helvetica, 0.5 pt steps, 2026-12-09).
const LEAST: Readonly<Record<number, readonly [number, number]>> = {
  6: [20, 27],
  7: [22, 30],
  8: [26, 36],
  9: [28, 39],
  10: [30, 42],
  11: [32, 45],
  12: [34, 48],
  13: [38, 54],
  14: [40, 57],
};

/** `lines` short lines split by CR at a fixed `size` in `font`, in a box `wide` pt wide and `height` tall. */
function fixed(size: number, height: number, lines: number, font = FONT, wide = 300) {
  const w = widget([0, 0, wide, height], 0);
  const da = `/${font.name} ${size} Tf 0 g`;
  const at = { ...w, look: { ...w.look, da, fontName: font.name, size } };
  const text = Array.from({ length: lines }, (_, i) => `Line ${i + 1} of the value`).join("\r");
  const {
    size: drawnAt,
    store,
    cut,
  } = appearance(NO_DOC, null, field({ multiline: true }), at, font, { kind: "text", text });
  return { size: drawnAt, store, cut };
}

describe("a several-line value at a fixed size, as Preview shows it", () => {
  const rows = Object.entries(LEAST).flatMap(([s, least]) =>
    least.map((height, i) => ({ size: Number(s), lines: i + 2, height })),
  );

  test.each(rows)(
    "$lines lines at $size pt stay at the form's size in a box $height pt tall",
    (r) => {
      expect(fixed(r.size, r.height, r.lines)).toEqual({ size: r.size, store: false, cut: null });
    },
  );

  test.each(rows)(
    "$lines lines at $size pt are stored smaller in a box half a point under $height pt",
    (r) => {
      const height = r.height - 0.5;
      const under = Object.entries(LEAST)
        .map(([s, least]) => ({ s: Number(s), least: least[r.lines - 2] ?? Infinity }))
        .filter((x) => x.s < r.size && x.least <= height)
        .at(-1);
      const got = fixed(r.size, height, r.lines);
      expect(got.store).toBe(true);
      expect(got.cut).toBeNull();
      // The largest tenth Preview draws at the largest whole size the box holds, as it rounds half up: 10.4 for 10.
      if (under === undefined) expect(got.size).toBeLessThan(r.size - 0.5);
      else expect(got.size).toBe(under.s + 0.4);
    },
  );

  test("is laid out at its size rounded half up: 10.4 pt as 10, 10.5 and 11.4 pt as 11, 11.5 pt as 12", () => {
    expect(fixed(10.4, 30, 2)).toEqual({ size: 10.4, store: false, cut: null });
    expect(fixed(10.5, 30, 2)).toEqual({ size: 10.4, store: true, cut: null });
    expect(fixed(11.4, 32, 2)).toEqual({ size: 11.4, store: false, cut: null });
    expect(fixed(11.5, 32, 2)).toEqual({ size: 11.4, store: true, cut: null });
  });
});

// The least height of a several-line box at which PDFKit shows every line of 2 and of 3, at whole sizes 6 to 36, in
// Helvetica, Helvetica-Bold and Courier, and in Times-Roman, Times-Bold and Times-Italic (macOS PDFKit, 1 pt steps,
// 2026-12-09). A box a point lower showed a line fewer in every cell.
const ROUND_LEAST: Readonly<Record<2 | 3, readonly number[]>> = {
  2: [
    20, 22, 26, 28, 30, 32, 34, 38, 40, 42, 44, 46, 50, 52, 54, 56, 58, 62, 64, 66, 68, 70, 74, 76,
    78, 80, 82, 86, 88, 90, 92,
  ],
  3: [
    27, 30, 36, 39, 42, 45, 48, 54, 57, 60, 63, 66, 72, 75, 78, 81, 84, 90, 93, 96, 99, 102, 108,
    111, 114, 117, 120, 126, 129, 132, 135,
  ],
};
const TIMES_LEAST: Readonly<Record<2 | 3, readonly number[]>> = {
  2: [
    22, 22, 26, 28, 32, 32, 34, 38, 42, 42, 44, 46, 52, 52, 54, 56, 62, 62, 64, 66, 70, 70, 74, 76,
    80, 80, 82, 86, 90, 90, 92,
  ],
  3: [
    30, 30, 36, 39, 45, 45, 48, 54, 60, 60, 63, 66, 75, 75, 78, 81, 90, 90, 93, 96, 102, 102, 108,
    111, 117, 117, 120, 126, 132, 132, 135,
  ],
};

describe("a several-line value in each font measured, as Preview shows it", () => {
  test.each([
    ["Helvetica", ROUND_LEAST],
    ["Helvetica-Bold", ROUND_LEAST],
    ["Courier", ROUND_LEAST],
    ["Times-Roman", TIMES_LEAST],
    ["Times-Bold", TIMES_LEAST],
    ["Times-Italic", TIMES_LEAST],
  ] as const)(
    "in %s stays at the form's size in the least box, and is stored smaller in one a point lower",
    (baseFont, least) => {
      const font = { ...FONT, name: "F1", baseFont };
      const wrong: string[] = [];
      for (const lines of [2, 3] as const) {
        least[lines].forEach((height, k) => {
          const size = k + 6;
          const at = fixed(size, height, lines, font, 600);
          if (at.store || at.size !== size || at.cut !== null)
            wrong.push(`${lines} lines at ${size} pt in ${height} pt: ${JSON.stringify(at)}`);
          // A point lower: the largest tenth Preview draws at the largest size measured to fit; under 6 pt, any less.
          const holds = least[lines]
            .flatMap((h, j) => (j + 6 < size && h <= height - 1 ? [j + 6] : []))
            .at(-1);
          const got = fixed(size, height - 1, lines, font, 600);
          const sized = holds === undefined ? got.size < size - 0.5 : got.size === holds + 0.4;
          if (!got.store || got.cut !== null || !sized)
            wrong.push(`${lines} lines at ${size} pt in ${height - 1} pt: ${JSON.stringify(got)}`);
        });
      }
      expect(wrong).toEqual([]);
    },
  );
});
