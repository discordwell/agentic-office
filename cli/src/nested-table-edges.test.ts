// A table in a cell wherever it stands: last in its cell or alone there, in the first row or a middle one, two in one
// cell, and one holding a table of its own, which stays one read-only token. Each shows ⟦table⟧ where it sits and its
// lines under its row; a save of nothing leaves the file byte for byte, and a word changed in it is saved there.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { bytesOf, nestedTables, para, PLOT_A, PLOT_B, rota, small, table } from "./testing/nested.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const words = (xml: string): string => xml.replace(/<[^>]+>/gu, "");
/** The body's words with its first table in a cell's taken out: the outer rows' and every other table's. */
const outerWords = (file: string): string =>
  words(mainXml(file).replace(nestedTables(file)[0] ?? "", "⟦table⟧"));
/** A line with its anchors as {}, and a table's look words taken out. */
const shape = (l: string): string =>
  l.replace(/\{[0-9a-z]{6}\}/gu, "{}").replace(/ \[[^\]]*\] ⟦table/u, " ⟦table");
const PLOT_A_LINES = [
  "{}     ⟦table · 3 rows × 3 columns · Table Grid⟧",
  "{}     | Day | Task | Hours |",
  "{}     | Tuesday | Beds | 9 to 12 |",
  "{}     | Saturday | Paths | 2 to 4 |",
];
const PLOT_B_LINES = [
  "{}     ⟦table · 3 rows × 3 columns · Table Grid⟧",
  "{}     | Day | Task | Hours |",
  "{}     | Wednesday | Compost | 8 to 10 |",
  "{}     | Sunday | Seeds | 1 to 3 |",
];
const HEAD = "{} ⟦table · 2 rows × 2 columns · Table Grid⟧";

interface Shape {
  readonly name: string;
  readonly rows: readonly (readonly string[])[];
  /** The body's lines from the outer table's line to the line after it, shaped. */
  readonly lines: readonly string[];
}

const SHAPES: readonly Shape[] = [
  {
    name: "last in its cell, after a paragraph",
    rows: [
      [para("Plot A"), para("Plot B")],
      [para("Gloves are in the shed.") + PLOT_A + para(""), para("Ask before you water.")],
    ],
    lines: [
      HEAD,
      "{} | Plot A | Plot B |",
      "{} | Gloves are in the shed. ¶ {} ⟦table⟧ ¶ {} | Ask before you water. |",
      ...PLOT_A_LINES,
    ],
  },
  {
    name: "alone in its cell",
    rows: [
      [para("Plot A"), para("Plot B")],
      [PLOT_A + para(""), para("Ask before you water.")],
    ],
    lines: [HEAD, "{} | Plot A | Plot B |", "{} | ⟦table⟧ ¶ {} | Ask before you water. |", ...PLOT_A_LINES],
  },
  {
    name: "in the first row, a row after its lines",
    rows: [
      [PLOT_A + para("Gloves are in the shed."), para("Plot B")],
      [para("Rakes"), para("Hoes")],
    ],
    lines: [
      HEAD,
      "{} | ⟦table⟧ ¶ {} Gloves are in the shed. | Plot B |",
      ...PLOT_A_LINES,
      "{} | Rakes | Hoes |",
    ],
  },
  {
    name: "two in one cell",
    rows: [
      [para("Plot A"), para("Plot B")],
      [PLOT_A + PLOT_B + para(""), para("Ask before you water.")],
    ],
    lines: [
      HEAD,
      "{} | Plot A | Plot B |",
      "{} | ⟦table⟧ ¶ {} ⟦table⟧ ¶ {} | Ask before you water. |",
      ...PLOT_A_LINES,
      ...PLOT_B_LINES,
    ],
  },
];

/** The body's lines from the outer table's line on, through the line after the table's. */
const tableLines = (file: string, count: number): string[] => {
  const lines = bodyLines(file);
  const at = lines.findIndex((l) => l.includes("⟦table · ") && !/^\{[0-9a-z]{6}\} {4}/u.test(l));
  return lines.slice(at, at + count).map(shape);
};

describe("a table in a cell, wherever it stands", () => {
  for (const s of SHAPES) {
    describe(s.name, () => {
      it("shows ⟦table⟧ where it sits and its lines under its row", async () => {
        const file = rota("Rota.docx", s.rows);
        await runAo(["open", file], {});
        expect(tableLines(file, s.lines.length + 1)).toEqual([
          ...s.lines,
          "{} The gate code changes in May.",
        ]);
      });

      it("a save of nothing leaves the file byte for byte", async () => {
        const file = rota("Rota.docx", s.rows);
        const before = bytesOf(file);
        await runAo(["open", file], {});
        expect((await runAo(["save", file], {})).exit).toBe(0);
        expect(bytesOf(file).equals(before)).toBe(true);
      });

      it("a word changed on its row is saved in it, the outer rows as they were", async () => {
        const file = rota("Rota.docx", s.rows);
        const outer = outerWords(file);
        await runAo(["open", file], {});
        editBody(file, (ls) =>
          ls.map((l) => (l.endsWith("| Saturday | Paths | 2 to 4 |") ? l.replace("2 to 4", "2 to 5") : l)),
        );
        const saved = await runAo(["save", file], {});
        expect(saved.exit).toBe(0);
        expect(saved.text).toContain('"to 4" → "to 5"');
        const [mine] = nestedTables(file);
        expect(words(mine ?? "")).toContain("SaturdayPaths2 to 5");
        expect(outerWords(file)).toBe(outer);
      });
    });
  }

  it("in a middle row, its words and the next outer row's are saved together, tracked", async () => {
    const file = rota("Rota.docx", [
      [para("Plot A"), para("Plot B")],
      [PLOT_A + para("Gloves are in the shed."), para("Ask before you water.")],
      [para("Rakes"), para("Hoes")],
    ]);
    await runAo(["open", file], {});
    expect(tableLines(file, 8).slice(2)).toEqual([
      "{} | ⟦table⟧ ¶ {} Gloves are in the shed. | Ask before you water. |",
      ...PLOT_A_LINES,
      "{} | Rakes | Hoes |",
    ]);
    editBody(file, (ls) => ls.map((l) => l.replace("| 9 to 12 |", "| 9 to 1 |").replace("| Hoes |", "| Spades |")));
    const saved = await runAo(["save", file, "--track"], {});
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain('"to 12" → "to 1"');
    expect(saved.text).toContain('"Hoes" → "Spades"');
    const [mine] = nestedTables(file);
    expect(mine).toMatch(/<w:ins\b/u);
    expect(mainXml(file).split(mine ?? "")[1]).toMatch(/<w:ins\b[^>]*>.*Spades/u);
  });

  it("a table in a cell of one stays one token, kept as is, when a word on its row changes", async () => {
    const deep = small([["Rakes", "Hoes"]]);
    const holds = table(
      [
        [para("Day"), para("Task"), para("Hours")],
        [para("Tuesday"), para("Beds") + deep + para(""), para("9 to 12")],
        [para("Saturday"), para("Paths"), para("2 to 4")],
      ],
      1400,
    );
    const file = rota("Rota.docx", [
      [para("Plot A"), para("Plot B")],
      [holds + para("Gloves are in the shed."), para("Ask before you water.")],
    ]);
    const [inner] = nestedTables(file, 3);
    await runAo(["open", file], {});
    expect(tableLines(file, 8).slice(3)).toEqual([
      "{}     ⟦table · 3 rows × 3 columns · Table Grid⟧",
      "{}     | Day | Task | Hours |",
      "{}     | Tuesday | Beds ¶ {} ⟦nested table · 1 row × 2 columns · kept as is⟧ ¶ {} | 9 to 12 |",
      "{}     | Saturday | Paths | 2 to 4 |",
      "{} The gate code changes in May.",
    ]);
    editBody(file, (ls) => ls.map((l) => l.replace("| Tuesday | Beds", "| Monday | Beds")));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain('"Tuesday" → "Monday"');
    expect(inner).toBeDefined();
    expect(nestedTables(file, 3)).toEqual([inner]);
  });
});
