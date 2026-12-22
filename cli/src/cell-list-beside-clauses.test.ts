// A list typed in a table's cell of a contract whose clauses are numbered by their paragraph style is a list of its
// own, from the number typed, and every clause keeps its number: the items joined the clauses, so the cell read
// "Clause 2:" and "Clause 3:" and the contract's own clause 2 became clause 4.
import { afterEach, describe, expect, it } from "vitest";
import { cellText, clause, contract, table } from "./testing/clauses.ts";
import { removeCopies, reopenedLines } from "./testing/files.ts";
import { numbersOf, para, paragraphOf, savedWith, SAVES } from "./testing/lists.ts";

afterEach(removeCopies);

const CLAUSES = ["The mill is let.", "Rent falls due in May.", "Either side may end it."] as const;

/** The contract: a clause, a table whose second cell holds `cell`, two clauses, numbered in the form `number`. */
const withCell = (cell: string, number?: string): string =>
  contract(
    "Mill lease.docx",
    [
      clause(CLAUSES[0]),
      table([para("Part"), para("Steps")], [para("Gate"), cell]),
      para("Kept as it is."),
      clause(CLAUSES[1]),
      clause(CLAUSES[2]),
    ].join(""),
    number,
  );

/** `was` in the cell's line written `now`. */
const typed = (was: string, now: string) => (lines: string[]) =>
  lines.map((l) => (l.includes("| Gate |") ? l.replace(was, now) : l));

/** The numbers the items of the cell's line show, in the folder laid out anew. */
async function labelsOf(file: string): Promise<string[]> {
  const line = (await reopenedLines(file)).find((l) => l.includes("| Gate |")) ?? "";
  return [...line.matchAll(/⟨([^⟩]*)⟩/gu)].map((m) => m[1] ?? "");
}

describe.each(SAVES)("a list typed in a contract's cell, saved $how", ({ flags }) => {
  it("under words in a style of their own is numbered as typed, and no clause's number changes", async () => {
    const file = withCell(cellText("In order"));
    await savedWith(file, flags, typed("In order", "In order ¶ 1. Lift the latch ¶ 2. Oil the hinge"));
    expect(await numbersOf(file, ...CLAUSES)).toEqual(["Clause 1:", "Clause 2:", "Clause 3:"]);
    expect(await labelsOf(file)).toEqual(["1.", "2."]);
  });

  it("beside clauses numbered 1. too is a list of its own", async () => {
    const file = withCell(cellText("In order"), "%1.");
    await savedWith(file, flags, typed("In order", "In order ¶ 1. Lift the latch ¶ 2. Oil the hinge"));
    expect(await numbersOf(file, ...CLAUSES)).toEqual(["1.", "2.", "3."]);
    const [first, second] = ["Lift the latch", "Oil the hinge"].map((w) => paragraphOf(file, w));
    expect(first?.numId).toMatch(/^\d+$/u);
    expect(second?.numId).toBe(first?.numId);
    expect(await labelsOf(file)).toEqual(["1.", "2."]);
  });

  it("under a clause that stands in the cell is a list of its own", async () => {
    const file = withCell(clause("The gate is kept shut."));
    await savedWith(
      file,
      flags,
      typed("kept shut.", "kept shut. ¶ 1. Lift the latch ¶ 2. Oil the hinge"),
    );
    expect(await numbersOf(file, ...CLAUSES)).toEqual(["Clause 1:", "Clause 3:", "Clause 4:"]);
    expect(await labelsOf(file)).toEqual(["Clause 2:", "1.", "2."]);
  });

  it("with the clauses' style named on its lines is a list of its own", async () => {
    const file = withCell(cellText("In order"), "%1.");
    await savedWith(
      file,
      flags,
      typed("In order", "In order ¶ [Clause] 1. Lift the latch ¶ [Clause] 2. Oil the hinge"),
    );
    expect(await numbersOf(file, ...CLAUSES)).toEqual(["1.", "2.", "3."]);
    expect(await labelsOf(file)).toEqual(["1.", "2."]);
    expect(paragraphOf(file, "Oil the hinge").style).toBe("Clause");
  });
});
