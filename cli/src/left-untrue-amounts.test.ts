// An amount someone worked out from two others and typed, in a table's row, a tax line or a sentence of a Word file: a
// save that changes one of the three and leaves the others no longer true is told so, with what they make now.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { left, para, put, table } from "./testing/untrue.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** A bill of three kinds of work, less tax, its tax and with it, then what is said of it. */
const bill = (...said: string[]): string =>
  wordFile(
    "Slipway.docx",
    para("Bill for the slipway") +
      table(
        "Work | Hours | Rate | Amount",
        "Planing | 12 | £35.00 | £420.00",
        "Caulking | 30 | £32.00 | £960.00",
        "Painting | 9 | £28.00 | £252.00",
        "Net |  |  | £1,632.00",
        "VAT 20% |  |  | £326.40",
        "To pay |  |  | £1,958.40",
      ) +
      said.map(para).join(""),
  );

describe("an amount worked out from two others", () => {
  it("is named in the row whose hours a save changed, before the sum it goes into", async () => {
    const [first, ...more] = await left(bill(), put("| 30 |", "| 36 |"));
    expect(first).toBe(
      '"£960.00" in body.md line 5 ("Caulking | 36 | £32.00 | £960.00") was 30 times £32.00, and 36 times £32.00 makes £1,152.00. Put right the one that is wrong, or, if these figures were given so, leave them and name this in your reply.',
    );
    expect(more).toEqual([]);
  });

  it("is named in the tax line once its base is another", async () => {
    const lines = await left(bill(), put("| 9 |", "| 10 |"), put("£252.00", "£280.00"), put("£1,632.00", "£1,660.00"));
    expect(lines).toEqual([
      '"£326.40" in body.md line 8 ("VAT 20% | £326.40") was 20% of £1,632.00, and 20% of £1,660.00 makes £332.00. Put right the one that is wrong, or, if these figures were given so, leave them and name this in your reply.',
      expect.stringMatching(/^"£1,958.40" in body.md line 9 .* they add up to £1,986.40\./u),
    ]);
  });

  it("is what the sums under it make where a row is put in over the first sum", async () => {
    const oiled = (body: string[]): string[] => body.flatMap((l) => (l.includes("| Painting |") ? [l, "| Oiling | 2 | £30.00 | £60.00 |"] : [l]));
    const sums = [oiled, put("£1,632.00", "£1,692.00"), put("£326.40", "£338.40")];
    expect(await left(bill(), ...sums, put("£1,958.40", "£2,030.40"))).toEqual([]);
    expect(await left(bill(), ...sums)).toEqual([expect.stringMatching(/^"£1,958.40" in body.md line 10 .* they add up to £2,030.40\./u)]);
  });

  it("is named in a sentence that works it out", async () => {
    expect(await left(bill("Fifteen boards: 15 pieces at £24 come to £360."), put("15 pieces", "18 pieces"))).toEqual([
      '"£360" in body.md line 10 ("Fifteen boards: 18 pieces at £24 come to £360.") was 15 times £24, and 18 times £24 makes £432. Put right the one that is wrong, or, if these figures were given so, leave them and name this in your reply.',
    ]);
  });
});

describe("a save that leaves every amount as worked out", () => {
  it("is told nothing, nor one whose numbers make another by chance", async () => {
    const all = [put("| 30 | £32.00 | £960.00", "| 40 | £32.00 | £1,280.00"), put("£1,632.00", "£1,952.00")];
    expect(await left(bill(), ...all, put("£326.40", "£390.40"), put("£1,958.40", "£2,342.40"))).toEqual([]);
    const chance = wordFile("Halls.docx", table("Hall | Doors | Seats | Lamps", "East | 4 | 9 | 36", "West | 3 | 8 | 20") + para("Halls 12 and 14 seat 168."));
    expect(await left(chance, put("| 9 |", "| 11 |"), put("12 and 14", "12 and 15"))).toEqual([]);
  });
});

describe("shares that make a hundred", () => {
  const plan = (...rows: string[]): string =>
    wordFile("Roof.docx", table("Part | Share, %", "Scaffold | 11.5", "Roof | 69.2", "Architect | 6.9", "Insulation | 8.8", ...rows));

  it("are told nothing where they miss it by their rounding, and are where one is wrong", async () => {
    const file = (): string => plan("Painting | 3.6", "Total | 100.0");
    const rounded = [put("| 11.5", "| 11.9"), put("| 69.2", "| 68.9")];
    expect(await left(file(), ...rounded)).toEqual([]);
    expect(await left(file(), put("| 11.5", "| 21.5"))).toEqual([expect.stringMatching(/^"100\.0" in .* they add up to 110\.0\./u)]);
  });
});

describe("a sum a Word file prints that does not work out", () => {
  const PLAN = ["Peat: 12 loads × £35 = £402", "Turf is 3 m² × 10² = 300 m²", "Phases 1 + 2 = 12 weeks"];
  const file = (): string => wordFile("Peat plan.docx", PLAN.map(para).join(""));

  it("is named once when the file is opened, and by the save that writes one", async () => {
    const opened = await runAo(["open", file()], {});
    expect(opened.text.split("\n").at(-1)).toBe(
      'A sum the file prints does not work out: body.md line 1 ("Peat: 12 loads × £35 = £402"): 12 loads × £35 makes £420, not £402. Put right what the request covers, and what goes on from it; name the rest in your reply.',
    );
    expect(await left(file(), put("Turf is", "Turf comes to"))).toEqual([]);
    expect(await left(file(), put("£35 = £402", "£36 = £423"))).toEqual([
      'body.md line 1 ("Peat: 12 loads × £36 = £423"): 12 loads × £36 makes £432, not £423. Put right the one that is wrong, or, if these figures were given so, leave them and name this in your reply.',
    ]);
  });
});
