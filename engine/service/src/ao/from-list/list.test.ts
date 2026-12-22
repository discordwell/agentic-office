// Any rows of values written as a list, under each separator and each way of writing letters, come back out of the
// workbook made of them.
import fc from "fast-check";
import { expect, it } from "vitest";
import { heldAgainst, listBook, readList } from "./index.ts";

const MARKS = { comma: ",", semicolon: ";", tab: "\t", bar: "|" } as const;
const value = fc.oneof(
  fc.string({ maxLength: 12 }),
  fc.integer().map(String),
  fc.double({ noNaN: true, noDefaultInfinity: true, min: -1e9, max: 1e9 }).map((n) => n.toFixed(2)),
  fc.constantFrom("0073", "1-2", "MAR1", '6" pipe', "two\nlines", "a,b;c\td|e", "=A1", "(12)", "12%", "£1,200", "04/05/2026", "2026-05-04", "TRUE", "1.5E3", "+441632960001", "_x0041_"),
);
const quoted = (s: string): string => `"${s.replaceAll('"', '""')}"`;
const ENCODED = {
  "UTF-8": (s: string) => new TextEncoder().encode(s),
  "UTF-16": (s: string) => new Uint8Array([0xff, 0xfe, ...Buffer.from(s, "utf16le")]),
} as const;

it("a workbook holds every value of the list it is made of", () => {
  fc.assert(
    fc.property(
      fc.array(fc.array(value, { minLength: 2, maxLength: 5 }), { minLength: 1, maxLength: 12 }),
      fc.constantFrom("comma", "semicolon", "tab", "bar"),
      fc.constantFrom("UTF-8", "UTF-16"),
      fc.boolean(),
      (rows, separator, as, header) => {
        const text = rows.map((r) => r.map(quoted).join(MARKS[separator])).join("\r\n");
        const read = readList(ENCODED[as](text), "comma", { separator, order: null, decimal: null, header });
        if (text.includes("\u0000")) return;
        expect(read).not.toBeNull();
        if (read === null || read.rows.length === 0) return;
        const written = rows.flat().filter((v) => v.trim() !== "").length;
        const lists = [{ sheet: "Sheet", read }];
        const held = heldAgainst(listBook(lists), lists);
        expect(held).toMatchObject({ cells: written, wrong: [] });
        read.rows.forEach((row, r) => row.forEach((c, k) => expect(c?.raw ?? "").toBe((rows[r]?.[k] ?? "").trim() === "" ? "" : rows[r]?.[k])));
      },
    ),
    { numRuns: 400 },
  );
});
