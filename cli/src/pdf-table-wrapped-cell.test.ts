// A ruled table whose rows are boxes of their own, one row's label wrapping to a second line inside its box: the page
// file holds the second line in that label's cell, and a quote across the two lines marks the label.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { addNotes, letterPage } from "./testing/pdf-written.ts";

afterEach(removeCopies);

const COLS = [40, 176, 244, 312, 380];
const ROWS: [string[], string[], number][] = [
  [["cover", "and", "payout"], ["one", "two", "three"], 15.6],
  [["q.", "umbrellas"], ["100", "200", "300"], 15.6],
  [["r.", "ferry", "waits"], ["25", "35", "45"], 15.6],
  [["s.", "kites"], ["400", "500", "600"], 15.6],
  [["excess,", "per", "named", "walker,", "per"], ["275", "175", "75"], 25.2],
];

/** A word's width in 8 pt Helvetica, near enough to set the next word after it. */
const width = (w: string): number =>
  [...w].reduce((n, c) => n + 8 * (/[mw]/u.test(c) ? 0.833 : /[filt,.]/u.test(c) ? 0.278 : /[r]/u.test(c) ? 0.333 : /[ksvxyz]/u.test(c) ? 0.5 : 0.556), 0);

/** One word a text object, as a typesetter writes them; each row a stroked box with its own column rules. */
const TABLE = (() => {
  const out: string[] = [];
  let y = 700;
  for (const [label, values, h] of ROWS) {
    y -= h;
    out.push(`q 0.5 w 0 0 0 RG ${COLS[0]} ${y} 340 ${h} re S Q`);
    const ty = y + h - 10.68;
    let x = 43;
    for (const w of label) {
      out.push(`BT /F1 8 Tf ${x} ${ty} Td (${w}) Tj ET`);
      x += width(w) + 2.6;
    }
    if (label[0] === "excess,") out.push(`BT /F1 8 Tf 43 ${ty - 9.6} Td (outing) Tj ET`);
    values.forEach((v, i) => {
      const at = COLS[i + 1] ?? 0;
      out.push(`q 0.5 w ${at} ${y + h} m ${at} ${y} l S Q`, `BT /F1 8 Tf ${at + 3} ${ty} Td (${v}) Tj ET`);
    });
  }
  out.push("BT /F1 7.5 Tf 40 300 Td (the excess is waived for ferry waits.) Tj ET");
  return letterPage(out);
})();

it("reads a label's wrapped line into its cell, and finds a quote across the two lines", async () => {
  const file = written("Walkway.pdf", TABLE);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const page = readFileSync(join(`${file}.ao`, "pages", "01.md"), "utf8");
  expect(page).toContain("excess, per named walker, per outing | 275 | 175 | 75");
  expect(page.split("\n")).not.toContain("outing");
  addNotes(file, ['on page 1 "excess, per named walker, per outing": the whole label.']);
  const r = await runAo(["save", file], {});
  expect(r.exit, r.text).toBe(0);
  expect(r.text).toContain('on "excess, per named walker, per outing"');
});
