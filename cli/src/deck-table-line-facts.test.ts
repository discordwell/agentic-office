// A table's widths and cell colours are read wherever they are typed for it: with a colon after their name, on a line of
// their own under its rows, before its box, or beside a fact of their kind the line has, and what is refused on a
// table's line holds back nothing else there.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { bodyRows, rowsPut, stateDeck } from "./testing/state-table.ts";

afterEach(removeCopies);

const LIFTS = ["ref | lift | state", "g-4 | north mast | halted", "g-2 | long jib | slow", "g-1 | slew ring | fine"];
const deck = (): Promise<string> => stateDeck([LIFTS], { halted: "C0392B" });
const LINE = /^\{[a-z0-9]+\} content · table /u;
const WIDE = "widths 3.00, 6.00, 3.13 in";
const lineOf = (file: string): string => readFileSync(slidePath(file, 2), "utf8").split("\n").find((l) => LINE.test(l)) ?? "";

/** A save that writes all of `n` changes, after which there is nothing more to save. */
async function saved(file: string, n: number): Promise<string> {
  const s = await ao("save", file);
  expect(s.text).toMatch(new RegExp(`^Saved Gantry\\.pptx: ${n} changes? written\\.$`, "mu"));
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  return s.text;
}

describe("a table's facts", () => {
  it("are taken with a colon after their name, beside a new width of the same line", async () => {
    const file = await deck();
    edit(file, 2, LINE, (l) => `${l.replace(/widths [\d., ]+ in/u, "widths: 3.00, 6.00, 3.13 in")} · cell fills: row 3 F6B26B · cell text: row 4 7F7F7F`);
    await saved(file, 3);
    expect(lineOf(file)).toContain(WIDE);
    expect(bodyRows(file, 2)).toEqual(["g-4 | north mast | halted C0392B", "g-2 F6B26B | long jib F6B26B | slow F6B26B", "g-1 on 7F7F7F | slew ring on 7F7F7F | fine on 7F7F7F"]);
  });

  it("are taken from lines of their own under its rows, indented or not, and the receipt says so", async () => {
    const file = await deck();
    rowsPut(file, 2, /\} g-1 \|/u, (l) => [l, `  ${WIDE}`, "cell fills: row 3 F6B26B"]);
    const text = await saved(file, 2);
    expect(text).toMatch(/line \d+: `cell fills row 3 F6B26B` is read as a fact of \{[a-z0-9]+\} content, not as words on the slide$/mu);
    expect(lineOf(file)).toContain(WIDE);
    expect(bodyRows(file, 2).slice(0, 2)).toEqual(["g-4 | north mast | halted C0392B", "g-2 F6B26B | long jib F6B26B | slow F6B26B"]);
  });

  it("are taken beside one of their kind the line has, and before its box", async () => {
    const file = await deck();
    edit(file, 2, LINE, (l) => `${l.replace(" · x ", " · no header row marked · x ")} · ${WIDE} · cell fills row 3 F6B26B`);
    await saved(file, 3);
    expect(lineOf(file)).toMatch(new RegExp(` · no header row marked · .* · ${WIDE} · `, "u"));
    expect(bodyRows(file, 2).slice(0, 2)).toEqual(["g-4 | north mast | halted C0392B", "g-2 F6B26B | long jib F6B26B | slow F6B26B"]);
  });

  it("are written though the line's cell fills name no cell or words end it, which alone are refused", async () => {
    const file = await deck();
    edit(file, 2, LINE, (l) => `${l.replace(/widths [\d., ]+ in/u, WIDE)} · cell fills: rwo 3 F6B26B`);
    const s = await ao("save", file);
    expect(s.text).toMatch(/^Saved Gantry\.pptx: 1 change written, 1 not\.$/mu);
    expect(s.text).toContain('"rwo 3 F6B26B" names no cell: write `row 2 accent1` or `{anchor} RRGGBB` after `cell fills`');
    const other = await deck();
    edit(other, 2, LINE, (l) => `${l.replace(/widths [\d., ]+ in/u, WIDE)}: gale`);
    expect((await ao("save", other)).text).toMatch(/^Saved Gantry\.pptx: 1 change written, 1 not\.$/mu);
    expect(lineOf(other)).toContain(WIDE);
  });
});

it("sizes a text box by the size typed after the one its line has", async () => {
  const file = await deck();
  rowsPut(file, 2, /^notes /u, (l) => ["text box · x 1.00 y 5.00 w 5.00 h 0.60 · text 14 pt: oil the slew ring", l]);
  expect((await ao("save", file)).exit).toBe(0);
  edit(file, 2, /oil the slew ring/u, (l) => l.replace(": oil", " · text 20 pt: oil"));
  await saved(file, 1);
  expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/ · text 20 pt.*: oil the slew ring/u);
});
