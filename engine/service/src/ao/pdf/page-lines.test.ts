import { expect, test } from "vitest";
import { pageOrderDiff } from "./page-lines.ts";
import { askedOn, turnOf } from "./page-turns.ts";

test("a page line's words ask for a turn as people write it, and words that are none or two are not read as one", () => {
  const turns = { "turn right": 90, "Turned left": 270, "turn 90\u00b0 left": 270, "turn -90": 270, "rotate by 180 degrees": 180, "rotated 90 degrees counter-clockwise": 270, "a quarter turn to the left": 270, "turn upside down": 180, "turn 0": 0 };
  expect(Object.keys(turns).map(turnOf)).toEqual(Object.values(turns));
  for (const words of ["landscape", "right", "90", "turn", "turn 45", "turn right left", "turn over 90", "turn right and stamp it"]) expect([words, turnOf(words)]).toEqual([words, null]);
});

test("what a page line says beyond the words it was laid out with is what it asks for", () => {
  const laid = 'page 3 \u00b7 Letter portrait \u00b7 4 words: "Comfrey \u00b7 beds and paths"';
  for (const [line, asked] of [
    [laid, []],
    ["page 1 \u00b7 Letter portrait", []],
    [`${laid} \u00b7 turn right`, ["turn right"]],
    ['page 3 \u00b7 Letter portrait \u00b7 turn right \u00b7 4 words: "Comfrey \u00b7 beds and paths"', ["turn right"]],
    ["page 3 turn 90", ["turn 90"]],
    [`${laid} # the plan`, []],
    ["page 3 \u00b7 Letter landscape", ["Letter landscape"]],
  ] as const)
    expect(askedOn(line, laid)).toEqual(asked);
});

test("a page list gives each page asked for in its order, and a line that asks for what cannot be is told by its number, with whether the whole list falls with it", () => {
  const laid = '{a1} page 1 \u00b7 A4 portrait \u00b7 1 word: "One"\n{b2} page 2 \u00b7 A4 portrait \u00b7 1 word: "Two"\n';
  const [one = "", two = ""] = laid.split("\n");
  const entries = ["a1", "b2"].map((anchor, k) => ({ anchor, page: k + 1 }));
  const read = (...lines: string[]): ReturnType<typeof pageOrderDiff> =>
    pageOrderDiff(lines.join("\n"), laid, entries as never, ({ name }) => (name === "rota.pdf" ? { count: 3 } : name === "locked.pdf" ? "encrypted" : { nearest: ["rota.pdf"] }));
  expect([read(one, two).changed, read("# Order", two, `${one} \u00b7 turn left`).list.map((l) => [l.own, l.turn])]).toEqual([false, [[2, 0], [1, 270]]]);
  expect(read(one, 'pages 3, 1-2 of "rota.pdf" turn over', "new page \u00b7 A4", two).list.map((l) => [l.line, l.own, l.file, l.page, l.turn])).toEqual([[1, 1, null, 1, 0], [2, null, "rota.pdf", 3, 180], [2, null, "rota.pdf", 1, 180], [2, null, "rota.pdf", 2, 180], [3, null, null, 0, 0], [4, 2, null, 2, 0]]);
  const told = (...lines: string[]): unknown[] => read(...lines).problems.map((p) => [p.line, p.whole]);
  // One of these, and no page goes anywhere; the pages of another file that cannot be had stay out alone.
  for (const line of ["{zz} page 9", one, `${two} \u00b7 turn left \u00b7 turn right`, `${two} \u00b7 stamp it`, "new page \u00b7 A99", "and the rota here"]) expect([line, told(one, line)]).toEqual([line, [[2, true]]]);
  for (const line of ['all of "gone.pdf"', 'all of "locked.pdf"', 'page 9 of "rota.pdf"', 'all of "rota.pdf" \u00b7 3 slides a page']) expect([line, told(one, line)]).toEqual([line, [[2, false]]]);
  expect(told("# nothing")).toEqual([[null, true]]);
});
