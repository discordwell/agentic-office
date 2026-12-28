// Enter and Backspace in a line while somebody else writes: `join` puts each half where it belongs, by the names of the
// paragraphs and without them, in tracked files too, and taking it back gives the file as it was.
import { describe, expect, it } from "vitest";
import { compare, join, type JoinOptions, type Versions, type WordJoined } from "./index.ts";
import { NOW, texts } from "./testing/calls.ts";
import { para, partOf, run, word } from "./testing/word.ts";

const [SWEPT, KEPT, SHUT] = ["The loft is swept weekly. The needles are kept dry by the door.", "The tar is kept outside.", "The gate is shut at dusk."] as const;
const [HEAD, TAIL] = ["The loft is swept weekly. ", "The needles are kept dry by the door."] as const;
type Line = readonly [id: number, text: string];
/** `named`: with the names that Word gives paragraphs. */
const file = (named: boolean, lines: readonly Line[]): Uint8Array => word(lines.map(([id, text]) => para(run(text), named ? { id: `1B00000${id}` } : {})).join(""));

async function joined(v: Versions, more: Partial<JoinOptions> = {}): Promise<WordJoined> {
  const r = await join(v, { author: "Ann Teal", now: NOW, tracked: false, ...more });
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  if (r.format !== "word") throw new Error(`joined as a ${r.format}`);
  return r;
}

interface Case {
  readonly says: string;
  readonly base: readonly Line[];
  readonly theirs: readonly Line[];
  readonly now: readonly Line[];
  readonly reads: readonly string[];
}
const BASE: readonly Line[] = [[1, SWEPT], [2, KEPT], [3, SHUT]];
const CASES: readonly Case[] = [
  { says: "a line typed in front of the first, and Backspace that makes the next two one", base: [[1, HEAD], [2, TAIL], [3, SHUT]], theirs: [[7, KEPT], [1, HEAD + TAIL], [3, SHUT]], now: [[1, HEAD], [2, TAIL], [3, "The gate is shut at nine."]], reads: [KEPT, HEAD + TAIL, "The gate is shut at nine."] },
  { says: "Enter, and another line changed", base: BASE, theirs: [[1, HEAD], [7, TAIL], [2, KEPT], [3, SHUT]], now: [[1, SWEPT], [2, KEPT], [3, "The gate is shut at nine."]], reads: [HEAD, TAIL, KEPT, "The gate is shut at nine."] },
  { says: "Enter, where the second half keeps the name", base: BASE, theirs: [[7, HEAD], [1, TAIL], [2, KEPT], [3, SHUT]], now: [[1, SWEPT], [2, KEPT], [3, "The gate is shut at nine."]], reads: [HEAD, TAIL, KEPT, "The gate is shut at nine."] },
  { says: "Enter, and a word of the first half changed", base: BASE, theirs: [[1, HEAD], [7, TAIL], [2, KEPT], [3, SHUT]], now: [[1, SWEPT.replace("loft", "barn")], [2, KEPT], [3, SHUT]], reads: ["The barn is swept weekly. ", TAIL, KEPT, SHUT] },
  { says: "Enter, and a word of the second half changed", base: BASE, theirs: [[1, HEAD], [7, TAIL], [2, KEPT], [3, SHUT]], now: [[1, SWEPT.replace("door", "stove")], [2, KEPT], [3, SHUT]], reads: [HEAD, "The needles are kept dry by the stove.", KEPT, SHUT] },
  { says: "Enter in the first of two lines that read alike", base: [[1, SWEPT], [2, SWEPT], [3, SHUT]], theirs: [[1, HEAD], [7, TAIL], [2, SWEPT], [3, SHUT]], now: [[1, SWEPT], [2, SWEPT], [3, SHUT]], reads: [HEAD, TAIL, SWEPT, SHUT] },
  { says: "Enter in the second of two lines that read alike", base: [[1, SWEPT], [2, SWEPT], [3, SHUT]], theirs: [[1, SWEPT], [2, HEAD], [7, TAIL], [3, SHUT]], now: [[1, SWEPT], [2, SWEPT], [3, SHUT]], reads: [SWEPT, HEAD, TAIL, SHUT] },
  { says: "Backspace, and another line changed", base: BASE, theirs: [[1, `${SWEPT} ${KEPT}`], [3, SHUT]], now: [[1, SWEPT], [2, KEPT], [3, "The gate is shut at nine."]], reads: [`${SWEPT} ${KEPT}`, "The gate is shut at nine."] },
  { says: "Backspace, and a word of the first line changed", base: BASE, theirs: [[1, `${SWEPT} ${KEPT}`], [3, SHUT]], now: [[1, SWEPT.replace("loft", "barn")], [2, KEPT], [3, SHUT]], reads: [`${SWEPT.replace("loft", "barn")} ${KEPT}`, SHUT] },
];

describe.each([true, false])("a line cut in two or two made one, with names of paragraphs: %s", (named) => {
  it.each(CASES)("$says", async ({ base, theirs, now, reads }) => {
    const v = { base: file(named, base), theirs: file(named, theirs), now: file(named, now) };
    const r = await joined(v);
    expect(await texts(r.file)).toEqual(reads);
    expect(r.clashes).toEqual([]);
    const told = await compare(v.now, r.file);
    expect(told.ok && told.changes.map((c) => c.id)).toEqual(r.changes.map((c) => c.id));
    expect(told.ok && told.changes.filter((c) => c.kind === "moved")).toEqual([]);
    const back = await joined({ base: r.file, theirs: v.now, now: r.file });
    const left = await compare(v.now, back.file);
    expect(left.ok && left.changes).toEqual([]);
  });
});

it("a line that still stands is not cut, though both its halves are written once more", async () => {
  const now = file(true, [[1, SWEPT], [7, HEAD], [8, TAIL], [2, KEPT], [3, SHUT]]);
  const told = await compare(file(true, BASE), now);
  expect(told.ok && told.changes.map((c) => [c.kind, c.now])).toEqual([["added", HEAD], ["added", TAIL]]);
  const bare = await compare(file(false, BASE), file(false, [[1, HEAD], [2, TAIL], [3, SWEPT], [4, KEPT], [5, SHUT]]));
  expect(bare.ok && bare.changes.map((c) => [c.kind, c.now])).toEqual([["added", HEAD], ["added", TAIL]]);
});

it("gives each part of a line an id of its own, though the program that parted it left the old one on all", async () => {
  const parted = file(true, [[1, "The loft is"], [1, " swept weekly."], [1, " The needles are kept"], [1, " dry by the door."], [2, KEPT], [3, SHUT]]);
  const r = await joined({ base: file(true, BASE), theirs: parted, now: file(true, BASE) });
  const ids = [...partOf(r.file).matchAll(/w14:paraId="(\w+)"/gu)].map((m) => m[1]);
  expect([ids.length, new Set(ids).size, ids[0]]).toEqual([6, 6, "1B000001"]);
});

it("words typed at the end of a line, or before the next, stand in the line that the other side made of the two", async () => {
  const [above, below] = ["The section ends.", "The last line."] as const;
  const letter = (...some: readonly string[]): Uint8Array => word([...some, "Bring the keys."].map((l) => para(run(l))).join(""));
  const base = letter(above, below);
  const one = letter(`${above}${below}`);
  for (const [typed, reads] of [
    [letter(`${above} More.`, below), "The section ends. More.The last line."],
    [letter(above, `Now ${below}`), "The section ends.Now The last line."],
  ] as const)
    for (const [theirs, now] of [[typed, one], [one, typed]] as const) {
      const r = await join({ base, theirs, now }, { author: "Ann Teal", now: NOW, tracked: false });
      expect(r.ok && [await texts(r.file), r.clashes]).toEqual([[reads, "Bring the keys."], []]);
    }
  // A figure goes on the one that somebody typed before it: that is a clash.
  const [fee, more, sum] = [letter("The fee is 12.", "50 is due."), letter("The fee is 13.", "50 is due."), letter("The fee is 12.50 is due.")];
  const r = await join({ base: fee, theirs: more, now: sum }, { author: "Ann Teal", now: NOW, tracked: false });
  expect(r.ok && [(await texts(r.file))[0], r.clashes.length]).toEqual(["The fee is 12.50 is due.", 1]);
});

describe("one side makes two lines one while the other parts the first or the second of them", () => {
  const [above, below] = [["The section ", "ends here."], ["The last ", "line is short."]] as const;
  const [first, second] = [above.join(""), below.join("")];
  const letter = (...some: readonly Line[]): Uint8Array => file(true, [[1, SWEPT], ...some, [9, SHUT]]);
  const base = letter([2, first], [3, second]);
  const parted: readonly (readonly [how: string, file: Uint8Array, reads: readonly string[]])[] = [
    ["the first", letter([2, above[0]], [4, above[1]], [3, second]), [above[0], above[1] + second]],
    ["the second", letter([2, first], [3, below[0]], [4, below[1]]), [first + below[0], below[1]]],
    ["the second, whose first half has the new name", letter([2, first], [4, below[0]], [3, below[1]]), [first + below[0], below[1]]],
  ];
  // The one line can have the name of either.
  it.each(parted.flatMap(([how, cut, reads]) => [2, 3].map((id) => [how, id, cut, reads] as const)))("%s, the one line called %i: the parts stay beside each other, in their order", async (_, id, cut, reads) => {
    const one = letter([id, first + second]);
    for (const [theirs, now] of [[one, cut], [cut, one]] as const) {
      const r = await joined({ base, theirs, now });
      expect([(await texts(r.file)).slice(1, -1), r.clashes]).toEqual([reads, []]);
    }
  });
});
