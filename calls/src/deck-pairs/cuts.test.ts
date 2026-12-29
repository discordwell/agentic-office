// Enter and Backspace on a slide while somebody else writes in the same lines: each half stands with the words that the
// other hand gave it and in the look it had, and taking it back gives the deck as it was.
import { expect, test } from "vitest";
import { compare, join, read, type JoinOptions } from "../index.ts";
import { bullets, deck, partOf, title } from "../testing/decks.ts";
import type { DeckJoined } from "../deck/types.ts";

const [SWEPT, KEPT, SHUT] = ["The loft is swept weekly and the needles are kept dry by the door", "The tar is kept outside", "The gate is shut at dusk"] as const;
const [HEAD, TAIL] = ["The loft is swept weekly", "and the needles are kept dry by the door"] as const;
const file = (...lines: readonly string[]): Uint8Array => deck([{ id: 256, shapes: title("Boat club") + bullets(...lines) }]);
async function joined(base: Uint8Array, theirs: Uint8Array, now: Uint8Array, more: Partial<JoinOptions> = {}): Promise<DeckJoined> {
  const r = await join({ base, theirs, now }, { author: "Ann Teal", ...more });
  if (!r.ok || r.format !== "deck") throw new Error(JSON.stringify(r));
  return r;
}
async function words(of: Uint8Array): Promise<readonly (string | null)[]> {
  const r = await read(of);
  if (!r.ok || r.format !== "deck") throw new Error(JSON.stringify(r));
  return r.lines.flatMap((l) => (l.kind === "paragraph" ? [l.words] : []));
}

const BASE = [SWEPT, KEPT, SHUT];
const CASES: readonly (readonly [says: string, base: readonly string[], one: readonly string[], other: readonly string[], reads: readonly string[]])[] = [
  ["Enter, and a word of the first half", BASE, [HEAD, TAIL, KEPT, SHUT], [SWEPT.replace("loft", "barn"), KEPT, SHUT], [HEAD.replace("loft", "barn"), TAIL, KEPT, SHUT]],
  ["Enter, and a word of the second half", BASE, [HEAD, TAIL, KEPT, SHUT], [SWEPT.replace("door", "stove"), KEPT, SHUT], [HEAD, TAIL.replace("door", "stove"), KEPT, SHUT]],
  ["Enter with new words after it, and a word of the first half", BASE, [HEAD, `Each day ${TAIL}`, KEPT, SHUT], [SWEPT.replace("loft", "barn"), KEPT, SHUT], [HEAD.replace("loft", "barn"), `Each day ${TAIL}`, KEPT, SHUT]],
  ["Enter in the second of two lines alike, and a word of the first", [SWEPT, SWEPT, SHUT], [SWEPT, HEAD, TAIL, SHUT], [SWEPT.replace("door", "stove"), SWEPT, SHUT], [SWEPT.replace("door", "stove"), HEAD, TAIL, SHUT]],
  ["Enter by each at a place of its own", BASE, [HEAD, TAIL, KEPT, SHUT], ["The loft is swept weekly and the needles are kept", "dry by the door", KEPT, SHUT], [HEAD, "and the needles are kept", "dry by the door", KEPT, SHUT]],
  ["Backspace, and a word of the first line", BASE, [`${SWEPT} ${KEPT}`, SHUT], [SWEPT.replace("loft", "barn"), KEPT, SHUT], [`${SWEPT.replace("loft", "barn")} ${KEPT}`, SHUT]],
  ["Backspace, and a word of the second line", BASE, [`${SWEPT} ${KEPT}`, SHUT], [SWEPT, KEPT.replace("outside", "indoors"), SHUT], [`${SWEPT} ${KEPT.replace("outside", "indoors")}`, SHUT]],
];

test("a line cut in two, or made one with the next, takes the word that the other hand wrote in either half, and is taken back whole", async () => {
  for (const [says, base, one, other, reads] of CASES) {
    // Whichever of the two is there already.
    for (const [theirs, now] of [[one, other], [other, one]] as const) {
      const r = await joined(file(...base), file(...theirs), file(...now));
      expect([says, await words(r.file), r.clashes]).toEqual([says, reads, []]);
      const back = await joined(r.file, file(...now), r.file);
      const left = await compare(file(...now), back.file);
      expect([says, left.ok && left.changes]).toEqual([says, []]);
      expect((await joined(file(...base), file(...theirs), r.file)).changes).toEqual([]);
    }
  }
});

test("a line that one hand cut in two and the other made bold in part is bold there in its half, and each half has its line's bullet", async () => {
  const BOLD = '<a:r><a:rPr lang="en-US"/><a:t>The loft is swept weekly and the </a:t></a:r><a:r><a:rPr lang="en-US" b="1"/><a:t>needles</a:t></a:r><a:r><a:rPr lang="en-US"/><a:t> are kept dry by the door</a:t></a:r>';
  const shapes = bullets(SWEPT, KEPT);
  const own = /<a:r>(?:(?!<\/a:r>).)*<\/a:r>/su.exec(shapes)?.[0] ?? "";
  const bold = deck([{ id: 256, shapes: title("Boat club") + shapes.replace(own, BOLD) }]);
  for (const [theirs, now] of [[file(HEAD, TAIL, KEPT), bold], [bold, file(HEAD, TAIL, KEPT)]] as const) {
    const r = await joined(file(SWEPT, KEPT), theirs, now);
    const slide = partOf(r.file, "/ppt/slides/slide1.xml");
    const paragraphs = [...slide.matchAll(/<a:p>.*?<\/a:p>/gsu)].map(([p]) => [...p.matchAll(/<a:r>(?:(?!<\/a:r>).)*<\/a:r>/gsu)].map(([x]) => `${/ b="1"/u.test(x) ? "*" : ""}${/<a:t>([^<]*)/u.exec(x)?.[1] ?? ""}`));
    expect(paragraphs.slice(1)).toEqual([[HEAD], ["and the ", "*needles", " are kept dry by the door"], [KEPT]]);
  }
});

test("a line that still stands is not cut, though both its halves are written once more", async () => {
  const r = await compare(file(...BASE), file(HEAD, TAIL, SWEPT, KEPT, SHUT));
  expect(r.ok && r.changes.map((c) => [c.kind, c.now])).toEqual([["added", `• ${HEAD}`], ["added", `• ${TAIL}`]]);
});

test("a line that reads as two short ones that stood there before is not taken for them", async () => {
  const r = await compare(file(".", ".", "..", "."), file(".", ".", "Tides ..", "."));
  expect(r.ok && r.changes.map((c) => [c.kind, c.was, c.now])).toEqual([["text", "• ..", "• Tides .."]]);
});

test("the two changes of one Enter are taken back together, and one of them alone does nothing and names the other", async () => {
  const [before, after] = [file(...BASE), file(HEAD, TAIL, KEPT, SHUT)];
  const seen = await compare(before, after);
  const [one = "", other = ""] = seen.ok ? seen.changes.map((c) => c.id) : [];
  const alone = await joined(after, before, after, { only: [one] });
  expect([await words(alone.file), alone.notes.map((n) => [n.code, n.said.includes(other)])]).toEqual([[HEAD, TAIL, KEPT, SHUT], [["not_alone", true]]]);
  expect(await words((await joined(after, before, after, { only: [one, other] })).file)).toEqual(BASE);
});

const HARD: readonly (readonly [says: string, theirs: readonly string[], now: readonly string[], prefer: "now" | "theirs", reads: readonly string[], clashes: number])[] = [
  ["a line made one with the next, which the other took out", [`${SWEPT} ${KEPT}`, SHUT], [SWEPT, SHUT], "now", [SWEPT, SHUT], 0],
  ["a line cut, and taken out whole by the other", [KEPT, SHUT], [HEAD, TAIL, KEPT, SHUT], "theirs", [KEPT, SHUT], 1],
  ["a line cut with new words, and taken out by the other", [KEPT, SHUT], [HEAD, `Each day ${TAIL}`, KEPT, SHUT], "theirs", [HEAD, `Each day ${TAIL}`, KEPT, SHUT], 1],
  ["a line cut, and moved by the other", [KEPT, SHUT, SWEPT], [HEAD, TAIL, KEPT, SHUT], "now", [KEPT, SHUT, HEAD, TAIL], 0],
  ["Enter pressed twice, and a word by the other", [HEAD, "", TAIL, KEPT, SHUT], [SWEPT.replace("loft", "barn"), KEPT, SHUT], "now", [HEAD.replace("loft", "barn"), "", TAIL, KEPT, SHUT], 0],
  ["Enter within a word, and a word by the other", [SWEPT.replace("loft", "barn"), KEPT, SHUT], ["The loft is swept weekly and the nee", "dles are kept dry by the door", KEPT, SHUT], "now", ["The barn is swept weekly and the nee", "dles are kept dry by the door", KEPT, SHUT], 0],
  ["a line cut and moved, and a word of it by the other", [KEPT, SHUT, HEAD, TAIL], [SWEPT.replace("door", "stove"), KEPT, SHUT], "now", [KEPT, SHUT, HEAD, TAIL.replace("door", "stove")], 0],
  ["a word typed after Enter, and a word near it by the other", [SWEPT.replace("needles", "sails"), KEPT, SHUT], [HEAD, `Now ${TAIL}`, KEPT, SHUT], "theirs", [HEAD, `Now ${TAIL.replace("needles", "sails")}`, KEPT, SHUT], 0],
];
test("a line that one hand cut and the other took out, moved or cut elsewhere stands by the side asked for, with a clash only where one must give way", async () => {
  for (const [says, theirs, now, prefer, reads, clashes] of HARD) {
    const r = await joined(file(...BASE), file(...theirs), file(...now), { prefer });
    expect([says, await words(r.file), r.clashes.length]).toEqual([says, reads, clashes]);
    if (clashes === 1) expect(r.clashes[0]?.now?.split("\n")).toHaveLength(2);
    expect((await joined(file(...BASE), file(...theirs), r.file, { prefer })).changes).toEqual([]);
    expect((await joined(r.file, file(...now), r.file)).differs).toEqual([]);
  }
});

test("of lines that read alike each keeps its own cut, and one that went does not take the other along at a second join", async () => {
  const [head, tail] = ["Next", "steps"];
  const both = await joined(file("Next steps", KEPT, "Next steps"), file(head, tail, KEPT, "Next steps"), file("Next steps", KEPT, head, tail));
  expect(await words(both.file)).toEqual([head, tail, KEPT, head, tail]);
  const [base, theirs] = [file(SHUT, KEPT, KEPT), file(SHUT, KEPT)];
  const once = await joined(base, theirs, file(SHUT, "Ask Sam", KEPT, KEPT));
  const twice = await joined(base, theirs, once.file);
  expect([await words(once.file), await words(twice.file)]).toEqual([[SHUT, "Ask Sam", KEPT], [SHUT, "Ask Sam", KEPT]]);
});

test("a line cut in three with a word changed by the other, or cut after a full stop, is known again at a second join", async () => {
  for (const [base, theirs, now, reads] of [
    [SWEPT, SWEPT.replace("needles", "sails"), [HEAD, "and the needles are", "kept dry by the door"], [HEAD, "and the sails are", "kept dry by the door"]],
    ["Fees rise. Costs fall.", "Fees rise. Costs fall soon.", ["Fees rise.", "Costs fall."], ["Fees rise.", "Costs fall soon."]],
    [SWEPT, `${SWEPT}, says Sam`, [HEAD, `Also ${TAIL.slice(4)}`], [HEAD, `Also ${TAIL.slice(4)}, says Sam`]],
  ] as const) {
    const once = await joined(file(base, KEPT), file(theirs, KEPT), file(...now, KEPT));
    const twice = await joined(file(base, KEPT), file(theirs, KEPT), once.file);
    expect([await words(once.file), twice.changes]).toEqual([[...reads, KEPT], []]);
  }
});

test("a new line of one hand stands under both halves of the line that the other cut", async () => {
  const [cut, more] = [file(HEAD, TAIL, KEPT), file(SWEPT, "Ask Sam about the keys", KEPT)];
  for (const [theirs, now] of [[cut, more], [more, cut]] as const) {
    const both = await joined(file(SWEPT, KEPT), theirs, now);
    expect([await words(both.file), both.clashes]).toEqual([[HEAD, TAIL, "Ask Sam about the keys", KEPT], []]);
  }
});

test("a line made one with the next, and an empty line put in, are known again at a second join", async () => {
  for (const [base, theirs, now, reads] of [
    [["Owner: Ann", KEPT, SHUT], ["Owner: Sam", KEPT, SHUT], [`Owner: Ann ${KEPT}`, SHUT], [`Owner: Sam ${KEPT}`, SHUT]],
    [[SHUT, KEPT, SWEPT], [SHUT, "", KEPT, SWEPT], [SHUT, SWEPT], [SHUT, "", SWEPT]],
  ] as const) {
    const once = await joined(file(...base), file(...theirs), file(...now));
    expect([await words(once.file), (await joined(file(...base), file(...theirs), once.file)).changes]).toEqual([reads, []]);
  }
});

test("two lines of which one begins like the other are not taken for one that was cut", async () => {
  const [short, long] = ["The deposit comes back at the end of the term", "The deposit comes back at the end of the term and the landlord mends the roof and the pipes in May"];
  const r = await compare(file(KEPT, short, long), file(KEPT, short.replace("at", "by"), long.replace("mends", "cleans")));
  expect(r.ok && r.changes.map((c) => c.kind)).toEqual(["text", "text"]);
});
