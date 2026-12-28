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

test.each(CASES)("%s", async (_says, base, one, other, reads) => {
  // Whichever of the two is there already.
  for (const [theirs, now] of [[one, other], [other, one]] as const) {
    const r = await joined(file(...base), file(...theirs), file(...now));
    expect([await words(r.file), r.clashes]).toEqual([reads, []]);
    const back = await joined(r.file, file(...now), r.file);
    const left = await compare(file(...now), back.file);
    expect(left.ok && left.changes).toEqual([]);
    expect((await joined(file(...base), file(...theirs), r.file)).changes).toEqual([]);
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
