// What a colleague did with Track Changes on, joined by somebody else: it waits under the colleague's name, once.
import { expect, test } from "vitest";
import { join, type Edit, type JoinOptions, type WordJoined } from "./index.ts";
import { changed, decided, linesOf, named, NOW, texts } from "./testing/calls.ts";
import { para, partOf, run, table, word } from "./testing/word.ts";

const base = word(
  para(run("The offer for the garden.")) +
    para(run("Half is due before we begin.")) +
    para(run("The bill is due on Friday, the rest in May.")) +
    table([["Left", "Pounds"], ["A1", "300"], ["A2", "150"], ["B7", "90"]]) +
    para(run("Yours, Dana")),
);
const LORNA = { author: "Lorna Reed", now: new Date("2027-02-01T09:00:00Z"), tracked: true };
async function joined(theirs: Uint8Array, tracked: boolean): Promise<WordJoined> {
  const r = await join({ base, theirs, now: base }, { author: "Dana Finch", date: NOW, tracked });
  if (!r.ok || r.format !== "word") throw new Error(JSON.stringify(r));
  return r;
}
const authorsIn = (file: Uint8Array): string[] => [...new Set([...partOf(file).matchAll(/<w:\w+ [^>]*w:author="([^"]*)"/gu)].map((m) => m[1] ?? ""))];

test.each([
  ["a row taken out", async (): Promise<Edit[]> => [{ remove: await named(base, "| A2") }]],
  ["a row moved", async (): Promise<Edit[]> => [{ move: await named(base, "| B7"), after: await named(base, "| Left") }]],
  ["a line moved", async (): Promise<Edit[]> => [{ move: await named(base, "Half is"), after: await named(base, "Yours") }]],
  ["a column taken out", async (): Promise<Edit[]> => [{ removeColumn: await named(base, "| A2"), column: 2 }]],
  ["a column put in", async (): Promise<Edit[]> => [{ columnAfter: await named(base, "| A2"), column: 2, values: ["Paid", "yes", "no", "no"] }]],
  ["a line cut in two", async (): Promise<Edit[]> => [{ line: await named(base, "The bill"), text: "The bill is due on Friday," }, { after: await named(base, "The bill"), text: "the rest in May." }]],
  ["two words of a line", async (): Promise<Edit[]> => [{ line: await named(base, "The bill"), text: "The bill is due on Monday, the rest in June." }]],
] as const)("%s waits once and under one name, reads as in theirs, and goes when it is rejected", async (_, edits) => {
  const theirs = (await changed(base, await edits(), LORNA)).file;
  for (const tracked of [true, false]) {
    const r = await joined(theirs, tracked);
    expect(authorsIn(r.file)).toEqual(["Lorna Reed"]);
    expect(r.differs).toEqual([]);
    expect([r.clashes, r.notes]).toEqual([[], []]);
    expect(await texts(await decided(r.file, "accept"))).toEqual(await texts(await decided(theirs, "accept")));
    expect(await texts(await decided(r.file, "reject"))).toEqual(await texts(base));
  }
});

test("a line on its way elsewhere keeps the marks that tie its two places together", async () => {
  const theirs = (await changed(base, [{ move: await named(base, "Half is"), after: await named(base, "Yours") }], LORNA)).file;
  const xml = partOf((await joined(theirs, true)).file);
  for (const mark of ["moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart", "moveToRangeEnd"]) expect(xml.match(new RegExp(`<w:${mark}\\b`, "gu"))).toHaveLength(1);
});

const lined = (...runs: readonly string[]): Uint8Array => word(para(runs.join("")) + para(run("Yours, Dana")));
const by = (kind: "ins" | "del", words: string): string =>
  `<w:${kind} w:id="${kind === "ins" ? 41 : 42}" w:author="Lorna Reed" w:date="2027-02-01T09:00:00Z">${kind === "del" ? run(words).replaceAll("w:t", "w:delText") : run(words)}</w:${kind}>`;
async function onto(from: Uint8Array, theirs: Uint8Array, now: Uint8Array, more: Partial<JoinOptions> = {}): Promise<WordJoined> {
  const r = await join({ base: from, theirs, now }, { author: "Lorna Reed", date: NOW, tracked: true, ...more });
  if (!r.ok || r.format !== "word") throw new Error(JSON.stringify(r));
  return r;
}
const firstLine = async (file: Uint8Array): Promise<string | undefined> => (await texts(file))[0];

test("words that wait under somebody's name are theirs to change again, copy after copy", async () => {
  const said = ["The garden is shared by all who live here.", "The garden is shared by all who live here, and by their guests.", "The garden is shared by all who live here, and by their friends.", "The garden is shared by all who live here."];
  const copies = said.map((words) => lined(run(words)));
  const [start = new Uint8Array()] = copies;
  let now = start;
  for (const [k, theirs] of copies.slice(1).entries()) {
    const r = await onto(copies[k] ?? start, theirs, now);
    expect(r.clashes).toEqual([]);
    expect(await firstLine(await decided(r.file, "accept"))).toBe(said[k + 1]);
    expect(await firstLine(await decided(r.file, "reject"))).toBe(said[0]);
    now = r.file;
  }
  expect(partOf(now)).not.toMatch(/<w:(?:ins|del)\b/u);
});

test("a phrase struck whole, with another behind it that shares words with it, comes as one change", async () => {
  const old = lined(run("Meet at the old north gate on Friday, and bring your gloves."));
  const theirs = lined(run("Meet at "), by("del", "the old north gate"), by("ins", "the old south gate"), run(" on Friday, and bring your gloves."));
  const far = lined(run("Meet at the old north gate on Friday, and bring your boots."));
  for (const tracked of [true, false]) {
    const r = await onto(old, theirs, far, { author: "Dana Finch", tracked });
    expect(r.clashes).toEqual([]);
    expect(partOf(r.file)).toMatch(/north gate<\/w:delText>/u);
    expect(await firstLine(r.file)).toBe("Meet at the old south gate on Friday, and bring your boots.");
    expect(await firstLine(await decided(r.file, "reject"))).toBe("Meet at the old north gate on Friday, and bring your boots.");
  }
  const near = await onto(old, theirs, lined(run("Meet at the wide old north gate on Friday, and bring your gloves.")));
  expect(near.clashes).toMatchObject([{ stands: "now" }]);
  expect(await firstLine(near.file)).toBe("Meet at the wide old north gate on Friday, and bring your gloves.");
  expect(partOf(near.file)).not.toContain("Lorna Reed");
});

test("of two words alike the one goes that was struck", async () => {
  const old = lined(run("Beds, paths, beds and more beds are dug, raked and watered by May."));
  const theirs = lined(run("Beds, paths, beds and more "), by("del", "beds "), run("are dug, raked and watered by May."));
  const r = await onto(old, theirs, lined(run("Sheds, paths, beds and more beds are dug, raked and watered by May.")), { author: "Dana Finch" });
  expect(await firstLine(r.file)).toBe("Sheds, paths, beds and more are dug, raked and watered by May.");
  expect(r.clashes).toEqual([]);
});

test("one empty row of several is struck where it stands, and a word cut into two runs is one word", async () => {
  const old = word(para(run("Offer")) + table([["Bed", "Plant"], ["", ""], ["", ""], ["", ""]]) + para(run("Yours, Dana")));
  const [, second] = (await linesOf(old)).filter((l) => /^\|\s+\|\s+\|$/u.test(l.text));
  const theirs = (await changed(old, [{ remove: second?.line ?? "" }], LORNA)).file;
  const rowsOf = (file: Uint8Array): boolean[] => [...partOf(file).matchAll(/<w:tr[ >].*?<\/w:tr>/gsu)].map(([row]) => /<w:trPr>.*?<w:del\b/su.test(row));
  const r = await onto(old, theirs, old, { author: "Dana Finch" });
  expect(rowsOf(r.file)).toEqual(rowsOf(theirs));
  expect(authorsIn(r.file)).toEqual(["Lorna Reed"]);
  const [whole, cut] = [lined(run("Bring your gloves.")), lined(by("del", "Bring your glo"), by("del", "ves.").replace('w:id="42"', 'w:id="43"'))];
  expect(authorsIn((await onto(whole, cut, whole, { author: "Dana Finch" })).file)).toEqual(["Lorna Reed"]);
});

const LINES = ["The offer for the garden.", "Half is due before we begin.", "The bill is due in May.", "Kind regards, Dana"] as const;
const letter = (...some: readonly string[]): Uint8Array => word(some.map((l) => (l.startsWith("<") ? l : para(run(l)))).join(""));
const who = (kind: "ins" | "del", name: string, words: string): string =>
  `<w:${kind} w:id="${name.length}${words.length}${kind === "ins" ? 1 : 2}" w:author="${name}" w:date="2027-01-05T09:00:00Z">${kind === "del" ? run(words).replaceAll("w:t", "w:delText") : run(words)}</w:${kind}>`;
const waiting = async (from: Uint8Array, edits: (at: (words: string) => Promise<string>) => Promise<Edit[]>, author: string): Promise<Uint8Array> => (await changed(from, await edits((words) => named(from, words)), { ...LORNA, author })).file;

test("a waiting change that theirs accepted or rejected is decided, and tells no new one under the joiner's name", async () => {
  const [a, b, c, e] = LINES;
  const struck = lined(run("Meet at the "), who("del", "Kim Ash", "old "), run("north gate."));
  const rejected = await onto(struck, lined(run("Meet at the old north gate.")), struck, { author: "Dana Finch" });
  expect([await firstLine(rejected.file), authorsIn(rejected.file)]).toEqual(["Meet at the old north gate.", []]);
  const phrase = lined(run("Meet at "), who("del", "Kim Ash", "the old"), who("ins", "Kim Ash", "the new"), run(" gate."));
  expect(await firstLine((await onto(phrase, lined(run("Meet at the old gate.")), phrase, { author: "Dana Finch" })).file)).toBe("Meet at the old gate.");
  const plain = letter(...LINES);
  const moved = await waiting(plain, async (at) => [{ move: await at("Half"), after: await at("The bill") }], "Kim Ash");
  for (const theirs of [letter(a, c, b, e), plain]) {
    const r = await onto(moved, theirs, moved, { author: "Dana Finch" });
    expect([await texts(r.file), authorsIn(r.file)]).toEqual([await texts(theirs), []]);
  }
  const added = await waiting(plain, async (at) => [{ after: await at("Half"), text: "Rain or shine, the work goes on." }], "Kim Ash");
  expect(await texts((await onto(added, plain, added, { author: "Kim Ash" })).file)).toEqual([...LINES]);
});

test("one strike accepted by one side and rejected by the other is a clash", async () => {
  const [old, gone, stays] = [lined(run("Meet at the "), who("del", "Kim Ash", "old "), run("gate.")), lined(run("Meet at the gate.")), lined(run("Meet at the old gate."))];
  for (const [prefer, reads] of [["theirs", "Meet at the gate."], ["now", "Meet at the old gate."]] as const) {
    const r = await onto(old, gone, stays, { prefer, tracked: false });
    expect([await firstLine(r.file), r.clashes.length]).toEqual([reads, 1]);
  }
});

test("what two people strike, or move alike, waits once and is no clash, and each keeps a move of their own", async () => {
  const plain = letter(...LINES);
  const [a, b, c, e] = LINES;
  const out = (name: string): Promise<Uint8Array> => waiting(plain, async (at) => [{ remove: await at("Half") }], name);
  const twice = await onto(plain, await out("Lorna Reed"), await out("Kim Ash"));
  expect([authorsIn(twice.file), twice.clashes]).toEqual([["Kim Ash"], []]);
  const down = (name: string, words: string): Promise<Uint8Array> => waiting(plain, async (at) => [{ move: await at(words), after: await at("The bill") }], name);
  const alike = await onto(plain, await down("Lorna Reed", "Half"), await down("Kim Ash", "Half"));
  expect(await texts(await decided(alike.file, "reject"))).toEqual([...LINES]);
  const each = await onto(plain, await down("Lorna Reed", "Half"), await waiting(plain, async (at) => [{ move: await at("The offer"), after: await at("Kind regards") }], "Kim Ash"));
  const names = [...partOf(each.file).matchAll(/<w:moveFromRangeStart [^>]*w:name="([^"]*)"/gu)].map((m) => m[1]);
  expect(new Set(names).size).toBe(2);
  expect(await texts(await decided(each.file, "accept"))).toEqual([c, b, e, a]);
  expect(await texts(await decided(each.file, "reject"))).toEqual([...LINES]);
});

test("a word put into a phrase that another struck, a phrase typed anew, and letters of a word keep whose they are", async () => {
  const old = lined(run("Meet at the old north gate with gloves."));
  const kim = lined(run("Meet at "), who("del", "Kim Ash", "the old north gate "), run("with gloves."));
  const tall = await onto(old, lined(run("Meet at the old "), who("ins", "Lorna Reed", "tall "), run("north gate with gloves.")), kim, { author: "Dana Finch" });
  expect([authorsIn(tall.file).toSorted(), tall.clashes.length]).toEqual([["Kim Ash", "Lorna Reed"], 1]);
  for (const theirs of [
    lined(run("Meet at the "), who("del", "Lorna Reed", "old north "), who("ins", "Lorna Reed", "old north "), run("gate with gloves.")),
    lined(run("Meet at the old north gate with glove"), who("del", "Lorna Reed", "s"), run(".")),
  ]) {
    const r = await onto(old, theirs, lined(run("Meet at "), who("del", "Kim Ash", "the "), run("old north gate with gloves.")), { author: "Dana Finch" });
    expect(authorsIn(r.file).toSorted()).toEqual(["Kim Ash", "Lorna Reed"]);
    expect(await firstLine(await decided(r.file, "reject"))).toBe("Meet at the old north gate with gloves.");
  }
});

test("lines that both put behind the last one leave nothing when they are refused", async () => {
  const plain = letter(...LINES);
  const behind = (name: string, text: string): Promise<Uint8Array> => waiting(plain, async (at) => [{ after: await at("Kind regards"), text }], name);
  const r = await onto(plain, await behind("Lorna Reed", "PS. Bring gloves."), await behind("Kim Ash", "The key is with Milo."));
  expect(await texts(await decided(r.file, "accept"))).toEqual([...LINES, "PS. Bring gloves.", "The key is with Milo."]);
  expect(await texts(await decided(r.file, "reject"))).toEqual([...LINES]);
});

test("a column of one stands with a row of another, and is a clash in a row that the other struck", async () => {
  const column = async (at: (words: string) => Promise<string>): Promise<Edit[]> => [{ columnAfter: await at("| A2"), column: 2, values: ["Paid", "yes", "no", "later"] }];
  const lorna = await waiting(base, column, "Lorna Reed");
  const added = await onto(base, lorna, await waiting(base, async (at) => [{ after: await at("| A2"), text: "| C3 | 75 |" }], "Kim Ash"), { author: "Dana Finch" });
  const ids = [...partOf(added.file).matchAll(/<w:(?:ins|del|cellIns|\w+Change) [^>]*w:id="([^"]*)"/gu)].map((m) => m[1]);
  expect(new Set(ids).size).toBe(ids.length);
  expect(authorsIn(added.file).toSorted()).toEqual(["Kim Ash", "Lorna Reed"]);
  const struck = await onto(base, lorna, await waiting(base, async (at) => [{ remove: await at("| A2") }], "Kim Ash"), { author: "Dana Finch" });
  expect(struck.clashes).toMatchObject([{ base: "| A2 | 150 |", theirs: "| A2 | 150 | no |", now: null }]);
});
