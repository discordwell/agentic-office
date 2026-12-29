// A join loses no comment: one goes with its line whole and is named, and what somebody said after the line was taken out
// keeps it. Every comment of the file given back stands on words, with a beginning, an end and a mark.
import { expect, test } from "vitest";
import { join, type Edit, type JoinOptions, type Versions, type WordJoined } from "./index.ts";
import { changed, decided, linesOf, NOW, texts } from "./testing/calls.ts";
import { commented, control, edited, para, partOf, run, table, word } from "./testing/word.ts";

async function joined(v: Versions, more: Partial<JoinOptions> = {}): Promise<WordJoined> {
  const r = await join(v, { author: "Ann Teal", now: NOW, tracked: false, ...more });
  if (!r.ok || r.format !== "word") throw new Error(JSON.stringify(r));
  return r;
}
const part = (file: Uint8Array, name: string): string => {
  try {
    return partOf(file, name);
  } catch {
    return "";
  }
};
/** The words of each comment and answer of the file; each stands on the text once, from its beginning to its end. */
async function remarks(file: Uint8Array): Promise<string[]> {
  const ids = (xml: string, tag: string): string[] => [...xml.matchAll(new RegExp(`<w:${tag}\\b[^>]*\\sw:id="(\\d+)"`, "gu"))].map((m) => m[1] ?? "").sort();
  const own = ids(part(file, "word/comments.xml"), "comment");
  for (const tag of ["commentReference", "commentRangeStart", "commentRangeEnd"]) expect(ids(partOf(file), tag)).toEqual(own);
  return (await linesOf(file)).flatMap((l) => l.comments.flatMap((c) => [c.text, ...c.answers.map((a) => a.text)]));
}
const [BOATS, KEYS, TAR] = ["The boats are tarred in March.", "The keys hang in the shed.", "Tar is bought in Leith."] as const;
const start = (id: number): string => `<w:commentRangeStart w:id="${id}"/>`;
const end = (id: number): string => `<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`;
const ASKED = { comments: { 1: "Which shed?" } };
const line = word(para(run(BOATS)) + para(commented(1, run(KEYS))) + para(run(TAR)), ASKED);
const row = word(para(run(BOATS)) + table([["What", "Where"], ["Keys", "Shed"], ["Tar", "Loft"]]).replace(run("Keys"), commented(1, run("Keys"))) + para(run(TAR)), ASKED);
const over = word(para(run(BOATS)) + para(start(1) + run(KEYS)) + para(run(TAR) + end(1)) + para(run("That is all.")), ASKED);
const last = word(para(run(BOATS)) + para(run(TAR)) + para(commented(1, run(KEYS))), ASKED);

const lineOf = async (file: Uint8Array, words: string): Promise<string> => (await linesOf(file)).find((l) => l.text.includes(words) && !l.text.includes("⟦table"))?.line ?? "";
const taken = async (file: Uint8Array, words: string): Promise<Uint8Array> => (await changed(file, [{ remove: await lineOf(file, words) }], { tracked: false })).file;
/** The line taken out by a program that leaves the comment in its part. */
const cut = (file: Uint8Array): Uint8Array => edited(file, "word/document.xml", (xml) => xml.replace(/<w:p>(?:(?!<\/w:p>).)*The keys.*?<\/w:p>/su, ""));
const said = async (file: Uint8Array, ...edits: readonly Edit[]): Promise<Uint8Array> => (await changed(file, edits, { tracked: false, author: "Tove Berg" })).file;

test("a comment goes with the line that somebody took out, and a note names it", async () => {
  for (const [base, words, theirs] of [[line, "keys", await taken(line, "keys")], [line, "keys", cut(line)], [row, "Keys", await taken(row, "Keys")]] as const) {
    const r = await joined({ base, theirs, now: base });
    expect(await remarks(r.file)).toEqual([]);
    expect(r.notes).toMatchObject([{ code: "comment_taken", said: expect.stringContaining('"Which shed?"') }]);
    expect(r.changes.map((c) => c.kind)).toEqual(["removed", "uncommented"]);
    // Who took it out in `now` hears nothing of it.
    const mine = await joined({ base, theirs: base, now: theirs });
    expect([mine.changes, mine.notes, mine.clashes]).toEqual([[], [], []]);
    expect((await texts(r.file)).join()).not.toContain(words);
  }
});

test("a comment over two lines stands on the one that is left, and goes with the last of its words", async () => {
  for (const [words, left] of [["keys", TAR], ["Tar", KEYS]] as const)
    for (const theirs of [await taken(over, words), ...(words === "keys" ? [cut(over)] : [])]) {
      const answered = await said(over, { answer: "cmt:1", text: "The old one." });
      const r = await joined({ base: over, theirs, now: over });
      expect(await remarks(r.file)).toEqual(["Which shed?"]);
      expect((await linesOf(r.file)).find((l) => l.comments.length > 0)?.text).toBe(left);
      expect(await remarks((await joined({ base: over, theirs: answered, now: await taken(over, words) })).file)).toEqual(["Which shed?", "The old one."]);
    }
  const none = await joined({ base: over, theirs: await taken(over, "keys"), now: await taken(over, "Tar") });
  expect(await remarks(none.file)).toEqual([]);
  expect(none.notes.map((n) => n.code)).toContain("comment_taken");
});

test("an answer stays where theirs changed words of another row that the comment covers", async () => {
  const rows = word(table([["What", "Where"], ["Keys", "Shed"], ["Tar", "Loft"]]).replace(run("Keys"), start(1) + run("Keys")).replace(run("Loft"), run("Loft") + end(1)) + para(run(BOATS)), ASKED);
  const r = await joined({ base: rows, theirs: await said(rows, { find: "Tar", text: "Rope" }), now: await said(rows, { answer: "cmt:1", text: "The old one." }) });
  expect(await remarks(r.file)).toEqual(["Which shed?", "The old one."]);
});

const six = (second: string): Uint8Array => word([run("One is first."), commented(1, run(second)), run("Three is here."), run("Four is there."), run("Five is last.")].map((x) => para(x)).join(""), ASKED);
const moved = async (file: Uint8Array, words: string): Promise<Uint8Array> => (await changed(file, [{ move: await lineOf(file, words), after: await lineOf(file, "Five") }], { tracked: false })).file;

test("a commented line that somebody moved keeps its comment on its words, whichever way a tracked join is decided", async () => {
  const base = six(KEYS);
  const r = await joined({ base, theirs: await moved(base, "keys"), now: base }, { tracked: true });
  for (const how of ["accept", "reject"] as const) {
    const file = await decided(r.file, how);
    expect(await remarks(file)).toEqual(["Which shed?"]);
    expect((await linesOf(file)).flatMap((l) => l.comments.map((c) => [l.text, c.on]))).toEqual([[KEYS, KEYS]]);
  }
  expect(await texts(await decided(r.file, "reject"))).toEqual(await texts(base));
  // A short line is told by nothing but its words: what was said on it goes along, or stays with it.
  const short = six("Payment");
  const [away, answered] = [await moved(short, "Payment"), await said(short, { answer: "cmt:1", text: "The old one." })];
  for (const v of [{ theirs: answered, now: away }, { theirs: away, now: answered }]) {
    const { file } = await joined({ base: short, ...v });
    expect(await remarks(file)).toEqual(["Which shed?", "The old one."]);
    expect((await linesOf(file)).flatMap((l) => l.comments.map((c) => c.on))).toEqual(["Payment"]);
  }
});

test("of two comments that read alike each keeps its own words, answer and author's changes", async () => {
  const two = word(para(commented(1, run("The keys ")) + commented(2, run("hang in the shed."))) + para(run(TAR)), { comments: { 1: "Please check", 2: "Please check" } });
  const on = async (file: Uint8Array): Promise<unknown[]> => (await linesOf(file)).flatMap((l) => l.comments.map((c) => [c.on.trim(), c.text, c.answers.map((a) => a.text)]));
  const [off, answered] = [await said(two, { uncomment: "cmt:1" }), await said(two, { answer: "cmt:1", text: "Done." })];
  for (const v of [{ theirs: off, now: answered }, { theirs: answered, now: off }]) {
    const r = await joined({ base: two, ...v });
    expect((await on(r.file)).sort()).toEqual([["The keys", "Please check", ["Done."]], ["hang in the shed.", "Please check", []]]);
    expect(r.clashes).toHaveLength(1);
  }
  const reworded = await joined({ base: two, theirs: await said(two, { reword: "cmt:1", text: "Which keys?" }), now: await said(two, { find: "keys hang", text: "locks lie" }) });
  expect(await on(reworded.file)).toEqual([["The locks", "Which keys?", []], ["lie in the shed.", "Please check", []]]);
});

test("a tracked join that takes lines of a comment out, or brings them back, leaves the comment right whichever way it is decided", async () => {
  const lines = ["One.", "Two.", "Three."];
  const three = word(para(run(BOATS)) + para(start(1) + run("One.")) + para(run("Two.")) + para(run("Three.") + end(1)) + para(run(TAR)), ASKED);
  const on = async (file: Uint8Array): Promise<string[]> => (await linesOf(file)).flatMap((l) => l.comments.map((c) => c.on));
  for (const out of [[0], [1], [2], [0, 1], [1, 2], [0, 2]]) {
    const fewer = (await changed(three, await Promise.all(out.map(async (k) => ({ remove: await lineOf(three, lines[k] ?? "") }))), { tracked: false })).file;
    const left = lines.filter((_, k) => !out.includes(k)).join("\n");
    for (const [base, theirs, was, now] of [[three, fewer, lines.join("\n"), left], [fewer, three, left, lines.join("\n")]] as const) {
      const { file } = await joined({ base, theirs, now: base }, { tracked: true });
      expect(await on(await decided(file, "accept"))).toEqual([now]);
      expect(await on(await decided(file, "reject"))).toEqual([was]);
    }
  }
});

test("a tracked join can be rejected and accepted wherever a comment stands: on words that others replace, a moved line, a control, rows", async () => {
  const marked = `<w:bookmarkStart w:id="7" w:name="keys"/>${commented(1, run(KEYS))}<w:bookmarkEnd w:id="7"/>`;
  const hang = word(para(run("The keys ") + commented(1, run("hang")) + run(" in the shed.")) + para(run(TAR)), ASKED);
  const heavy = word([run(BOATS), marked, run(TAR), run("That is all there is to say of the boats, the keys and the tar.")].map((x) => para(x)).join(""), ASKED);
  const framed = word(para(run(BOATS)) + control(5, para(commented(1, run(KEYS))) + para(run("More.")), { title: "Keys", kind: "<w:richText/>" }) + para(run(TAR)), ASKED);
  const rows = word(table([["What", "Where"], ["Keys", "Shed"], ["Tar", "Loft"]]).replace(run("What"), start(1) + run("What")).replace(run("Loft"), run("Loft") + end(1)) + para(run(BOATS)), ASKED);
  const without = word(para(run(BOATS)) + para(run(TAR)));
  const seen = async (file: Uint8Array): Promise<unknown> => [await remarks(file), (await linesOf(file)).map((l) => [l.text, l.comments.map((c) => c.on)])];
  for (const [base, theirs] of [
    [hang, await said(hang, { find: "hang", text: "lie" })],
    [heavy, (await changed(heavy, [{ move: await lineOf(heavy, "keys hang"), after: await lineOf(heavy, "Tar is") }], { tracked: false })).file],
    [framed, without],
    [rows, await taken(rows, "Tar")],
    [await taken(rows, "Tar"), rows],
  ] as const) {
    const { file } = await joined({ base, theirs, now: base }, { tracked: true });
    expect(partOf(file).match(/<w:bookmarkStart\b[^>]*w:name="keys"/gu)?.length ?? 1).toBe(1);
    expect(await seen(await decided(file, "accept"))).toEqual(await seen(theirs));
    expect(await seen(await decided(file, "reject"))).toEqual(await seen(base));
  }
  // A row that is struck and accepted leaves the comment on the rows above, in a change by itself too.
  const struck = await changed(rows, [{ remove: await lineOf(rows, "Tar") }], { tracked: true });
  expect(await remarks(await decided(struck.file, "accept"))).toEqual(["Which shed?"]);
});
