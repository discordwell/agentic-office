// A join loses no comment: one goes with its line whole and is named, and what somebody said after the line was taken out
// keeps it. Every comment of the file given back stands on words, with a beginning, an end and a mark.
import { expect, test } from "vitest";
import { join, type Edit, type JoinOptions, type Versions, type WordJoined } from "./index.ts";
import { changed, decided, linesOf, NOW, texts } from "./testing/calls.ts";
import { commented, control, edited, para, partOf, run, table, word } from "./testing/word.ts";

async function joined(v: Versions, more: Partial<JoinOptions> = {}): Promise<WordJoined> {
  const r = await join(v, { author: "Ann Teal", date: NOW, tracked: false, ...more });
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

test("a line stays, or comes back, with what was said on it after somebody took it out, and is a clash", async () => {
  for (const [base, words] of [[line, "keys"], [row, "Keys"], [last, "keys"]] as const) {
    const out = await taken(base, words);
    for (const [edit, all] of [
      [{ answer: "cmt:1", text: "The old one." }, ["Which shed?", "The old one."]],
      [{ comment: await lineOf(base, words), text: "Not mine." }, ["Which shed?", "Not mine."]],
    ] as const) {
      const spoken = await said(base, edit);
      const [kept, back] = [await joined({ base, theirs: out, now: spoken }), await joined({ base, theirs: spoken, now: out })];
      for (const r of [kept, back]) {
        expect(await texts(r.file)).toEqual(await texts(base));
        expect(await remarks(r.file)).toEqual(all);
        const [c] = (await linesOf(r.file)).flatMap((l) => l.comments);
        expect(r.clashes).toMatchObject([{ comments: [edit.text], stands: r === kept ? "now" : "theirs" }]);
        expect(c?.on).toContain(words === "Keys" ? "Keys" : KEYS);
      }
    }
  }
});

test("a comment taken off its line stays where it was answered since, and one that both wrote anew is a clash", async () => {
  const off = await said(line, { uncomment: "cmt:1" });
  const answered = await said(line, { answer: "cmt:1", text: "The old one." });
  for (const v of [{ theirs: off, now: answered }, { theirs: answered, now: off }]) {
    const r = await joined({ base: line, ...v });
    expect(await remarks(r.file)).toEqual(["Which shed?", "The old one."]);
    expect(r.clashes).toMatchObject([{ base: "Which shed?", [v.now === off ? "theirs" : "now"]: "Which shed?\nThe old one.", [v.now === off ? "now" : "theirs"]: null }]);
  }
  const anew = (words: string): Uint8Array => edited(line, "word/comments.xml", (xml) => xml.replace("Which shed?", words));
  for (const [prefer, stands] of [["now", "Whose shed?"], ["theirs", "What shed?"]] as const) {
    const r = await joined({ base: line, theirs: anew("What shed?"), now: anew("Whose shed?") }, { prefer });
    expect(await remarks(r.file)).toEqual([stands]);
    expect(r.clashes).toMatchObject([{ base: "Which shed?", theirs: "What shed?", now: "Whose shed?", stands: prefer }]);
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

test("a line that is taken back brings the end of the comment that reached to it, and a table comes back with a new comment", async () => {
  for (const words of ["keys", "Tar"]) {
    const after = await taken(over, words);
    expect(partOf((await joined({ base: after, theirs: over, now: after })).file)).toBe(partOf(over));
  }
  const gone = (await changed(row, [{ remove: (await linesOf(row)).find((l) => l.text.includes("⟦table"))?.line ?? "" }], { tracked: false })).file;
  const r = await joined({ base: row, theirs: await said(row, { comment: await lineOf(row, "Loft"), text: "Not mine." }), now: gone });
  expect([await texts(r.file), await remarks(r.file)]).toEqual([await texts(row), ["Which shed?", "Not mine."]]);
});

test("an answer stays where theirs changed words of another row that the comment covers", async () => {
  const rows = word(table([["What", "Where"], ["Keys", "Shed"], ["Tar", "Loft"]]).replace(run("Keys"), start(1) + run("Keys")).replace(run("Loft"), run("Loft") + end(1)) + para(run(BOATS)), ASKED);
  const r = await joined({ base: rows, theirs: await said(rows, { find: "Tar", text: "Rope" }), now: await said(rows, { answer: "cmt:1", text: "The old one." }) });
  expect(await remarks(r.file)).toEqual(["Which shed?", "The old one."]);
});

test("Enter in the words of a comment or a bookmark leaves it on all of them, and in an empty line it stays tracked", async () => {
  const [open, close] = ['<w:bookmarkStart w:id="7" w:name="keys"/>', '<w:bookmarkEnd w:id="7"/>'];
  const two = (a: string, b: string): Uint8Array => word(para(run(BOATS)) + para(a) + (b === "" ? "" : para(b)) + para(run(TAR)), ASKED);
  const whole = two(start(1) + open + run("The keys hang") + close + end(1), "");
  const theirs = two(start(1) + open + run("The keys "), run("hang") + close + end(1));
  const r = await joined({ base: whole, theirs, now: whole });
  expect(partOf(r.file)).toBe(partOf(theirs));
  // It is on the words it was on, so nobody hears that it moved.
  expect(r.changes.map((c) => c.kind).sort()).toEqual(["added", "text"]);
  const mark = '<w:rPr><w:ins w:id="5" w:author="Tove Berg" w:date="2027-03-01T09:00:00Z"/></w:rPr>';
  const [empty, entered] = [word(para(run(BOATS)) + para("") + para(run(TAR))), word(para(run(BOATS)) + para("", { props: mark }) + para("") + para(run(TAR)))];
  const put = await joined({ base: empty, theirs: entered, now: empty });
  expect(partOf(put.file).match(/<w:ins\b[^>]*w:author="Tove Berg"/gu)).toHaveLength(1);
  expect(await texts(put.file)).toEqual([BOATS, "", "", TAR]);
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

test("a comment taken off a line that is left is gone though its first line went too, and one that stays is read on its words", async () => {
  const gone = await joined({ base: over, theirs: await said(over, { remove: await lineOf(over, "keys") }, { uncomment: "cmt:1" }), now: over });
  expect(await remarks(gone.file)).toEqual([]);
  expect(gone.changes.map((c) => c.kind)).toContain("uncommented");
  const left = await joined({ base: over, theirs: await taken(over, "keys"), now: over });
  expect((await linesOf(left.file)).flatMap((l) => l.comments.map((c) => c.on))).toEqual([TAR]);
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

test("an answer answers its comment though that has other words since, comes once however often it is joined, and stands on what the comment does", async () => {
  const both = await said(line, { reword: "cmt:1", text: "Which one?" }, { answer: "cmt:1", text: "The old one." });
  const once = await joined({ base: line, theirs: both, now: line });
  const on = async (file: Uint8Array): Promise<unknown[]> => (await linesOf(file)).flatMap((l) => l.comments.map((c) => [c.text, c.on, c.answers.map((a) => a.text)]));
  expect(await on(once.file)).toEqual([["Which one?", KEYS, ["The old one."]]]);
  const answered = await said(over, { answer: "cmt:1", text: "The old one." });
  const edited = await said(over, { find: "hang in", text: "lie in" });
  const first = await joined({ base: over, theirs: answered, now: edited });
  const again = await joined({ base: over, theirs: answered, now: first.file });
  expect([await remarks(again.file), again.changes]).toEqual([["Which shed?", "The old one."], []]);
  const less = await joined({ base: over, theirs: answered, now: await taken(answered, "keys") });
  expect([await remarks(less.file), less.clashes]).toEqual([["Which shed?", "The old one."], []]);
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

test("a row with a comment on it that theirs took out is struck in a tracked join, and the comment waits with it", async () => {
  const rows = word(para(run(BOATS)) + table([["What", "Where"], ["Keys", "Shed"], ["Tar", "Loft"]]).replace(run("Shed"), commented(1, run("Shed"))) + para(run(TAR)), ASKED);
  const without = await taken(rows, "Keys");
  for (const now of [rows, await said(rows, { find: "Loft", text: "Yard" }), await said(rows, { settle: "cmt:1" })]) {
    const r = await joined({ base: rows, theirs: without, now }, { tracked: true });
    expect(r.clashes).toEqual([]);
    expect(await remarks(await decided(r.file, "reject"))).toEqual(["Which shed?"]);
    expect(await remarks(await decided(r.file, "accept"))).toEqual([]);
  }
});

test("a line that comes back because the other side changed its words brings the comment that ends in it", async () => {
  const from = word(para(run("Boats") + start(1) + run(" and oars")) + para(run(TAR) + end(1)) + para(run("That is all.")), ASKED);
  // Another program took the line out, and the comment with it.
  const bare = edited(from, "word/document.xml", (xml) => xml.replace(para(run(TAR) + end(1)), "").replace(start(1), ""));
  const cutOff = edited(bare, "word/comments.xml", (xml) => xml.replace(/<w:comment\b.*<\/w:comment>/su, ""));
  const r = await joined({ base: from, theirs: await said(from, { find: "Leith", text: "Ayr" }), now: cutOff });
  expect([await texts(r.file), await remarks(r.file)]).toEqual([["Boats and oars", "Tar is bought in Ayr.", "That is all."], ["Which shed?"]]);
  expect(r.clashes).toMatchObject([{ base: TAR, now: null, stands: "theirs" }]);
});

test("a new comment comes over onto words that the other side wrote anew, with its mark behind its beginning", async () => {
  const from = word(para(run(BOATS)) + para(run(TAR)));
  const theirs = await said(from, { comment: await lineOf(from, "bought"), text: "Is it?", on: "bought" });
  for (const now of [{ find: "is bought", text: "comes" }, { find: "bought", text: "sold" }])
    for (const tracked of [false, true]) {
      const r = await joined({ base: from, theirs, now: await said(from, now) }, { tracked });
      expect(await remarks(r.file)).toEqual(["Is it?"]);
      expect(partOf(r.file)).toMatch(/commentRangeStart.*commentRangeEnd.*commentReference/su);
    }
});
