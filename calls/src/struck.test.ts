// The lines that wait to go, which `read` gives with `struck`: as they were, at their places, beside the others as they are.
import { expect, test } from "vitest";
import { cut, join, read, type Edit, type WordChange, type WordLine } from "./index.ts";
import { changed, compared, linesOf, named, NOW } from "./testing/calls.ts";
import { commented, control, edited, field, ITEM, marked, noteMark, para, run, SECTION_END, table, tracked, word } from "./testing/word.ts";

async function all(file: Uint8Array, more: { part?: string; find?: string } = {}): Promise<readonly WordLine[]> {
  const r = await read(file, { struck: true, ...more });
  if (!r.ok || r.format !== "word") throw new Error(JSON.stringify(r));
  return r.lines;
}
const strike = async (file: Uint8Array, ...edits: readonly Edit[]): Promise<Uint8Array> => (await changed(file, edits, { author: "Lena", tracked: true })).file;
const end = (id: number): string => `<w:rPr><w:del w:id="${id}" w:author="Lena" w:date="2027-03-02T09:00:00Z"/></w:rPr>`;

test("lines, items, rows and tables that are struck stand at their places with the text and the name they had", async () => {
  const file = word(
    ["Berths are let by the year.", "Keys are kept here."].map((t) => para(run(t), { props: ITEM })).join("") + para(run("The boats:")) + table([["Tern", "9"], ["Skiff", "4"]]) + para(run("And one more:")) + table([["Gig", "2"]]) + para(run("Yours,")),
  );
  const before = await linesOf(file);
  const after = await strike(file, ...(await Promise.all(["Berths", "Skiff", "Gig"].map(async (w) => ({ remove: await named(file, w) })))));
  const lines = await all(after);
  expect(lines.filter((l) => l.struck).map((l) => l.text)).toEqual([expect.stringContaining("Berths"), "| Skiff | 4 |", expect.stringContaining("⟦table"), "| Gig | 2 |"]);
  for (const l of lines.filter((x) => x.struck)) {
    expect(before.find((x) => x.at === l.at && x.text === l.text)?.line).toBe(l.line);
    expect(l.pending).toContainEqual(expect.objectContaining({ author: "Lena" }));
  }
  expect(lines.map((l) => l.at)).toEqual(before.map((l) => l.at));
  expect(lines.filter((l) => l.struck !== true)).toEqual(await linesOf(after));
  expect(new Set(lines.map((l) => l.line)).size).toBe(lines.length);
});

test("a line struck in part stays as it is, a comment is on the struck line that it is on, and part and find hold for it", async () => {
  const file = word(
    para(run("Keep ") + tracked("del", 1, "this"), { props: end(11) }) + para(commented(5, tracked("del", 2, "All of it goes.")), { props: end(12) }) + para(tracked("del", 3, "and ") + run("the tail.")),
    { comments: { 5: "Why?" } },
  );
  expect((await all(file)).map((l) => [l.text, l.struck, l.struck === true ? l.comments.map((c) => c.text) : null])).toEqual([["Keep ", undefined, null], ["All of it goes.", true, ["Why?"]], ["the tail.", undefined, null]]);
  expect((await all(file, { find: "all of it" })).map((l) => l.text)).toEqual(["All of it goes."]);
  expect(await all(file, { part: "header" })).toEqual([]);
  expect(await read(file, { struck: "yes" as unknown as boolean })).toMatchObject({ ok: false, refused: [{ code: "options_unread" }] });
});

test("a line that is on its way elsewhere is there at both its places, and a file with nothing struck reads as without the option", async () => {
  const file = word(["One", "Two", "Three"].map((t) => para(run(t))).join(""));
  expect(await all(file)).toEqual(await linesOf(file));
  const moved = await strike(file, { move: await named(file, "One"), after: await named(file, "Three") });
  expect((await all(moved)).map((l) => [l.text, l.struck])).toEqual([["One", true], ["Two", undefined], ["Three", undefined], ["One", undefined]]);
  const spaced = edited(moved, "/word/document.xml", (xml) => xml.replace("<w:body>", "<w:body>\n  "));
  expect((await all(spaced)).map((l) => l.text)).toEqual(["One", "Two", "Three", "One"]);
});

test("a note whose sign is struck is there with the name it had and the change that takes the sign, whether its line goes or stays", async () => {
  const file = word(para(run("The boats lie at the pier.") + noteMark(1)) + para(run("The fee is due.") + noteMark(2)) + para(run("A lost key is paid for.") + noteMark(3)), {
    footnotes: { 1: "Since May.", 2: "Without tax.", 3: "At cost." },
  });
  const before = await linesOf(file);
  const after = await strike(file, { remove: await named(file, "The fee") }, { line: await named(file, "The boats"), text: "The boats lie at the pier." });
  const lines = await all(after);
  const notes = lines.filter((l) => l.part === "footnotes");
  expect(notes.map((l) => [l.line, l.struck])).toEqual(before.filter((l) => l.part === "footnotes").map((l, k) => [l.line, k < 2 ? true : undefined]));
  expect(notes.map((l) => l.text.replace(/^\[\^\d+\]: /u, ""))).toEqual(["Since May.", "Without tax.", "At cost."]);
  for (const [k, words] of ["The boats", "The fee"].entries()) {
    const line = lines.find((l) => l.text.includes(words));
    expect(notes[k]?.pending).toEqual(line?.pending.filter((p) => p.text.startsWith("[^")));
    expect(notes[k]?.pending).toHaveLength(1);
  }
});

test("a struck line reads as among all the others: its number, its field's place among those of one id, and a comment that ends further on", async () => {
  const berth = (shown: string): string => control(7, run(shown), { title: "Berth" });
  const file = word(
    ["Berths are let by the year.", "Keys are kept here.", "Dogs stay on a lead."].map((t) => para(run(t), { props: ITEM })).join("") +
      para(run("Berth ") + berth("4")) +
      para(`<w:commentRangeStart w:id="5"/>${run("The other berth is ")}${berth("9")}`) +
      para(`${run("by the wall.")}<w:commentRangeEnd w:id="5"/><w:r><w:commentReference w:id="5"/></w:r>`),
    { comments: { 5: "Which wall?" } },
  );
  const before = await linesOf(file);
  const lines = await all(await strike(file, { remove: await named(file, "Keys") }, { remove: await named(file, "Dogs") }, { remove: await named(file, "The other") }));
  for (const words of ["Dogs", "The other"]) {
    const [was, now] = [before, lines].map((some) => some.find((l) => l.text.includes(words)));
    expect(now).toMatchObject({ struck: true, line: was?.line, text: was?.text, fields: was?.fields, at: was?.at });
  }
  expect(lines.find((l) => l.text.includes("The other"))?.comments.map((c) => c.text)).toEqual(["Which wall?"]);
});

test("a table of which one row is struck and the other stands in a control stays, and so does a section whose last words are struck", async () => {
  const file = word(
    para(run("Before.")) + table([["Tern", "9"], ["Skiff", "4"]]).replace(/<w:tr>(?:(?!<w:tr>).)*Skiff.*?<\/w:tr>/u, (row) => control(8, row, { kind: "" })) +
      para(run("The end of part one."), { props: SECTION_END.replace(/^.*?(<w:sectPr>.*<\/w:sectPr>).*$/u, "$1") }) + para(run("Part two.")),
  );
  const lines = await all(await strike(file, { remove: await named(file, "Tern") }, { remove: await named(file, "part one") }));
  expect(new Set(lines.map((l) => l.line)).size).toBe(lines.length);
  expect(lines.filter((l) => l.struck).map((l) => l.text)).toEqual([expect.stringContaining("Tern"), "The end of part one."]);
});

const LETTER = word(
  para(run("The boats lie at the pier.")) + para(run("Keys are kept here."), { props: ITEM }) + para(run("Dogs stay on a lead."), { props: ITEM }) + table([["Boat", "Fee"], ["Gig", "20"], ["Punt", "10"]]) + para(run("Life jackets are worn.")),
);
const BY = { author: "Lena", now: NOW } as const;
/** The letter with what holds these words struck, its struck lines, and the file with every strike decided one way. */
async function decidedOn(words: string): Promise<{ readonly struck: Uint8Array; readonly lines: readonly WordLine[]; readonly by: (how: "accept" | "reject") => Promise<{ readonly file: Uint8Array; readonly changes: readonly WordChange[] }> }> {
  const before = await linesOf(LETTER);
  const line = words === "the table" ? before.find((l) => l.text.includes("⟦table"))?.line : await named(LETTER, words);
  const struck = await strike(LETTER, { remove: line ?? "" });
  const lines = await all(struck);
  const ids = [...new Set(lines.flatMap((l) => l.pending.map((p) => p.id)))];
  return { struck, lines: lines.filter((l) => l.struck), by: (how) => changed(struck, ids.map((id): Edit => (how === "accept" ? { accept: id } : { reject: id })), { tracked: false }) };
}
const bare = (changes: readonly WordChange[]): unknown[] => changes.map(({ edit: _, edits: __, followed: ___, ...c }) => c);

test.each(["The boats", "Dogs", "Gig", "the table"])("%s: a strike that is accepted is told of the struck line, which is gone, and one that is refused of the line that it is again", async (words) => {
  const { struck, lines, by } = await decidedOn(words);
  const [gone, back] = [await by("accept"), await by("reject")];
  const [accepted, refused] = [await compared(struck, gone.file), await compared(struck, back.file)];
  const about = (changes: readonly WordChange[], kind: string): unknown[] => changes.filter((c) => c.kind === kind).map((c) => [c.oldLine, c.oldAt, c.struck, c.was, c.now]);
  expect(about(accepted.changes, "removed")).toEqual(lines.map((l) => [l.line, l.at, true, l.text, null]));
  expect(about(refused.changes, "added")).toEqual(lines.map((l) => [l.line, l.at, true, null, l.text]));
  expect([accepted, refused].map(({ changes }) => ["accepted", "rejected"].map((kind) => changes.some((c) => c.kind === kind)))).toEqual([[true, false], [false, true]]);
  // The call that decided says the same, and an undo tells the strike as it comes back, and takes it back by those changes.
  expect([gone, back].map((x) => bare(x.changes))).toEqual([accepted, refused].map((x) => bare(x.changes)));
  const undone = await compared(gone.file, struck);
  expect(undone.changes.filter((c) => c.kind === "added").map((c) => [c.line, c.oldLine, c.struck, c.id])).toEqual(lines.map((l, k) => [l.line, null, true, accepted.changes.filter((c) => c.kind === "removed")[k]?.id]));
  const again = await join({ base: gone.file, theirs: struck, now: gone.file }, { ...BY, tracked: false, only: accepted.changes.map((c) => c.id) });
  expect(again.ok && (await all(again.file)).map((l) => [l.line, l.text, l.struck])).toEqual((await all(struck)).map((l) => [l.line, l.text, l.struck]));
});

test("a struck line is cut by its name, with its number, and what is decided of it in the small file goes into the long one", async () => {
  for (const words of ["The boats", "Dogs", "Gig"]) {
    const { struck, lines, by } = await decidedOn(words);
    const small = await cut(struck, lines.map((l) => l.line));
    if (!small.ok) throw new Error(JSON.stringify(small.refused));
    const there = await all(small.file);
    expect(there.filter((l) => l.struck).map((l) => l.text)).toEqual(lines.map((l) => l.text));
    const ids = [...new Set((await linesOf(small.file)).flatMap((l) => l.pending.map((p) => p.id)))];
    for (const how of ["accept", "reject"] as const) {
      const theirs = (await changed(small.file, ids.map((id): Edit => (how === "accept" ? { accept: id } : { reject: id })), { tracked: false })).file;
      const r = await join({ base: small, theirs, now: struck }, { ...BY, tracked: false });
      expect(r.ok && (await all(r.file)).map((l) => l.text)).toEqual((await all((await by(how)).file)).map((l) => l.text));
    }
  }
  expect(await cut(LETTER, ["zzzzzz"])).toMatchObject({ ok: false, refused: [{ code: "line_unknown" }] });
});

test("a reference whose number followed a strike is told as it was decided, and so is a picture or a tab that was struck", async () => {
  const from = word(
    ["Berths are let by the year.", "Keys are kept here."].map((t) => para(run(t), { props: ITEM })).join("") + para(marked("Lead", 3, run("Dogs stay on a lead.")), { props: ITEM }) + para(run("Whoever breaks clause ") + field("REF Lead \\r \\h", "3") + run(" pays.")) + para("<w:r><w:tab/></w:r>") + para(run("Yours,")),
  );
  const struck = await strike(from, { remove: await named(from, "Keys") }, { remove: (await linesOf(from)).find((l) => l.at === 4)?.line ?? "" });
  const ids = [...new Set((await linesOf(struck)).flatMap((l) => l.pending.map((p) => p.id)))];
  for (const [how, kind] of [["accept", "accepted"], ["reject", "rejected"]] as const) {
    const { file } = await changed(struck, ids.map((id): Edit => (how === "accept" ? { accept: id } : { reject: id })), { tracked: false });
    const { changes } = await compared(struck, file);
    const decided = changes.filter((c) => c.kind === "accepted" || c.kind === "rejected");
    expect(new Set(decided.map((c) => c.kind))).toEqual(new Set([kind]));
    expect(new Set(decided.map((c) => c.pending))).toEqual(new Set(ids));
  }
});
