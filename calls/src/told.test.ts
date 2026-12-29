// What a call says of the edits it was given: each change that was made, why one made none, which one of several is at
// fault, and in words that a program with no folder of the document can act on.
import { expect, test } from "vitest";
import { change, type Edit } from "./index.ts";
import { BY, changed, linesOf, named, refused, said, texts } from "./testing/calls.ts";
import { field, HEADING, ITEM, link, marked, noteMark, para, run, table, tracked, word } from "./testing/word.ts";

const links = { rId20: "https://alder.example/rules" };
const see = word(para(run("See ") + link("rId20", run("the rules")) + run(" first.")) + para(run("The gate is shut.")), { links });

test("a link led to another address is told as a change of its line", async () => {
  const now = "See [the rules](https://alder.example/dues) first.";
  const r = await changed(see, [{ line: await named(see, "the rules"), text: now }]);
  expect(await texts(r.file)).toEqual([now, "The gate is shut."]);
  expect(said(r.changes)).toEqual([
    { kind: "format", was: "See [the rules](https://alder.example/rules) first.", now, edit: 0, followed: undefined },
  ]);
  expect(r.notes).toEqual([]);
});

test("a tracked call says what Word keeps no revision of, and that a rejection leaves it", async () => {
  const line = await named(see, "the rules");
  for (const text of ["See the rules first.", "See [the rules](https://alder.example/dues) first."]) {
    const { changes, notes } = await changed(see, [{ line, text }], { tracked: true });
    expect(changes.map((c) => c.revisions)).toEqual([[]]);
    expect(notes).toEqual([
      { code: "not_tracked", line: changes[0]?.line, said: expect.stringMatching(/^Word tracks no change of a link, so `reject` leaves this as it is now: link /u) },
    ]);
  }
});

test("an edit that changed nothing says why, on its line, beside those that did", async () => {
  const file = word(para(run("The skiff is dried.")) + table([["Boat", "Berth"], ["Tern", "9"]]) + para(run("The gate is shut.")));
  const lines = await linesOf(file);
  const grid = lines.find((l) => l.text.includes("⟦table"));
  const r = await changed(file, [
    { line: await named(file, "gate"), text: "The gate is shut." },
    { line: grid?.line ?? "", text: grid?.text.replace("2 rows", "3 rows") ?? "" },
    { line: await named(file, "skiff"), text: "The skiff is washed." },
  ]);
  expect(r.changes.map((c) => c.edit)).toEqual([2]);
  expect(r.notes).toEqual([
    { code: "nothing_to_change", line: null, said: "Edit 0 changed nothing. The file has already what it asks for, or ao does not write it." },
    { code: "nothing_to_change", line: grid?.line, said: expect.stringMatching(/^Edit 1 changed nothing\. .*rows/u) },
  ]);
});

test("words written over in the author's own pending change are told by that change's id", async () => {
  const file = word(para(run("The fee is ten pounds.")) + para(run("The gate is shut.")));
  const first = await changed(file, [{ line: await named(file, "fee"), text: "The fee is twelve pounds." }], { tracked: true });
  const again = await changed(first.file, [{ line: await named(first.file, "fee"), text: "The fee is fifteen pounds." }], {
    tracked: true,
    now: new Date("2027-03-02T10:00:00Z"),
  });
  const [c] = again.changes;
  expect(c?.revisions).not.toEqual([]);
  expect(await texts((await changed(again.file, [{ reject: c?.pending ?? "" }])).file)).toEqual(await texts(file));
});

test("an edit that only the check of the whole file fails is refused alone, whatever lines that check names", async () => {
  // A table of contents whose field begins in the heading before it takes no line between the two.
  const [begin = "", end = ""] = field('TOC \\o "1-3" \\h', "@").split(run("@"));
  const entry = `<w:hyperlink w:anchor="_Toc1">${run("Boat rules ")}${field("PAGEREF _Toc1 \\h", "1")}</w:hyperlink>`;
  const file = word(
    para(marked("_Toc1", 1, run("Boat rules")) + begin, { props: HEADING }) +
      para(entry) +
      para(end) +
      para(run("The gate is shut.")) +
      para(run("The gig is hired.")),
  );
  const edits: Edit[] = [
    { line: await named(file, "gate"), text: "The gate is locked." },
    { after: await named(file, "# Boat rules"), text: "The beam is tarred." },
    { line: await named(file, "gig"), text: "The gig is let." },
  ];
  const r = await changed(file, edits, { allOrNothing: false });
  expect(r.refused.map((x) => [x.edit, x.code])).toEqual([[1, "core_fault"]]);
  expect(r.changes.map((c) => c.edit)).toEqual([0, 2]);
  expect((await refused(file, edits)).refused.map((x) => x.edit)).toEqual([1]);
});

test("a call that cannot be read is refused by a code, and nothing is thrown", async () => {
  const line = await named(see, "gate");
  const edits: Edit[] = [{ line, text: "The gate is locked." }];
  const calls: readonly (readonly [unknown, unknown, string])[] = [
    ["no list", BY, "edits_unread"],
    [edits, undefined, "author_missing"],
    [edits, { author: " " }, "author_missing"],
    [edits, { author: "Ann\u0001Teal" }, "author_unread"],
    [edits, { ...BY, now: new Date("no date") }, "date_unread"],
    [[{ line, text: "The gate\u000b is locked." }], BY, "text_unread"],
  ];
  for (const [given, options, code] of calls) {
    const r = await change(see, given as Edit[], options as typeof BY);
    expect(r.refused.map((x) => x.code)).toEqual([code]);
    expect(r.ok).toBe(false);
  }
});

test("a header's line is written by its words, with no word of where it stands", async () => {
  const file = word(para(run("The gate is shut.")), { header: para(run("Boat rules")) });
  const { file: now } = await changed(file, [{ line: await named(file, "Boat rules"), text: "Boat rules of 2027" }]);
  const [head] = (await linesOf(now)).filter((l) => l.part === "header");
  expect(head?.text).toMatch(/\] Boat rules of 2027$/u);
});

test("no refusal speaks of a folder, its files or a save", async () => {
  const file = word(
    para(run("Dues are paid monthly."), { props: ITEM }) +
      para(run("The gig ") + tracked("ins", 11, "and the skiff ") + run("may be hired.")) +
      table([["Boat", "Berth"], ["Tern", "9"]]) +
      para(run("The tar is hot") + noteMark(1) + run(".")),
    { footnotes: { 1: "Mind the beam." }, header: para(run("Boat rules")) },
  );
  const at = (words: string): Promise<string> => named(file, words);
  const bad: Edit[] = [
    { line: await at("gig"), text: "The gig may be hired ⟦picture⟧." },
    { line: await at("gig"), text: "The barge may be let." },
    { line: await at("Tern"), text: "| Tern | 9 | 10 |" },
    { line: await at("Tern"), text: "No row at all." },
    { line: await at("tar"), text: "The tar is hot[^1][^1]." },
    { line: await at("tar"), text: "The tar is hot[^7]." },
    { line: await at("Dues"), text: "Dues are paid [monthly](nowhere)." },
    { after: await at("Boat rules"), text: "| a | b |" },
  ];
  const all: string[] = [];
  for (const e of bad) {
    const r = await change(file, [e], { ...BY, tracked: true });
    all.push(...r.refused.map((x) => x.said), ...(r.ok ? r.notes.map((n) => n.said) : []));
  }
  expect(all.length).toBeGreaterThan(5);
  expect(all.filter((s) => /↳|\bfolder\b|\.md\b|\bsaved?\b|\byour reply\b|\bthe user\b/u.test(s))).toEqual([]);
});
