// Edits a program makes in a Word file it has as bytes: what each changes in the file given back, what follows from
// it, and what is refused with nothing written.
import { expect, test } from "vitest";
import { change, read, type Edit } from "./index.ts";
import { BY, changed, linesOf, named, NOW, refused, said, texts } from "./testing/calls.ts";
import { field, HEADING, ITEM, marked, para, partOf, run, table, tracked, word } from "./testing/word.ts";

const rules = word(
  para(run("Loft rules"), { props: HEADING }) +
    para(run("The loft is swept weekly."), { id: "1A2B3C4D" }) +
    para(run("The needles are kept dry.")) +
    para(run("The gate is shut at dusk.")),
);
/** Clauses, the second of which a line below refers to by its number. */
const clauses = word(
  para(run("Dues are paid monthly."), { props: ITEM }) +
    para(run("The club keeps a list."), { props: ITEM }) +
    para(marked("_Ref1", 1, run("A berth may not be let.")), { props: ITEM }) +
    para(run("A breach of clause ") + field("REF _Ref1 \\r \\h", "3") + run(" ends the licence.")),
);

test("a line's words, new lines and a line taken out are written, and each change names its edit", async () => {
  const [sweep, needles, gate] = [await named(rules, "swept"), await named(rules, "needles"), await named(rules, "gate")];
  const r = await changed(rules, [
    { line: sweep, text: "The loft is swept daily." },
    { after: needles, text: "The beam is tarred in May.\n\nThe tar is kept outside." },
    { remove: gate },
  ]);
  expect(await texts(r.file)).toEqual([
    "# Loft rules",
    "The loft is swept daily.",
    "The needles are kept dry.",
    "The beam is tarred in May.",
    "The tar is kept outside.",
  ]);
  expect(r.refused).toEqual([]);
  expect(r.changes[0]).toMatchObject({
    kind: "text",
    part: "body",
    para: "1A2B3C4D",
    was: "The loft is swept weekly.",
    now: "The loft is swept daily.",
    revisions: [],
    edit: 0,
  });
  expect(said(r.changes.filter((c) => c.edit === 1))).toEqual([
    { kind: "added", was: null, now: "The beam is tarred in May.", edit: 1, followed: undefined },
    { kind: "added", was: null, now: "The tar is kept outside.", edit: 1, followed: undefined },
  ]);
  expect(said(r.changes.filter((c) => c.edit === 2))).toEqual([
    { kind: "removed", was: "The gate is shut at dusk.", now: null, edit: 2, followed: undefined },
  ]);
  expect(partOf(r.file)).not.toMatch(/<w:(?:ins|del)\b/u);
});

test("a change says where its line stands in the file given back, and where it stood in the one given", async () => {
  const r = await changed(rules, [
    { after: await named(rules, "Loft rules"), text: "Read them once a year." },
    { line: await named(rules, "needles"), text: "The needles are kept in oil." },
    { remove: await named(rules, "gate") },
  ]);
  expect(r.changes.map(({ kind, partName, at, oldAt }) => ({ kind, partName, at, oldAt }))).toEqual([
    { kind: "added", partName: "/word/document.xml", at: 1, oldAt: null },
    { kind: "text", partName: "/word/document.xml", at: 3, oldAt: 2 },
    { kind: "removed", partName: "/word/document.xml", at: 3, oldAt: 3 },
  ]);
});

test("a line's further lines are new ones after it", async () => {
  const r = await changed(rules, [{ line: await named(rules, "needles"), text: "The needles are kept dry.\nSo is the twine." }]);
  expect((await texts(r.file)).slice(2, 4)).toEqual(["The needles are kept dry.", "So is the twine."]);
  expect(said(r.changes)).toEqual([{ kind: "added", was: null, now: "So is the twine.", edit: 0, followed: undefined }]);
});

test("tracked edits stand in the file as revisions under the author's name and the date given", async () => {
  const edits = [
    { line: await named(rules, "swept"), text: "The loft is swept daily." },
    { after: await named(rules, "needles"), text: "The beam is tarred in May." },
    { remove: await named(rules, "gate") },
  ];
  const r = await changed(rules, edits, { tracked: true });
  const xml = partOf(r.file);
  for (const c of r.changes) {
    expect(c.revisions.length).toBeGreaterThan(0);
    expect(c.pending).toBe(c.revisions.join("+"));
    for (const id of c.revisions)
      expect(xml).toMatch(new RegExp(`<w:(?:ins|del)\\b(?=[^>]* w:id="${id}")(?=[^>]* w:author="Ann Teal")[^>]* w:date="2027-03-02T09:00:00Z"`, "u"));
  }
  const all = r.changes.flatMap((c) => c.revisions);
  expect(new Set(all).size).toBe(all.length);
  expect([...xml.matchAll(/<w:(?:ins|del)\b[^>]* w:id="(\d+)"/gu)].map((m) => Number(m[1])).sort()).toEqual([...all].sort());

  // Each of them can be decided by its id in a later call.
  const back = await changed(r.file, r.changes.map((c) => ({ reject: c.pending ?? "" })));
  expect(await texts(back.file)).toEqual(await texts(rules));
});

test("edits are tracked where the file tracks changes, unless the call says otherwise", async () => {
  const file = word(para(run("The loft is swept weekly.")), { settings: "<w:trackRevisions/>" });
  const edit = { line: await named(file, "loft"), text: "The loft is swept daily." };
  expect((await changed(file, [edit])).changes[0]?.revisions).not.toEqual([]);
  expect((await changed(file, [edit], { tracked: false })).changes[0]?.revisions).toEqual([]);
});

test("a pending change is accepted or rejected by its id, and the others stay pending", async () => {
  const file = word(
    para(run("The beam is ") + tracked("del", 11, "oiled") + tracked("ins", 12, "tarred") + run(".")) +
      para(run("The loft is swept") + tracked("ins", 13, " daily") + run(".")),
  );
  const r = await changed(file, [{ accept: "11" }, { reject: "13" }]);
  expect(await texts(r.file)).toEqual(["The beam is tarred.", "The loft is swept."]);
  expect(r.changes.map((c) => [c.kind, c.pending, c.edit])).toEqual([["accepted", "11", 0], ["rejected", "13", 1]]);
  const xml = partOf(r.file);
  expect(xml).toContain('w:id="12"');
  expect(xml).not.toMatch(/w:id="1[13]"/u);
});

test("the number in a reference follows a clause that goes, and is told as nobody's edit", async () => {
  const edits = [{ remove: await named(clauses, "keeps a list") }];
  for (const track of [false, true]) {
    const r = await changed(clauses, edits, { tracked: track });
    const [gone, ref] = r.changes;
    expect(gone).toMatchObject({ kind: "removed", now: null, edit: 0 });
    expect(ref).toMatchObject({ kind: "text", followed: true });
    expect(ref?.was).toContain('"3"');
    expect(ref?.now).toContain('"2"');
    expect(ref?.edit).toBeUndefined();
    expect(r.changes).toHaveLength(2);
    expect(r.notes).toEqual([
      { code: "renumbered", line: await named(r.file, "berth"), said: "Its number and those after it in its list changed: 3. is now 2." },
    ]);
  }
});

test("the number in a reference follows a clause that is rejected, and leaves no revision of its own", async () => {
  const theirs = '<w:rPr><w:ins w:id="22" w:author="Tove Berg" w:date="2027-03-02T09:00:00Z"/></w:rPr>';
  const file = word(
    para(tracked("ins", 21, "Dues are paid monthly."), { props: `${ITEM}${theirs}` }) +
      para(marked("_Ref1", 1, run("A berth may not be let.")), { props: ITEM }) +
      para(run("A breach of clause ") + field("REF _Ref1 \\r \\h", "2") + run(" ends the licence.")),
  );
  const r = await changed(file, [{ reject: "21" }, { reject: "22" }], { tracked: true });
  const ref = r.changes.filter((c) => c.followed === true);
  expect(r.changes.map((c) => c.kind)).toEqual(["rejected", "rejected", "text"]);
  expect(ref).toHaveLength(1);
  expect(ref[0]).toMatchObject({ kind: "text", revisions: [] });
  expect(ref[0]?.now).toContain('"1"');
  expect(partOf(r.file)).not.toMatch(/<w:(?:ins|del)\b/u);
});

test("one edit that cannot be made refuses them all, and nothing is given back", async () => {
  const sweep = await named(rules, "swept");
  const r = await refused(rules, [
    { line: sweep, text: "The loft is swept daily." },
    { line: "zzzzzz", text: "The beam." },
  ]);
  expect(r).toEqual({ ok: false, refused: [{ edit: 1, code: "line_unknown", said: "The file has no line zzzzzz." }] });
  expect(await refused(rules, [{ line: sweep, text: "[Kelpie] The loft." }])).toMatchObject({
    refused: [{ edit: 0, code: "style_not_found" }],
  });
});

test("with allOrNothing false the good edits are written and the others are told, none of them in part", async () => {
  const [sweep, needles] = [await named(rules, "swept"), await named(rules, "needles")];
  const r = await changed(
    rules,
    [
      { after: needles, text: "The twine is waxed.\n[Kelpie] The beam." },
      { line: sweep, text: "The loft is swept daily." },
      { accept: "99" },
    ],
    { allOrNothing: false },
  );
  expect((await texts(r.file)).slice(0, 4)).toEqual([
    "# Loft rules",
    "The loft is swept daily.",
    "The needles are kept dry.",
    "The gate is shut at dusk.",
  ]);
  expect(r.changes.map((c) => c.edit)).toEqual([1]);
  expect(r.refused.map((x) => [x.edit, x.code])).toEqual([[0, "style_not_found"], [2, "change_unknown"]]);
  const none = await changed(rules, [{ remove: "zzzzzz" }], { allOrNothing: false });
  expect(none.file).toBe(rules);
  expect(none.refused).toHaveLength(1);
});

test("an edit that is none, or that another one meets, is refused by its code", async () => {
  const file = word(para(run("The berths.")) + table([["Berth", "Length"], ["Tern", "9 m"], ["Wren", "7 m"]]) + para(run("The end.")));
  const [berths, whole, head, row] = [
    await named(file, "The berths"),
    await named(file, "⟦table"),
    await named(file, "| Berth"),
    await named(file, "| Tern"),
  ];
  const code = async (...edits: unknown[]): Promise<unknown> =>
    (await refused(file, edits as Edit[])).refused.map((r) => [r.edit, r.code]);
  expect(await code({ line: berths })).toEqual([[0, "edit_unread"]]);
  expect(await code({ line: berths, text: "One.", after: berths })).toEqual([[0, "edit_unread"]]);
  expect(await code(null)).toEqual([[0, "edit_unread"]]);
  expect(await code({ after: berths, text: " \n" })).toEqual([[0, "text_empty"]]);
  expect(await code({ after: berths, text: "{a1b2c3} The beam." })).toEqual([[0, "text_unread"]]);
  expect(await code({ line: berths, text: "One." }, { remove: berths })).toEqual([[1, "line_named_twice"]]);
  expect(await code({ remove: whole }, { line: row, text: "| Tern | 8 m |" })).toEqual([[1, "line_removed"]]);
  expect(await code({ after: head, text: "The beam." })).toEqual([[0, "between_rows"]]);
});

test("words that hold a colleague's pending change are refused by the change's id, in words a caller can act on", async () => {
  const file = word(
    para(run("The loft is swept ") + tracked("ins", 41, "and aired ") + run("daily.")) +
      para(run("The ") + tracked("ins", 42, "old ") + tracked("del", 43, "tarred ") + run("beam is kept.")),
  );
  const [sweep, beam] = [await named(file, "swept"), await named(file, "beam")];
  const one = await refused(file, [{ remove: sweep }]);
  expect(one.refused).toEqual([
    {
      edit: 0,
      code: "overlaps_foreign_revision",
      said:
        "The words hold a tracked change that nobody has decided yet (41): `accept` or `reject` it in a call before this one, or leave the line as it is.",
    },
  ]);
  const two = await refused(file, [{ remove: beam }]);
  expect(two.refused[0]?.said).toContain("tracked changes that nobody has decided yet (42, 43)");
  expect((await changed((await changed(file, [{ accept: "42" }, { accept: "43" }])).file, [{ remove: beam }])).changes).toHaveLength(1);
});

test("a row goes after a row, a line after a whole table, and a table goes with its rows", async () => {
  const file = word(para(run("The berths.")) + table([["Berth", "Length"], ["Tern", "9 m"]]) + para(run("The end.")));
  const [whole, row] = [await named(file, "⟦table"), await named(file, "| Tern")];
  const more = await changed(file, [
    { after: row, text: "| Wren | 7 m |" },
    { after: whole, text: "All lengths are over all." },
  ]);
  expect((await texts(more.file)).slice(2)).toEqual([
    "| Berth | Length |",
    "| Tern | 9 m |",
    "| Wren | 7 m |",
    "All lengths are over all.",
    "The end.",
  ]);
  const none = await changed(file, [{ remove: whole }]);
  expect(await texts(none.file)).toEqual(["The berths.", "The end."]);
  expect(none.changes.map((c) => [c.kind, c.edit])).toEqual([["removed", 0], ["removed", 0], ["removed", 0]]);
});

test("no edits, and edits that ask for what stands there, give back the bytes given", async () => {
  expect(await change(rules, [], BY)).toEqual({ ok: true, format: "word", file: rules, changes: [], renamed: [], notes: [], refused: [] });
  const r = await changed(rules, [{ line: await named(rules, "swept"), text: "The loft is swept weekly." }], { tracked: true });
  expect(r.file).toBe(rules);
  expect(r.changes).toEqual([]);
  expect(r.notes.map((n) => n.code)).toEqual(["nothing_to_change"]);
});

test("a new line in a header needs no word of where it stands", async () => {
  const file = word(para(run("The beam is tarred.")), { header: para(run("Heron Rowers")) });
  const r = await changed(file, [{ after: await named(file, "Heron"), text: "Loft rules\n- Issue 2" }], { tracked: true });
  expect(r.changes.map((c) => [c.kind, c.part])).toEqual([["added", "header"], ["added", "header"]]);
  expect(partOf(r.file, "/word/header1.xml")).toContain("Issue 2");
});

test("nothing is written beside the edits unless it is asked for", async () => {
  const cell = (text: string, fill: string): string =>
    `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="${fill}"/></w:tcPr>${para(run(text))}</w:tc>`;
  const row = (job: string, state: string, fill: string): string => `<w:tr>${cell(job, "FFFFFF")}${cell(state, fill)}</w:tr>`;
  const jobs = `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${row("Job", "State", "D9D9D9")}${row("Beam", "Late", "F4CCCC")}${row("Loft", "Done", "D9EAD3")}${row("Gate", "Late", "F4CCCC")}${row("Twine", "Done", "D9EAD3")}</w:tbl>`;
  const file = word(para(run("The jobs.")) + jobs + para(run("The end.")));
  const edits = [{ line: await named(file, "| [shaded FFFFFF] Gate"), text: "| [shaded FFFFFF] Gate | [shaded F4CCCC] Done |" }];
  const fills = (bytes: Uint8Array): (string | undefined)[] =>
    partOf(bytes).split("<w:tr").slice(1).map((tr) => /w:fill="((?!FFFFFF)\w+)"/u.exec(tr)?.[1]);
  const asked = await changed(file, edits);
  expect(fills(asked.file)).toEqual(fills(file));
  expect(partOf(asked.file)).not.toContain("w:keepNext");
  expect(asked.notes.map((n) => n.code)).toEqual(["state_look"]);
  const more = await changed(file, edits, { onlyAsked: false });
  expect(fills(more.file)[3]).toBe("D9EAD3");
});

test("a table of contents stays as it is, and is told of, unless what suits a reader is asked for too", async () => {
  const entry = (runs: string): string => para(runs, { props: '<w:pStyle w:val="TOC1"/>' });
  const [begin = "", end = ""] = field('TOC \\o "1-3" \\h \\z \\u', "@").split(run("@"));
  const file = word(
    entry(`${begin}${run("Loft")}`) +
      entry(`${run("Beam")}${end}`) +
      para(run("Loft"), { props: HEADING }) +
      para(run("The loft is swept.")) +
      para(run("Beam"), { props: HEADING }) +
      para(run("The beam is tarred.")),
  );
  const edits = [{ line: await named(file, "# Beam"), text: "# Beam and gate" }];
  const asked = await changed(file, edits);
  expect(asked.changes).toHaveLength(1);
  expect(asked.notes.map((n) => n.code)).toEqual(["contents_left"]);
  const more = await changed(file, edits, { onlyAsked: false });
  expect(more.changes.filter((c) => c.followed === true).map((c) => c.now)).toEqual([expect.stringContaining("Beam and gate")]);
  expect(more.changes.filter((c) => c.edit === 0)).toHaveLength(1);
  expect(more.notes.map((n) => n.code)).toEqual([]);
});

test("a changed file's signature is told to hold no more", async () => {
  const origin = "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin";
  const file = word(para(run("The loft is swept weekly.")), { rels: `<Relationship Id="rIdSigned" Type="${origin}" Target="_xmlsignatures/origin.sigs"/>` });
  const line = await named(file, "loft");
  const code = async (text: string): Promise<string[]> => (await changed(file, [{ line, text }])).notes.map((n) => n.code);
  expect(await code("The loft is swept daily.")).toEqual(["signature_broken"]);
  expect(await code("The loft is swept weekly.")).toEqual(["nothing_to_change"]);
});

test("calls run at once in one process, each on its own file and under its own name", async () => {
  const [sweep, letting] = [await named(rules, "swept"), await named(clauses, "berth may")];
  const jobs = ["Ann Teal", "Karl Wren", "Per Strand"].flatMap((author) => [
    changed(rules, [{ line: sweep, text: `Swept by ${author}.` }], { author, tracked: true }),
    changed(clauses, [{ remove: letting }], { author, tracked: true }),
  ]);
  const done = await Promise.all(jobs);
  done.forEach((r, k) => {
    const author = ["Ann Teal", "Karl Wren", "Per Strand"][k >> 1];
    const names = new Set([...partOf(r.file).matchAll(/w:author="([^"]*)"/gu)].map((m) => m[1]));
    expect([...names]).toEqual([author]);
  });
});

test("words changed by the text that read gave leave the look of the item's number, also for the author whose tracked change it is", async () => {
  const look = '<w:rPr><w:sz w:val="36"/><w:rPrChange w:id="901" w:author="Ann Teal" w:date="2026-01-02T03:04:05Z"><w:rPr/></w:rPrChange></w:rPr>';
  const file = word(para(run("The gate is shut by noon.")) + para(run("The keeper pays the rent."), { props: `${ITEM}${look}` }));
  const [, item] = await linesOf(file);
  for (const tracked of [false, true]) {
    const r = await changed(file, [{ line: item?.line ?? "", text: item?.text.replace("rent", "dues") ?? "" }], { tracked });
    expect(partOf(r.file)).toContain(look);
    expect(r.changes).toMatchObject([{ kind: "text", was: item?.text, now: item?.text.replace("rent", "dues") }]);
  }
});

test("a call that tracks nothing needs no name, but for a comment", async () => {
  const [sweep, gate] = [await named(rules, "swept"), await named(rules, "gate")];
  const NOBODY = { author: "", tracked: false };
  const r = await changed(rules, [{ line: sweep, text: "The loft is swept daily." }, { remove: gate }], NOBODY);
  expect(partOf(r.file)).not.toContain("w:author");
  expect((await texts(r.file)).filter((t) => /swept|gate/u.test(t))).toEqual(["The loft is swept daily."]);
  expect(await change(rules, [{ remove: gate }, { comment: sweep, text: "Since when?" }], NOBODY)).toMatchObject({ refused: [{ edit: 1, code: "author_missing" }] });
});

test("another format is refused, and no edit is looked at", async () => {
  expect(await change(new TextEncoder().encode("The beam."), [{ remove: "a1b2c3" }], BY)).toMatchObject({ ok: false, refused: [{ edit: null, code: "format_not_served" }] });
});
