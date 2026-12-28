// Pending changes decided by their ids: those around a link or a control, a move, and those a call made before.
import { expect, test } from "vitest";
import type { Edit } from "./index.ts";
import { changed, decided, linesOf, named, pendingIn, texts } from "./testing/calls.ts";
import { commented, field, ITEM, link, marked, noteMark, para, partOf, run, SECTION_END, table, tracked, word } from "./testing/word.ts";

const BY_TOVE = 'w:author="Tove Berg" w:date="2027-03-02T09:00:00Z"';
const links = { rId20: "https://alder.example/rules" };

test("a colleague's pending link or form field is accepted and rejected by its id", async () => {
  const control = (runs: string): string => `<w:sdt><w:sdtPr><w:id w:val="78"/><w:text/></w:sdtPr><w:sdtContent>${runs}</w:sdtContent></w:sdt>`;
  const put = (runs: string): string => `<w:ins w:id="11" ${BY_TOVE}>${runs}</w:ins>`;
  const pending: readonly (readonly [string, string, string])[] = [
    [put(field('HYPERLINK "https://alder.example/rules"', "the rules")), "[the rules](https://alder.example/rules)", ""],
    [link("rId20", put(run("the rules"))), "[the rules](https://alder.example/rules)", ""],
    [link("rId20", tracked("del", 11, "the rules")), "", "[the rules](https://alder.example/rules)"],
    [control(tracked("ins", 11, "the rules")), '⟦control: "the rules"⟧', ""],
  ];
  for (const [runs, accepted, rejected] of pending) {
    const file = word(para(run("See ") + runs + run(" first.")) + para(run("The gate is shut.")), { links });
    const [first] = await linesOf(file);
    expect(first?.pending.map((p) => p.id)).toEqual(["11"]);
    for (const [how, now] of [["accept", accepted], ["reject", rejected]] as const) {
      const [line] = await linesOf(await decided(file, how));
      expect(line?.pending).toEqual([]);
      expect(line?.text.replace(/⟦control[^⟧]*⟧/u, (c) => (c.includes("the rules") ? '⟦control: "the rules"⟧' : ""))).toBe(`See ${now} first.`);
    }
  }
});

const LINKED: Readonly<Record<string, string>> = {
  "a link": link("rId20", run("the rules")),
  "a link's field": field('HYPERLINK "https://alder.example/rules"', "the rules"),
  "a link's simple field": `<w:fldSimple w:instr=' HYPERLINK "https://alder.example/rules" '>${run("the rules")}</w:fldSimple>`,
};
test.each(Object.entries(LINKED))("%s whose words a tracked edit writes over comes back with them", async (_, runs) => {
  const file = word(para(run("Rowers follow ") + runs + run(" at all times.")) + para(run("The gate is shut.")), { links });
  const before = await texts(file);
  expect(before[0]).toBe("Rowers follow [the rules](https://alder.example/rules) at all times.");
  const line = await named(file, "Rowers");
  for (const text of ["Rowers meet at all times.", "Rowers follow at all times.", "Nobody rows after dusk."]) {
    const r = await changed(file, [{ line, text }], { tracked: true });
    expect(r.notes).toEqual([]);
    expect(await texts(await decided(r.file, "reject"))).toEqual(before);
    expect(await texts(await decided(r.file, "accept"))).toEqual([text, "The gate is shut."]);
  }
});

test("the last line stays a line of its own where the first change rejected of a table put in after it is the new break", async () => {
  const file = word(para(run("The quay.")) + para(run("End.")));
  let { file: left } = await changed(file, [{ after: await named(file, "End."), text: "| a | b |" }], { tracked: true });
  for (let k = 0; k < 20; k++) {
    const [id] = await pendingIn(left);
    if (id !== undefined) ({ file: left } = await changed(left, [{ reject: id }]));
  }
  expect((await texts(left)).slice(0, 2)).toEqual(["The quay.", "End."]);
});

const clauses = word(
  para(run("Dues are paid monthly."), { props: ITEM }) +
    para(marked("_Ref1", 1, run("A berth may not be let.")), { props: ITEM }) +
    para(run("A breach of clause ") + field("REF _Ref1 \\r \\h", "2") + run(" ends the licence.")),
);

test("a reference has no pending change once its author takes back what moved its number", async () => {
  const more = await changed(clauses, [{ after: await named(clauses, "Dues"), text: "- The club keeps a list." }], { tracked: true });
  const [, , , breach] = await linesOf(more.file);
  expect([breach?.text, breach?.pending.map((p) => [p.kind, p.text])]).toEqual([
    'A breach of clause ⟦field REF: "3"⟧ ends the licence.',
    [["deletion", "2"], ["insertion", "3"]],
  ]);
  const back = await changed(more.file, [{ remove: await named(more.file, "keeps a list") }], { tracked: true });
  expect((await linesOf(back.file)).map((l) => [l.text, l.pending.length])).toEqual((await texts(clauses)).map((t) => [t, 0]));
});

test("a number that a second author moves back leaves no empty insertion in the first one's name", async () => {
  const more = await changed(clauses, [{ after: await named(clauses, "Dues"), text: "- The club keeps a list." }], { tracked: true });
  const edits: Edit[] = [{ remove: await named(more.file, "keeps a list") }];
  const { file } = await changed(more.file, edits, { tracked: true, author: "Karl Wren" });
  const breach = (await linesOf(file)).at(-1);
  expect(breach?.pending.filter((p) => p.text === "")).toEqual([]);
  expect(breach?.text).toBe('A breach of clause ⟦field REF: "2"⟧ ends the licence.');
});

test("a paragraph struck right after a section break is accepted and rejected as any other", async () => {
  const file = word(para(run("Rules")) + SECTION_END + para(run("Boats")) + para(run("Ropes")));
  const { file: pending } = await changed(file, [{ remove: await named(file, "Boats") }], { tracked: true });
  const words = async (f: Uint8Array): Promise<string[]> => (await texts(f)).filter((t) => !t.includes("section break"));
  expect(await words(await decided(pending, "accept"))).toEqual(["Rules", "Ropes"]);
  expect(await words(await decided(pending, "reject"))).toEqual(["Rules", "Boats", "Ropes"]);
});

test("a moved line is one change, whose id takes the move back", async () => {
  const file = word(["The oars are oiled.", "The keys hang inside.", "The skiff is dried.", "The gate is shut."].map((t) => para(run(t))).join(""));
  const moved = await changed(
    file,
    [{ remove: await named(file, "oars") }, { after: await named(file, "skiff"), text: "The oars are oiled." }],
    { tracked: true },
  );
  expect(moved.changes.map((c) => c.kind)).toEqual(["moved"]);
  expect(await texts((await changed(moved.file, [{ reject: moved.changes[0]?.pending ?? "" }])).file)).toEqual(await texts(file));
});

test("a table's own line, where the whole table is put in or taken out, has an id that takes it all back", async () => {
  const file = word(para(run("The gig is hired.")) + table([["Boat", "Berth"], ["Tern", "9"]]) + para(run("The gate is shut.")) + para(run("The keys come back.")));
  const edits: readonly Edit[] = [
    { remove: await named(file, "⟦table") },
    { after: await named(file, "gate"), text: "| Oar | Rack |\n| Long | 2 |" },
  ];
  for (const e of edits) {
    const r = await changed(file, [e], { tracked: true });
    const own = r.changes.find((c) => (c.was ?? c.now)?.includes("⟦table"));
    expect(own?.revisions.length).toBeGreaterThan(5);
    const back = await changed(r.file, [{ reject: own?.pending ?? "" }]);
    expect((await texts(back.file)).filter((t) => t !== "")).toEqual(await texts(file));
  }
});

test("one change decided twice alike is decided once, and two ways is refused", async () => {
  const file = word(para(run("The barge is ") + tracked("ins", 5, "not ") + run("let.")));
  const r = await changed(file, [{ accept: "5" }, { accept: "5" }]);
  expect(await texts(r.file)).toEqual(["The barge is not let."]);
  await expect(changed(file, [{ accept: "5" }, { reject: "5" }])).rejects.toThrow("change_named_twice");
});

test("a tracked removal of a form's paragraph is on the control's line, with an id that takes it back", async () => {
  const control = `<w:sdt><w:sdtPr><w:alias w:val="Rower"/><w:id w:val="77"/></w:sdtPr><w:sdtContent>${para(run("The rower signs here."))}</w:sdtContent></w:sdt>`;
  const file = word(para(run("The gig is hired.")) + control + para(run("The keys come back.")));
  const { changes, file: now } = await changed(file, [{ remove: await named(file, "signs here") }], { tracked: true });
  expect(changes).toHaveLength(1);
  expect(changes[0]?.revisions).not.toEqual([]);
  expect(await texts((await changed(now, [{ reject: changes[0]?.pending ?? "" }])).file)).toEqual(await texts(file));
  expect(partOf(now)).toContain("<w:delText");
});

test("words put into a colleague's insertion have ids of their own alone, though that insertion is cut in two", async () => {
  const theirs = tracked("ins", 11, "the rules by the gate").replace("2027-03-02", "2027-02-26");
  const file = word(para(run("See ") + theirs + run(" first.")) + para(run("The gate is shut.")));
  const r = await changed(file, [{ line: await named(file, "See"), text: "See the oars by the gate first." }], { tracked: true });
  const [change] = r.changes;
  expect(await texts((await changed(r.file, [{ reject: change?.pending ?? "" }])).file)).toEqual(await texts(file));
  const [line] = await linesOf(r.file);
  const kept = line?.pending.filter((p) => p.author === "Tove Berg").flatMap((p) => p.id.split("+")) ?? [];
  expect(kept.length).toBeGreaterThan(1);
  expect(change?.revisions.filter((id) => kept.includes(`${id}`))).toEqual([]);
});

test("every change of a tracked call can be rejected by its id, a footnote's that goes with its line too", async () => {
  const file = word(para(run("Oars are kept dry") + commented(3, run(" in the loft") + noteMark(5)) + run(" all year.")) + para(run("The gate is shut.")), {
    comments: { 3: "Which loft?" },
    footnotes: { 5: "The one by the slip." },
  });
  const r = await changed(file, [{ remove: await named(file, "Oars") }], { tracked: true });
  expect(r.changes.length).toBe(2);
  const back = await changed(r.file, r.changes.map((c) => ({ reject: c.pending ?? "" })));
  expect(await texts(back.file)).toEqual(await texts(file));
});

test("a content control that was itself put in or struck, as a list of contents is, goes with its words or stays without a mark", async () => {
  const range = (kind: string, end: string, id: number): string => `<w:customXml${kind}Range${end} w:id="${id}"${end === "Start" ? ` ${BY_TOVE}` : ""}/>`;
  const list = (kind: "Ins" | "Del"): string => {
    const tag = kind === "Ins" ? ("ins" as const) : ("del" as const);
    const line = para(tracked(tag, 12, "Moorings"), { props: `<w:rPr><w:${tag} w:id="13" ${BY_TOVE}/></w:rPr>` });
    const inside = `${range(kind, "End", 11)}${line}${range(kind, "Start", 14)}`;
    return `${range(kind, "Start", 11)}<w:sdt><w:sdtPr><w:id w:val="78"/></w:sdtPr><w:sdtContent>${inside}</w:sdtContent></w:sdt>${range(kind, "End", 14)}`;
  };
  for (const [kind, how, stays] of [["Ins", "reject", false], ["Ins", "accept", true], ["Del", "accept", false], ["Del", "reject", true]] as const) {
    const now = partOf(await decided(word(para(run("One.")) + list(kind) + para(run("Two."))), how));
    expect([now.includes("<w:sdt>"), now.includes("Moorings"), now.includes("customXml")]).toEqual([stays, stays, false]);
  }
});
