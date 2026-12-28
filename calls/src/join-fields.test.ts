// A form that two people fill in: what each field holds comes whole, is found again, and is never lost unsaid.
import { expect, test } from "vitest";
import { join, type JoinOptions, type Versions, type WordJoined } from "./index.ts";
import { laidOut } from "./compare/compare.ts";
import { lostValue } from "./join/counted.ts";
import { changed, compared, linesOf, NOW, texts } from "./testing/calls.ts";
import { choices, control, dated, older, para, partOf, run, table, textBox, tick, word } from "./testing/word.ts";

async function joined(v: Versions, more: Partial<JoinOptions> = {}): Promise<WordJoined> {
  const r = await join(v, { author: "Dana Reed", date: NOW, tracked: false, ...more });
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  if (r.format !== "word") throw new Error(`joined as a ${r.format}`);
  return r;
}
const values = async (file: Uint8Array): Promise<unknown[]> => (await linesOf(file)).flatMap((l) => l.fields.map((f) => f.value));
const line = (...runs: readonly string[]): string => para(runs.map((r) => (r.startsWith("<") ? r : run(r))).join(""));
const doc = (...paras: readonly string[]): Uint8Array => word([line("The garden is open."), ...paras, line("The gate is shut at dusk.")].join(""));

const box = (on: boolean, name = "Swept"): string => older(name, "FORMCHECKBOX", `<w:checkBox><w:sizeAuto/><w:default w:val="0"/>${on ? "<w:checked/>" : ""}</w:checkBox>`, "");
const oldList = (at: number): string => older("Bed", "FORMDROPDOWN", `<w:ddList>${at > 0 ? `<w:result w:val="${at}"/>` : ""}<w:listEntry w:val="Tulip"/><w:listEntry w:val="Rose"/><w:listEntry w:val="Iris"/></w:ddList>`, "");
const typed = (name: string, words: string): string => older(name, "FORMTEXT", "<w:textInput/>", words);
const bed = (name: string): string => control(1, run(name), { title: "Bed", kind: choices("Tulip", "Rose", "Iris") });

test("a tick in an older box and a pick in an older list come over, and a tracked join says that Word tracks neither", async () => {
  const [base, theirs] = [doc(line("Swept: ", box(false)), line("Bed: ", oldList(0))), doc(line("Swept: ", box(true)), line("Bed: ", oldList(1)))];
  const now = doc(line("Paths swept: ", box(false)), line("Bed: ", oldList(0)));
  const r = await joined({ base, theirs, now });
  expect(await values(r.file)).toEqual([true, "Rose"]);
  expect((await texts(r.file))[1]).toBe("Paths swept: ⟦check box ☒⟧");
  expect(r.changes).toHaveLength(2);
  const marked = await joined({ base, theirs, now }, { tracked: true });
  expect(await values(marked.file)).toEqual([true, "Rose"]);
  expect(marked.notes).toMatchObject([{ code: "not_tracked", said: expect.stringContaining("a tick or the choice of an older list") }]);
});

test("what a control holds comes with all that says so, tracked in the one control that was there", async () => {
  const day = (shown: string, full: string): string => control(2, run(shown), { title: "Day", kind: dated("d MMMM yyyy", "en-GB", full) });
  const form = (a: string, b: string, c: string, d: string): Uint8Array => doc(line("Bed ", a, " on ", b, " by ", c, " done ", d));
  const base = form(bed("Tulip"), day("2 March 2027", "2027-03-02T00:00:00Z"), control(3, run("Click here"), { title: "Who", hint: true }), control(4, run("☐"), { title: "Done", kind: tick(false) }));
  const given = [{ field: "fld:1", value: "Rose" }, { field: "fld:2", value: "2027-04-05" }, { field: "fld:3", value: "Ben" }, { field: "fld:4", value: true }];
  const theirs = (await changed(base, given, { tracked: false })).file;
  for (const tracked of [false, true]) {
    const r = await joined({ base, theirs, now: base }, { tracked });
    expect((await linesOf(r.file))[1]?.fields).toMatchObject([{ id: "fld:1", value: "Rose" }, { id: "fld:2", value: "5 April 2027", day: "2027-04-05" }, { id: "fld:3", value: "Ben", hint: null }, { id: "fld:4", value: true }]);
    expect(partOf(r.file).match(/<w:sdt>/gu)).toHaveLength(4);
    const back = await joined({ base: r.file, theirs: base, now: r.file });
    expect((await compared(base, back.file)).changes).toEqual([]);
  }
});

test("a control that somebody emptied stays in the file, and takes words again", async () => {
  const who = (words: string): string => control(1, run(words), { title: "Who" });
  const base = doc(line("Swept by ", who("Ada"), " today."));
  const theirs = (await changed(base, [{ field: "fld:1", value: "" }], { tracked: false })).file;
  const r = await joined({ base, theirs, now: doc(line("Swept by ", who("Ada"), " on Friday.")) });
  expect(await texts(r.file)).toContain('Swept by ⟦control ""⟧ on Friday.');
  expect(await values((await joined({ base: theirs, theirs: base, now: theirs })).file)).toEqual(["Ada"]);
});

test("two values for one field are one clash on its line, and never half of each", async () => {
  const day = (shown: string, full: string): string => control(2, para(run(shown)), { title: "Day", kind: dated("d MMMM yyyy", "en-GB", full) });
  const [base, theirs, now] = [day("2 March 2027", "2027-03-02T00:00:00Z"), day("5 March 2028", "2028-03-05T00:00:00Z"), day("9 March 2027", "2027-03-09T00:00:00Z")].map((d) => doc(d, line("Swept: ", box(false)))) as [Uint8Array, Uint8Array, Uint8Array];
  for (const [prefer, stands] of [["now", "9 March 2027"], ["theirs", "5 March 2028"]] as const) {
    const r = await joined({ base, theirs, now }, { prefer });
    expect(await values(r.file)).toEqual([stands, false]);
    expect(r.clashes).toMatchObject([{ base: expect.stringContaining("2 March 2027"), theirs: expect.stringContaining("5 March 2028"), now: expect.stringContaining("9 March 2027"), stands: prefer }]);
  }
});

test("two answers side by side in one line both go in", async () => {
  const form = (name: string, day: string): Uint8Array => doc(line("Name: ", typed("Name", name), " Day: ", typed("Day", day)));
  const r = await joined({ base: form("", ""), theirs: form("Ada Finch", ""), now: form("", "Friday") }, { tracked: true });
  expect(await values(r.file)).toEqual(["Ada Finch", "Friday"]);
  expect(r.clashes).toEqual([]);
  expect(partOf(r.file).match(/<w:ffData>/gu)).toHaveLength(2);
});

test("a line or a control that one side took out while the other filled it in is a clash", async () => {
  const [open, ticked, gone] = [doc(line("Swept: ", box(false))), doc(line("Swept: ", box(true))), doc()];
  for (const [theirs, now] of [[gone, ticked], [ticked, gone]] as const) {
    const r = await joined({ base: open, theirs, now });
    expect(await values(r.file)).toEqual([true]);
    expect(r.clashes).toHaveLength(1);
  }
  const plant = (what: string): Uint8Array => doc(line("Plant ", what, " by the gate"));
  const r = await joined({ base: plant(bed("Tulip")), theirs: plant(bed("Rose")), now: plant("nothing") });
  expect(r.clashes).toMatchObject([{ stands: "now" }]);
});

test("each box of a long form that anybody ticked is ticked, and is told on its own line", async () => {
  const form = (...ticks: readonly number[]): Uint8Array => doc(...Array.from({ length: 12 }, (_, k) => line(box(ticks.includes(k), ""), k % 2 === 0 ? " Yes" : " No")), table([["Beds", "Paths"], ["dug", "swept"]]));
  const theirs = form(1, 4, 5, 9);
  expect((await compared(form(), theirs)).changes.map((c) => [c.kind, c.now])).toEqual([1, 4, 5, 9].map((k) => ["text", `⟦check box ☒⟧ ${k % 2 === 0 ? "Yes" : "No"}`]));
  const r = await joined({ base: form(), theirs, now: form(0, 6) });
  expect(await values(r.file)).toEqual((await values(form(0, 1, 4, 5, 6, 9))));
  expect(r.clashes).toEqual([]);
});

test("two people write in one text box, and a clash and a change asked for alone are its own", async () => {
  const sign = (before: string, first: string, second: string): Uint8Array => doc(line(before, textBox(line(first) + line(second))));
  const base = sign("Sign: ", "Beds are dug in March.", "Paths are swept on Friday.");
  const theirs = sign("New sign: ", "Beds are dug in April.", "Paths are swept on Friday.");
  const both = await joined({ base, theirs, now: sign("Sign: ", "Beds are dug in March.", "Paths are swept on Monday.") });
  expect((await texts(both.file)).slice(1, 3)).toEqual(["New sign: ", '⟦text box: "Beds are dug in April." · "Paths are swept on Monday."⟧']);
  const met = await joined({ base, theirs, now: sign("Sign: ", "Beds are dug in May.", "Paths are swept on Friday.") });
  expect(met.clashes).toMatchObject([{ now: '⟦text box: "Beds are dug in May." · "Paths are swept on Friday."⟧', stands: "now" }]);
  const only = (await compared(base, theirs)).changes.filter((c) => c.now?.includes("April")).map((c) => c.id);
  expect((await texts((await joined({ base, theirs, now: base }, { only })).file)).slice(1, 3)).toEqual(["Sign: ", '⟦text box: "Beds are dug in April." · "Paths are swept on Friday."⟧']);
});

test("the data that a field is tied to comes with its words", async () => {
  const tied = '<w:dataBinding w:prefixMappings="xmlns:c=\'http://schemas.openxmlformats.org/package/2006/metadata/core-properties\' xmlns:d=\'http://purl.org/dc/elements/1.1/\'" w:xpath="/c:coreProperties[1]/d:title[1]" w:storeItemID="{6C3C8BC8-F283-45AE-878A-BAB7291924A1}"/>';
  const base = doc(line("Lease of ", control(1, run("the garden"), { title: "Title", props: tied }), "."));
  const theirs = (await changed(base, [{ field: "fld:1", value: "the orchard" }], { tracked: false })).file;
  const r = await joined({ base, theirs, now: base });
  expect((await linesOf(r.file))[1]?.fields).toMatchObject([{ value: "the orchard" }]);
  expect(partOf(r.file, "/docProps/core.xml")).toContain("the orchard");
});

test("a paragraph's end that waits in theirs as a tracked change keeps whose it is", async () => {
  const mark = '<w:rPr><w:ins w:id="7" w:author="Ada Finch" w:date="2027-01-05T09:00:00Z"/></w:rPr>';
  const [first, second] = ["The beds are dug in March", " and the paths are swept on Friday."];
  const r = await joined({ base: doc(line(first + second)), theirs: doc(para(run(first), { props: mark }), line(second)), now: doc(line("The beds are dug in May and the paths are swept on Friday.")) }, { prefer: "theirs", tracked: true });
  expect(partOf(r.file)).toMatch(/<w:pPr><w:rPr><w:ins [^>]*w:author="Ada Finch"/u);
});

test("a value that neither side gave a field is seen, however the join was made", async () => {
  const lay = async (file: Uint8Array) => {
    const l = await laidOut(file);
    if (!l.ok) throw new Error(l.refused.said);
    return l.layout;
  };
  const [open, ticked] = [await lay(doc(line("Swept: ", box(false)))), await lay(doc(line("Swept: ", box(true))))];
  expect(lostValue(open, ticked, open, open, { whole: true, met: new Set() })).toMatchObject({ id: "fld:Swept", value: false });
  expect(lostValue(open, open, open, ticked, { whole: true, met: new Set() })).toMatchObject({ value: true });
  expect(lostValue(open, ticked, open, ticked, { whole: true, met: new Set() })).toBeNull();
  expect(lostValue(open, ticked, open, open, { whole: true, met: new Set(open.lines) })).toBeNull();
});

test("a line is known by the fields in it, whatever somebody filled in and wherever it went", async () => {
  const yesNo = (first: boolean, a: number): string => line(control(a, run(first ? "☒" : "☐"), { kind: tick(first) }), " Yes ", control(a + 1, run(first ? "☐" : "☒"), { kind: tick(!first) }), " No");
  const base = doc(yesNo(false, 11), yesNo(true, 21));
  const theirs = doc(yesNo(true, 11), yesNo(false, 21));
  expect((await compared(base, theirs)).changes.map((c) => c.kind)).toEqual(["text", "text"]);
  const r = await joined({ base, theirs, now: base });
  expect((await linesOf(r.file)).flatMap((l) => l.fields.map((f) => [f.id, f.value]))).toEqual([["fld:11", true], ["fld:12", false], ["fld:21", false], ["fld:22", true]]);
  // One side took the line out, the other moved it and filled it in.
  const who = (words: string): string => line("Swept by ", control(31, run(words), { title: "Who" }));
  const met = await joined({ base: doc(who("Ada"), line("Beds are dug in March."), line("Paths are swept in May.")), theirs: doc(line("Beds are dug in March."), line("Paths are swept in May.")), now: doc(line("Beds are dug in March."), line("Paths are swept in May."), who("Ben")) });
  expect(await values(met.file)).toEqual(["Ben"]);
  expect(met.clashes).toHaveLength(1);
});

test("two fields for words side by side are two places, and one long answer takes the words of both", async () => {
  const named = (first: string, last: string): Uint8Array => doc(line("Name: ", control(1, run(first), { title: "First" }), " ", control(2, run(last), { title: "Last" })));
  const both = await joined({ base: named("Ada", "Finch"), theirs: named("Ben", "Finch"), now: named("Ada", "Moss") });
  expect([await values(both.file), both.clashes]).toEqual([["Ben", "Moss"], []]);
  const over = await joined({ base: named("Ada", "Finch"), theirs: named("Ben Karl", "Moss Berg"), now: named("Ada", "Finch") }, { tracked: true });
  expect(await values(over.file)).toEqual(["Ben Karl", "Moss Berg"]);
  expect(partOf(over.file).match(/<w:sdt>/gu)).toHaveLength(2);
  const long = (a: string, b: string): Uint8Array => doc(line(control(1, run(`The ${a} beds by the old north wall are dug and raked each year in ${b}.`), { title: "Answer" })));
  expect(await values((await joined({ base: long("rose", "March"), theirs: long("iris", "March"), now: long("rose", "April") })).file)).toEqual(["The iris beds by the old north wall are dug and raked each year in April."]);
});

test("a field that comes has the name it had, and one that is there keeps its own", async () => {
  const who = (id: number, words: string): string => line("Swept by ", control(id, run(words), { title: "Who" }));
  const base = doc(who(1, "Ada"));
  const r = await joined({ base, theirs: doc(who(1, "Ada"), who(7, "Ben")), now: base });
  expect((await linesOf(r.file)).flatMap((l) => l.fields.map((f) => [f.id, f.value]))).toEqual([["fld:1", "Ada"], ["fld:7", "Ben"]]);
});

test("a change of a field asked for alone comes where its control stands round the paragraph", async () => {
  const [base, theirs] = ["Tulip", "Rose"].map((x) => doc(control(1, para(run(x)), { title: "Bed", kind: choices("Tulip", "Rose", "Iris") }))) as [Uint8Array, Uint8Array];
  const only = (await compared(base, theirs)).changes.map((c) => c.id);
  expect(await values((await joined({ base, theirs, now: base }, { only })).file)).toEqual(["Rose"]);
});

test("a control is one whether it stands round its paragraph or in it, as some programs write it", async () => {
  const at = (inside: boolean, words: string): Uint8Array => doc(inside ? para(control(1, run(words), { title: "Who" })) : control(1, para(run(words)), { title: "Who" }));
  for (const [theirs, now] of [[at(true, "Ben"), at(false, "Ada")], [at(false, "Ben"), at(true, "Ada")], [at(true, "Ada"), at(false, "Ben")]] as const) {
    const r = await joined({ base: at(false, "Ada"), theirs, now });
    expect(await values(r.file)).toEqual(["Ben"]);
    expect(partOf(r.file).match(/<w:sdt>/gu)).toHaveLength(1);
  }
});

test("a short line with a field in it is found again when somebody pressed Enter before it or Backspace", async () => {
  const [apart, one] = [(on: boolean): Uint8Array => doc(line("The beds are dug by all who live here."), line(box(on), " done")), (on: boolean): Uint8Array => doc(line("The beds are dug by all who live here.", box(on), " done"))];
  for (const [base, theirs, now] of [[apart(false), apart(true), one(false)], [one(false), one(true), apart(false)]] as const) {
    const r = await joined({ base, theirs, now });
    expect(await values(r.file)).toEqual([true]);
    expect(r.clashes).toEqual([]);
  }
});

test("a table that both moved is one table, and a row that one took out stands where the other filled it in", async () => {
  const beds = (...rows: readonly string[]): string => table([["Bed", "What"], ["North", "x1"], ["South", "x2"]].slice(0, rows.length + 1)).replace(/<w:r>(?:(?!<w:r>).)*?x(\d)<\/w:t><\/w:r>/gu, (_, k: string) => control(Number(k), run(rows[Number(k) - 1] ?? ""), { title: `Bed ${k}`, kind: choices("Tulip", "Rose", "Iris") }));
  const [a, b, c] = [line("The beds are dug in March."), line("The paths are swept in May."), line("The hedge is cut in June.")];
  const r = await joined({ base: doc(a, b, beds("Rose", "Rose"), c), theirs: doc(a, beds("Iris"), b, c), now: doc(beds("Rose", "Tulip"), a, b, c) });
  expect(await values(r.file)).toEqual(["Iris", "Tulip"]);
  expect(r.clashes).toMatchObject([{ theirs: null, now: expect.stringContaining("Tulip"), stands: "now" }]);
});
