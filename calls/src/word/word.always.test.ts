// What holds for a Word file at every change of the program: it is opened, changed in the usual ways and saved, and
// everything else in it stays, byte for byte; and the calls keep their shape.
import { expect, it } from "vitest";
import { change, compare, join, read } from "../index.ts";
import { BY, changed, linesOf, named, reading, refused, texts } from "../testing/calls.ts";
import { commented, control, field, HEADING, ITEM, link, marked, noteMark, para, partOf, picture, run, table, textBox, word } from "../testing/word.ts";
import { differing, p, saved, under, written } from "../testing/word-folder.ts";

const DOC = "/word/document.xml";
/** A file with one of all that a letter or a report has, and parts that no edit below names. */
const quay = (): Uint8Array =>
  word(
    p("Quay rules", HEADING) +
      para(run("The quay is swept ") + commented(4, run("weekly")) + run(".") + noteMark(5)) +
      p("Dues are paid monthly.", ITEM) +
      para(marked("_Ref1", 1, run("A berth may not be let.")), { props: ITEM }) +
      para(run("A breach of rule ") + field("REF _Ref1 \\r \\h", "2") + run(" ends it; see ") + link("rIdL", run("the list")) + run(".")) +
      table([["Berth", "Length"], ["Tern", "9 m"], ["Wren", "7 m"]]) +
      para(run("Keeper: ") + control(31, run("Ann Teal"), { title: "Keeper" })) +
      para(picture) +
      para(run("The plan.") + textBox(p("Mind the step."))) +
      p("The gate is shut at dusk."),
    { header: p("Heron Rowers"), comments: { 4: "Is this enough?" }, footnotes: { 5: "Since 2019." }, image: "<svg/>", links: { rIdL: "https://example.org/list" }, data: { id: "{11111111-2222-3333-4444-555555555555}", xml: '<berths xmlns="urn:berths"><berth  n="4"/></berths>' } },
  );
const paras = (xml: string): string[] => xml.match(/<w:p[ >](?:(?!<w:p[ >]).)*?<\/w:p>/gsu) ?? [];

it("a file laid out and saved with nothing changed is the same file", async () => {
  const s = await saved(quay(), (ls) => ls);
  expect([s.report.outcome, s.problems, Buffer.from(s.file).equals(quay())]).toEqual(["applied", [], true]);
});

it("words, an item, a cell, a new line and one taken out are saved, and every other part and paragraph stays byte for byte", async () => {
  const s = await saved(quay(), (ls) => written(["swept ", "swept and washed "], ["9 m", "11 m"])(under("Dues", "- Boats are tied up.")(ls)).filter((l) => !l.includes("dusk")));
  expect([s.outcome, s.problems]).toEqual(["applied", []]);
  expect(s.lines.filter((l) => /washed|tied|let|11 m|dusk|breach/u.test(l))).toEqual([expect.stringContaining("swept and washed "), "- ⟨2.⟩ Boats are tied up.", "- ⟨3.⟩ A berth may not be let.", expect.stringContaining('"3"'), "| Tern | 11 m |"]);
  expect(differing(quay(), s.file)).toEqual([DOC]);
  const [was, now] = [paras(partOf(quay())), new Set(paras(s.xml()))];
  expect(was.filter((x) => !now.has(x)).map((x) => /swept|breach|9 m|dusk/u.exec(x)?.[0])).toEqual(["swept", "breach", "9 m", "dusk"]);
});

it("the same edits tracked stand in the file by their author, and rejected they leave each line as it was", async () => {
  const edits = async (file: Uint8Array) => [{ line: await named(file, "Dues"), text: "Dues are paid weekly." }, { after: await named(file, "Tern"), text: "| Gull | 6 m |" }, { remove: await named(file, "dusk") }, { after: await named(file, "Keeper"), text: "Signed on the quay." }];
  const done = await changed(quay(), await edits(quay()), { tracked: true });
  expect(differing(quay(), done.file)).toEqual([DOC]);
  expect(new Set(partOf(done.file).match(/(?<=<w:(?:ins|del) [^>]*w:author=")[^"]*/gu))).toEqual(new Set(["Ann Teal"]));
  const back = await changed(done.file, done.changes.flatMap((c) => (c.pending === null || c.pending === undefined ? [] : [{ reject: c.pending }])));
  expect(await texts(back.file)).toEqual(await texts(quay()));
});

it("the calls give what they gave: the names of an answer, of a line, of the facts and of a change, and a refusal with its code", async () => {
  const keys = (v: object | undefined | null): string => Object.keys(v ?? {}).sort().join(" ");
  const r = await reading(quay());
  const [with4, table1] = [r.lines.find((l) => l.comments.length > 0), r.lines.find((l) => l.text.includes("⟦table"))];
  expect([keys(r), keys(r.facts), keys(r.facts.sections[0])]).toEqual(["facts format lines ok", "language locked macros places repeats sections signed styles tracks", "columns heads height line margins numbersFrom start width"]);
  expect([...new Set(r.lines.map(keys))]).toEqual(["at charts comments fields line para part partName pending pictures style text"]);
  expect([keys(with4?.comments[0]), keys(r.lines.flatMap((l) => l.fields)[0]), keys(r.lines.flatMap((l) => l.pictures)[0]), table1?.style]).toEqual(["answers author date id on settled text", "hint id kind name open tag value", "alt floating height id kind width", null]);
  const done = await changed(quay(), [{ line: await named(quay(), "dusk"), text: "The gate is shut at nine." }], { tracked: true });
  expect([keys(done), keys(done.changes[0])]).toEqual(["changes file format notes ok refused renamed", "at edit id kind line now oldAt oldLine oldPara oldPartName para part partName pending revisions was"]);
  expect([keys(await compare(quay(), done.file)), keys(await join({ base: quay(), theirs: done.file, now: quay() }, BY))]).toEqual(["changes format notes ok renamed", "changes clashes differs file format notes ok renamed"]);
  expect(await refused(quay(), [{ line: "zzzzzz", text: "x" }])).toEqual({ ok: false, refused: [{ edit: 0, code: "line_unknown", said: expect.any(String) as string }] });
  expect(await read(quay().slice(0, 60))).toEqual({ ok: false, refused: [{ edit: null, code: "file_unreadable", said: expect.any(String) as string }] });
});

it("every kind of edit of a text is taken in one call", async () => {
  const at = async (words: string): Promise<string> => named(quay(), words);
  const r = await change(quay(), [
    { line: await at("Quay rules"), text: "# Quay and berth rules" },
    { after: await at("Dues"), text: "- Boats are tied up." },
    { remove: await at("dusk") },
    { find: "swept", text: "washed" },
    { move: await at("The plan"), after: await at("Keeper") },
    { comment: await at("Tern"), text: "Since when?" },
    { answer: "cmt:4", text: "It is." },
    { columnAfter: await at("⟦table"), column: 2, values: ["Dues", "90", "70"] },
    { field: "fld:31", value: "Karl Wren" },
    { picture: (await linesOf(quay())).flatMap((l) => l.pictures)[0]?.id ?? "", width: 100 },
  ], BY);
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  expect((await texts(r.file)).filter((t) => /Quay|washed|tied|Dues|90 \||Karl|plan|dusk/u.test(t)).map((t) => t.replace(/⟨\d+\.⟩ /u, ""))).toEqual([
    ...["# Quay and berth rules", "The quay is washed weekly.[^1]", "- Dues are paid monthly.", "- Boats are tied up."],
    ...["| Berth | Length | Dues |", "| Tern | 9 m | 90 |", 'Keeper: ⟦control "Karl Wren"⟧', "The plan."],
  ]);
  expect((await linesOf(r.file)).flatMap((l) => l.comments).map((c) => [c.text, c.answers.length])).toEqual([["Is this enough?", 1], ["Since when?", 0]]);
});
