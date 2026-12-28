// A line, a row or a table put elsewhere is one change, whatever the save writes to get there, and one decision takes a
// tracked one back.
import { expect, test } from "vitest";
import { changed, decided, linesOf, named, refused, texts } from "./testing/calls.ts";
import { commented, control, field, HEADING, ITEM, marked, noteMark, para, partOf, run, table, word } from "./testing/word.ts";
import type { Edit } from "./index.ts";

const rules = word(
  para(run("Rules"), { props: HEADING }) +
    para(commented(3, run("Boats"))) +
    para(run("Ropes"), { props: ITEM }) +
    para(marked("_Ref1", 1, run("Keys")), { props: ITEM }) +
    table([["Pier", "Depth"], ["North", "4 m"], ["South", "6 m"]]) +
    para(run("See ") + field("REF _Ref1 \\r \\h", "2") + run(".")) +
    para(run("Signed by ") + control(1, run("Bo Lind"), { title: "Name" })),
  { comments: { 3: "All of them?" } },
);
const TABLE = "[widths 150 pt, 150 pt] ⟦table · 3 rows × 2 columns · Table Grid⟧";
const [PIER, NORTH, SOUTH] = ["| Pier | Depth |", "| North | 4 m |", "| South | 6 m |"];
const SEE = '⟦field REF: "2"⟧.';
const FORM = '⟦control "Bo Lind"⟧';
const at = (words: string): Promise<string> => named(rules, words);

test("a paragraph, a row and a table go after another line, each as one change that one decision takes back", async () => {
  const cases: [Edit, string[]][] = [
    [{ move: await at("Boats"), after: await at("Signed") }, ["Rules", "Ropes", "Keys", TABLE, PIER, NORTH, SOUTH, SEE, FORM, "Boats"]],
    [{ move: await at("Pier"), after: await at("North") }, ["Rules", "Boats", "Ropes", "Keys", TABLE, NORTH, PIER, SOUTH, SEE, FORM]],
    [{ move: await at("South"), after: await at("⟦table") }, ["Rules", "Boats", "Ropes", "Keys", TABLE, SOUTH, PIER, NORTH, SEE, FORM]],
    [{ move: await at("⟦table"), after: await at("Rules") }, ["Rules", TABLE, PIER, NORTH, SOUTH, "Boats", "Ropes", "Keys", SEE, FORM]],
    [{ move: await at("Signed"), after: null }, [FORM, "Rules", "Boats", "Ropes", "Keys", TABLE, PIER, NORTH, SOUTH, SEE]],
  ];
  for (const [edit, order] of cases)
    for (const tracked of [false, true]) {
      const r = await changed(rules, [edit], { tracked });
      const lines = await linesOf(r.file);
      // Of the document's last line that goes, a tracked move leaves the emptied paragraph until it is accepted.
      expect(lines.slice(0, order.length).map((l, k) => (l.text.endsWith(order[k] ?? "?") ? order[k] : l.text))).toEqual(order);
      expect(lines.flatMap((l) => l.comments.map((c) => [l.text, c.on]))).toEqual([["Boats", "Boats"]]);
      expect(lines.flatMap((l) => l.fields.map((f) => [l.text, f.value]))).toEqual([[`Signed by ${FORM}`, "Bo Lind"]]);
      const [change, ...more] = r.changes.filter((c) => c.followed !== true);
      expect([change?.kind, change?.edit, more]).toEqual(["moved", 0, []]);
      expect(r.changes.filter((c) => c.was !== c.now)).toEqual([]);
      const now = lines.findIndex((l) => l.line === change?.line);
      expect([change?.now, change?.after]).toEqual([lines[now]?.text, lines[now - 1]?.line ?? null]);
      if (!tracked) continue;
      const back = await changed(r.file, r.changes.map((c) => ({ reject: c.pending ?? "" })));
      expect(await texts(back.file)).toEqual(await texts(rules));
    }
});

test("lines that go together keep their order, and one that is also reworded is still one change", async () => {
  const r = await changed(rules, [
    { move: await at("Boats"), after: await at("Signed") },
    { move: await at("Ropes"), after: await at("Boats") },
    { after: await at("Ropes"), text: "The end" },
    { line: await at("Boats"), text: "All boats" },
  ]);
  expect((await texts(r.file)).slice(-4)).toEqual([`Signed by ${FORM}`, "All boats", "- ⟨2.⟩ Ropes", "The end"]);
  expect(r.changes.map((c) => [c.kind, c.edit ?? "followed", c.was, c.now])).toEqual([
    ["text", "followed", 'See ⟦field REF: "2"⟧.', 'See ⟦field REF: "1"⟧.'],
    ["moved", 0, "Boats", "All boats"],
    ["moved", 1, "- ⟨1.⟩ Ropes", "- ⟨2.⟩ Ropes"],
    ["added", 2, null, "The end"],
  ]);
  expect(r.notes.map((n) => n.code)).toEqual(["renumbered"]);
});

test("a move that cannot be is refused, and one to where the line stands says so", async () => {
  const notes = word(para(run("Rules") + noteMark(2)) + para(run("Boats")), { footnotes: { 2: "By the harbour." } });
  const codes = async (file: Uint8Array, ...edits: Edit[]): Promise<string[]> => (await refused(file, edits)).refused.map((r) => r.code);
  const [boats, ropes, north] = [await at("Boats"), await at("Ropes"), await at("North")];
  expect(await codes(rules, { move: boats, after: "nowhere" })).toEqual(["line_unknown"]);
  expect(await codes(rules, { move: boats, after: boats })).toEqual(["move_unread"]);
  expect(await codes(rules, { move: boats, after: ropes }, { move: ropes, after: boats })).toEqual(["move_unread", "move_unread"]);
  expect(await codes(rules, { move: await at("⟦table"), after: north })).toEqual(["move_unread"]);
  expect(await codes(rules, { move: north, after: boats })).toEqual(["move_unread"]);
  expect(await codes(rules, { move: boats, after: north })).toEqual(["move_unread"]);
  expect(await codes(rules, { move: boats, after: ropes }, { remove: boats })).toEqual(["line_removed"]);
  expect(await codes(rules, { move: boats, after: ropes }, { move: boats, after: null })).toEqual(["line_named_twice"]);
  expect(await codes(notes, { move: await named(notes, "Boats"), after: await named(notes, "harbour") })).toEqual(["move_unread"]);
  const still = await changed(rules, [{ move: ropes, after: boats }]);
  expect([still.changes, still.notes.map((n) => n.code)]).toEqual([[], ["nothing_to_change"]]);
});

const cell = (runs: string, props = ""): string => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${props}</w:tcPr>${para(runs)}</w:tc>`;
const row = (...cells: readonly string[]): string => `<w:tr>${cells.join("")}</w:tr>`;
const tableOf = (...rows: readonly string[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows.join("")}</w:tbl>`;

test("a row goes with its looks, comments, notes and fields; tracked, one that no copy can hold is refused with what to do", async () => {
  const faced = '<w:r><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:b/></w:rPr><w:t>Hall</w:t></w:r>';
  const [hall, clerk, name] = [row(cell(faced), cell(run("1"))), row(cell(commented(3, run("Clerk"))), cell(run("2") + noteMark(2))), row(cell(control(1, run("Bo"))), cell(run("3")))];
  const file = word(para(run("List")) + tableOf(hall, clerk, name) + para(run("End")), { comments: { 3: "Who?" }, footnotes: { 2: "By the harbour." } });
  const [first, second, third] = [await named(file, "Hall"), await named(file, "Clerk"), await named(file, "Bo")];
  const direct = await changed(file, [{ move: first, after: third }, { move: second, after: await named(file, "⟦table") }]);
  expect(partOf(direct.file)).toContain(clerk + name + hall);
  expect(direct.changes.map((c) => [c.kind, c.edit])).toEqual([["moved", 1], ["moved", 0]]);
  const { file: pending } = await changed(file, [{ move: first, after: second }], { tracked: true });
  expect(partOf(await decided(pending, "accept"))).toContain(faced);
  expect(await texts(await decided(pending, "reject"))).toEqual(await texts(file));
  const no = await refused(file, [{ move: third, after: await named(file, "⟦table") }], { tracked: true });
  expect(no.refused[0]?.said).toMatch(/holds ⟦control "Bo"⟧, which no tracked move can hold: move it with `tracked: false`/u);
});

test("the rows of a joined cell stay together", async () => {
  const [start, on] = ['<w:vMerge w:val="restart"/>', "<w:vMerge/>"];
  const file = word(tableOf(row(cell(run("Hall")), cell(run("1"))), row(cell(run("Pier"), start), cell(run("2"))), row(cell("", on), cell(run("3")))) + para(run("End")));
  const [hall, pier, under] = [await named(file, "Hall"), await named(file, "Pier"), await named(file, "| 3 |")];
  expect((await refused(file, [{ move: hall, after: pier }])).refused.map((r) => r.code)).toEqual(["move_unread"]);
  const r = await changed(file, [{ move: hall, after: under }]);
  expect((await texts(r.file)).slice(1, 4)).toEqual(["| Pier | 2 |", "| ⟨merged above⟩ | 3 |", "| Hall | 1 |"]);
});

test("a line of a long document goes from one end of it to the other", async () => {
  const lines = Array.from({ length: 900 }, (_, k) => `Clause ${k} says that the boats, the ropes and the keys go back to the clerk before dusk, whoever took them out and whatever the weather.`);
  const file = word(lines.map((l) => para(run(l))).join(""));
  const [first, last] = [await named(file, "Clause 3 "), await named(file, "Clause 899 ")];
  for (const tracked of [false, true]) {
    const r = await changed(file, [{ move: first, after: last }], { tracked });
    expect(r.changes.map((c) => [c.kind, c.now?.slice(0, 9)])).toEqual([["moved", "Clause 3 "]]);
    expect(await texts(r.file)).toEqual([...lines.filter((_, k) => k !== 3), lines[3]]);
  }
});

test("tables that a move would put together stay two", async () => {
  const file = word(table([["a", "b"]]) + para(run("Between")) + table([["c", "d"]]) + para(run("End")));
  for (const tracked of [false, true]) {
    const r = await changed(file, [{ move: await named(file, "Between"), after: await named(file, "End") }], { tracked });
    const now = (await texts(r.file)).map((t) => t.replace(/.*⟦table.*/u, "table"));
    expect(now).toEqual(["table", "| a | b |", "", "table", "| c | d |", "End", "Between"]);
    expect([r.changes.map((c) => c.kind), r.notes.map((n) => n.said)]).toEqual([["moved"], [expect.stringContaining("Word joins two tables that touch into one")]]);
  }
});
