// A line, a row or a table put elsewhere is one change, whatever the save writes to get there, and one decision takes a
// tracked one back.
import { expect, test } from "vitest";
import { changed, decided, linesOf, named, refused, texts } from "./testing/calls.ts";
import { commented, control, field, HEADING, ITEM, link, marked, noteMark, para, partOf, run, SECTION_END, table, word } from "./testing/word.ts";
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

const plain = (...words: readonly string[]): string => words.map((w) => para(run(w))).join("");
const wordsOf = async (file: Uint8Array): Promise<string[]> => (await texts(file)).map((t) => t.replace(/^\[(?:A4|widths)[^\]]*\] /u, "").replace(/ · next page⟧$/u, "⟧"));
/** What a tracked call's move leaves, accepted and rejected by its one change. */
async function bothWays(file: Uint8Array, changes: readonly { readonly kind: string; readonly pending: string | null }[]): Promise<[string[], string[]]> {
  const id = changes.find((c) => c.kind === "moved")?.pending ?? "";
  return [await wordsOf((await changed(file, [{ accept: id }])).file), await wordsOf((await changed(file, [{ reject: id }])).file)];
}

test("a section's break stays where it is, whichever line goes", async () => {
  const setup = /<w:sectPr>.*<\/w:sectPr>/u.exec(SECTION_END)?.[0] ?? "";
  const file = word(plain("A", "B") + para(run("Ends"), { props: setup }) + plain("C", "D"));
  const [BREAK, end, first] = ["⟦section break⟧", await named(file, "Ends"), (await linesOf(file))[0]?.line ?? ""];
  const orders: [Edit, string[]][] = [
    [{ move: end, after: null }, ["Ends", "A", "B", BREAK, "C", "D"]],
    [{ move: first, after: end }, ["B", "Ends", "A", BREAK, "C", "D"]],
    [{ after: end, text: "New" }, ["A", "B", "Ends", "New", BREAK, "C", "D"]],
    [{ remove: end }, ["A", "B", BREAK, "C", "D"]],
  ];
  for (const [edit, order] of orders)
    for (const tracked of [false, true]) {
      const r = await changed(file, [edit], { tracked });
      expect(await wordsOf(r.file)).toEqual(order);
      if (tracked) expect(await wordsOf(await decided(r.file, "reject"))).toEqual(await wordsOf(file));
    }
});

test("captions and what refers to them are numbered anew, and a header takes a line at its top", async () => {
  const caption = (n: string, words: string): string => para(run("Table ") + field("SEQ Table \\* ARABIC", n) + run(` ${words}`));
  const file = word(caption("1", "Fees") + plain("x") + caption("2", "Dues") + plain("End"), { header: plain("H1", "H2", "H3") });
  const numbered = async (f: Uint8Array): Promise<string[]> => (await wordsOf(f)).filter((t) => t.startsWith("Table")).map((t) => t.replace(/⟦field SEQ: "(\d)"⟧/u, "$1"));
  for (const tracked of [false, true]) {
    const r = await changed(file, [{ move: await named(file, "Dues"), after: null }], { tracked });
    expect(await numbered(r.file)).toEqual(["Table 1 Dues", "Table 2 Fees"]);
    if (tracked) expect((await bothWays(r.file, r.changes))[1]).toEqual(await wordsOf(file));
    const top = await changed(file, [{ move: await named(file, "H3"), after: null }], { tracked });
    expect((await linesOf(top.file)).filter((l) => l.part === "header").map((l) => l.text.slice(-2))).toEqual(["H3", "H1", "H2", ...(tracked ? ["] "] : [])]);
  }
});

test("a comment stays on what is left of its words, and one can be put on a line that moves", async () => {
  const over = `<w:commentRangeStart w:id="3"/>${run("B1")}`;
  const file = word(plain("A") + para(over) + para(`${run("B2")}<w:commentRangeEnd w:id="3"/><w:r><w:commentReference w:id="3"/></w:r>`) + plain("C"), { comments: { 3: "Both?" } });
  const on = async (f: Uint8Array): Promise<string[][]> => (await linesOf(f)).flatMap((l) => l.comments.map((c) => [l.text, c.on]));
  const r = await changed(file, [{ move: await named(file, "B2"), after: await named(file, "C") }], { tracked: true });
  expect([await on(r.file), await on(await decided(r.file, "accept"))]).toEqual([[["B1", "B1"]], [["B1", "B1"]]]);
  for (const tracked of [false, true]) {
    const both = await changed(file, [{ comment: await named(file, "C"), text: "Why?" }, { move: await named(file, "C"), after: null }], { tracked });
    expect((await on(both.file))[0]).toEqual(["C", "C"]);
  }
});

test("a line moved again is one move with the first, and is refused where that is another's or the call is direct", async () => {
  const file = word(plain("A", "B", "C", "D"));
  const first = await changed(file, [{ move: await named(file, "B"), after: await named(file, "C") }], { tracked: true });
  const again: Edit = { move: await named(first.file, "B"), after: await named(first.file, "D") };
  const second = await changed(first.file, [again], { tracked: true });
  expect(await bothWays(second.file, second.changes)).toEqual([["A", "C", "D", "B"], ["A", "B", "C", "D"]]);
  for (const more of [{ tracked: false }, { tracked: true, author: "Tove Berg" }])
    expect((await refused(first.file, [again], more)).refused.map((r) => r.code)).toEqual(["move_pending"]);
});

test("words changed in or beside what moves are changes of their own", async () => {
  const file = word(table([["a", "b"], ["c", "d"]]) + plain("K", "L", "M"));
  const grown = await changed(file, [{ move: await named(file, "⟦table"), after: await named(file, "M") }, { line: await named(file, "| c"), text: "| c2 | d |" }], { tracked: true });
  expect(grown.changes.filter((c) => c.edit !== undefined).map((c) => [c.kind, c.edit])).toEqual([["moved", 0], ["text", 1]]);
  const beside = await changed(file, [{ move: await named(file, "| c"), after: await named(file, "⟦table") }, { line: await named(file, "| a"), text: "| a9 | b |" }], { tracked: true });
  expect(beside.changes.map((c) => [c.kind, c.edit, c.pending === null])).toEqual([["moved", 0, false], ["text", 1, false]]);
});

test("a link goes with its row, its table or its line, tracked or not, whichever way the file writes it", async () => {
  const file = word(
    para(run("Top")) + table([["Site"], ["Pier"]]).replace(run("Site"), link("rIdL", run("Site"))) + para(field('HYPERLINK "https://b.example"', "page")) + para(run("End")),
    { links: { rIdL: "https://a.example/" } },
  );
  const [top = "", whole = "", site = "", pier = "", page = "", end = ""] = (await linesOf(file)).map((l) => l.line);
  for (const [edit, words] of [[{ move: site, after: pier }, "[Site](https://a.example/)"], [{ move: whole, after: end }, "[Site](https://a.example/)"], [{ move: page, after: top }, "[page](https://b.example)"]] as const) {
    const direct = await changed(file, [edit]);
    const pending = await changed(file, [edit], { tracked: true });
    for (const r of [direct.file, pending.file, await decided(pending.file, "accept")]) expect((await texts(r)).filter((t) => t.includes(words))).toHaveLength(1);
    expect(await texts(await decided(pending.file, "accept"))).toEqual(await texts(direct.file));
    expect(await texts(await decided(pending.file, "reject"))).toEqual(await texts(file));
  }
});
