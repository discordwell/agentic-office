// Repeating sections of a form: a part that stands once for each thing it lists, in a table's rows or round whole
// paragraphs, gets one more item with its fields and loses one.
import { expect, test } from "vitest";
import { compare, join, read, type Edit, type Repeat } from "./index.ts";
import { BY, changed, decided, linesOf, refused, texts } from "./testing/calls.ts";
import { commented, control, field as anyField, para, partOf, run, tracked, word } from "./testing/word.ts";

const NS = 'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"';
let id = 100;
const around = (kind: string, inner: string, props = ""): string =>
  `<w:sdt ${NS}><w:sdtPr>${props}<w:id w:val="${++id}"/><w15:${kind}/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
const section = (title: string, ...items: readonly string[]): string =>
  around("repeatingSection", items.map((x) => around("repeatingSectionItem", x)).join(""), `<w:alias w:val="${title}"/>`);
const field = (title: string, words: string): string => control(++id, run(words), { title });
const row = (...cells: readonly string[]): string => `<w:tr>${cells.map((c) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(c)}</w:tc>`).join("")}</w:tr>`;
const table = (rows: string): string => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows}</w:tbl>`;
const boat = (name: string, berth: string): string => row(field("Boat", name), field("Berth No.", berth));

const inRows = word(table(row(run("Boat"), run("Berth")) + section("Boats", boat("Tern", "4"), boat("Skua", "7")) + row(run("Two boats"), run(""))) + para(run("End")));
const crew = (who: string, text: string): string => para(run("Name: ") + field("Who", who)) + para(run(text));
const inText = word(para(run("Crew")) + section("Crew", crew("Ann Teal", "Steers."), crew("Per Strand", "Rows.")) + para(run("End")));

async function repeats(file: Uint8Array): Promise<readonly Repeat[]> {
  const r = await read(file);
  if (!r.ok || r.format !== "word") throw new Error("not read");
  return r.facts.repeats;
}
const itemsOf = async (file: Uint8Array): Promise<readonly Repeat["items"][number][]> => (await repeats(file))[0]?.items ?? [];
const valuesIn = async (file: Uint8Array): Promise<unknown[][]> => {
  const fields = new Map((await linesOf(file)).flatMap((l) => l.fields.map((f) => [f.id, f.value] as const)));
  return (await itemsOf(file)).map((i) => i.fields.map((f) => fields.get(f)));
};

test("read gives each section with its items, the lines that show them and their fields", async () => {
  const [boats] = await repeats(inRows);
  expect(boats).toMatchObject({ name: "Boats", open: true });
  const rows = (await linesOf(inRows)).filter((l) => l.fields.length > 0);
  expect(boats?.items.map((i) => [i.lines, i.fields])).toEqual(rows.map((l) => [[l.line], l.fields.map((f) => f.id)]));
  const [whole] = await repeats(inText);
  expect(new Set(whole?.items.flatMap((i) => i.lines)).size).toBe(1);
  expect(await repeats(word(para(run("End"))))).toEqual([]);
});

for (const [name, file, values, now] of [
  ["rows", inRows, { boat: "Gull", "Berth No.": 9 }, [["Tern", "4"], ["Gull", "9"], ["", ""], ["Skua", "7"]]],
  ["paragraphs", inText, { Who: "Karl Wren" }, [["Ann Teal"], ["Karl Wren"], [""], ["Per Strand"]]],
] as const)
  test(`${name}: new items stand after the one they are like, in the order given, their fields empty or as given`, async () => {
    const [first] = await itemsOf(file);
    const edits: Edit[] = [{ itemAfter: first?.id ?? "", values }, { itemAfter: first?.id ?? "" }];
    const direct = await changed(file, edits);
    expect(await valuesIn(direct.file)).toEqual(now);
    expect(partOf(direct.file)).not.toMatch(/customXml|w:ins/u);
    const ids = [...partOf(direct.file).matchAll(/<w:id w:val="([^"]*)"/gu)].map((m) => m[1]);
    expect(new Set(ids).size).toBe(ids.length);
    const tracked = await changed(file, edits, { tracked: true });
    expect(await texts(await decided(tracked.file, "reject"))).toEqual(await texts(file));
    expect(partOf(await decided(tracked.file, "reject"))).toBe(partOf(file));
    expect(partOf(await decided(tracked.file, "accept"))).toBe(partOf(direct.file));
    for (const r of [direct, tracked]) {
      const said = await compare(file, r.file);
      expect(said.ok && said.changes.map((c) => c.id)).toEqual(r.changes.map((c) => c.id));
    }
  });

test("a new row is a change of its own edit, and a section on one line says how many items it has", async () => {
  const [tern] = await itemsOf(inRows);
  const rows = await changed(inRows, [{ itemAfter: tern?.id ?? "", values: { Boat: "Gull" } }], { tracked: true });
  expect(rows.changes).toMatchObject([{ kind: "added", edit: 0, was: null, now: '| ⟦control "Gull"⟧ | ⟦control ""⟧ |' }]);
  const back = await changed(rows.file, [{ reject: rows.changes[0]?.pending ?? "" }]);
  expect(partOf(back.file)).toBe(partOf(inRows));
  const [ann] = await itemsOf(inText);
  expect((await changed(inText, [{ removeItem: ann?.id ?? "" }])).changes).toMatchObject([{ kind: "text", edit: 0, what: 'section "Crew": 2 → 1 items' }]);
});

test("an item goes with its control, beside one that comes, and the last one stays", async () => {
  for (const [file, left] of [[inRows, [["Skua", "7"]]], [inText, [["Per Strand"]]]] as const) {
    const [first, second] = await itemsOf(file);
    const direct = await changed(file, [{ removeItem: first?.id ?? "" }]);
    expect(await valuesIn(direct.file)).toEqual(left);
    expect(partOf(direct.file).match(/<w15:repeatingSectionItem/gu)).toHaveLength(1);
    const tracked = await changed(file, [{ removeItem: first?.id ?? "" }], { tracked: true });
    expect(await valuesIn(tracked.file)).toEqual(left);
    expect(partOf(await decided(tracked.file, "accept"))).toBe(partOf(direct.file));
    expect(partOf(await decided(tracked.file, "reject"))).toBe(partOf(file));
    const swapped = await changed(file, [{ itemAfter: second?.id ?? "" }, { removeItem: second?.id ?? "" }, { removeItem: first?.id ?? "" }]);
    expect((await valuesIn(swapped.file)).flat().every((v) => v === "")).toBe(true);
    const [only] = await itemsOf(direct.file);
    expect((await refused(direct.file, [{ removeItem: only?.id ?? "" }])).refused).toMatchObject([{ code: "last_item" }]);
  }
});

test("a new item in a tracked call shows the hints of its fields, a tie to data stays with the old one, and a section in it has one item", async () => {
  const hint = `<w:sdt><w:sdtPr><w:alias w:val="Fee"/><w:id w:val="${++id}"/><w:dataBinding w:xpath="/a[1]/b[1]" w:storeItemID="{00000000-0000-0000-0000-000000000001}"/><w:showingPlcHdr/><w:text/></w:sdtPr><w:sdtContent>${run("Click here")}</w:sdtContent></w:sdt>`;
  const file = word(section("Boats", para(run("Fee: ") + hint) + section("Oars", para(field("Oar", "long")), para(field("Oar", "short")))) + para(run("End")));
  const [item] = await itemsOf(file);
  const r = await changed(file, [{ itemAfter: item?.id ?? "" }], { tracked: true });
  const [boats, oars, more] = await repeats(r.file);
  expect([boats?.items.length, oars?.items.length, more?.items.length]).toEqual([2, 2, 1]);
  expect(partOf(r.file).match(/dataBinding/gu)).toHaveLength(1);
  expect((await linesOf(r.file)).flatMap((l) => l.fields.filter((f) => f.name === "Fee").map((f) => f.hint))).toEqual(["Click here", "Click here"]);
});

test("an edit of an item that cannot be says why and what to give", async () => {
  const [tern] = await itemsOf(inRows);
  const [name, at] = [tern?.id ?? "", tern?.lines[0] ?? ""];
  const why = async (file: Uint8Array, ...edits: readonly Edit[]): Promise<string[]> => (await refused(file, edits)).refused.map((r) => r.code);
  expect(await why(inRows, { itemAfter: "itm:9" })).toEqual(["item_unknown"]);
  expect((await refused(inRows, [{ itemAfter: name, values: { Fee: 3 } }])).refused).toMatchObject([{ code: "field_unknown", said: expect.stringContaining('"Boat", "Berth No."') }]);
  expect(await why(inRows, { remove: at }, { itemAfter: name })).toEqual(["line_removed"]);
  for (const [props, inside] of [
    ['<w:lock w:val="sdtContentLocked"/>', "it"],
    ['<w15:dataBinding w:xpath="/a[1]/b" w:storeItemID="{00000000-0000-0000-0000-000000000001}"/>', "data"],
  ] as const) {
    const file = word(around("repeatingSection", around("repeatingSectionItem", para(run("Ropes"))), props) + para(run("End")));
    const [shut] = await repeats(file);
    expect(shut?.open).toBe(false);
    expect((await refused(file, [{ itemAfter: shut?.items[0]?.id ?? "" }])).refused).toMatchObject([{ code: "section_shut", said: expect.stringContaining(inside) }]);
  }
});

/** Every range that marks a control new or struck begins and ends once. */
const ranges = (file: Uint8Array): string[] => {
  const of = (end: string): string[] => [...partOf(file).matchAll(new RegExp(`<w:customXml(?:Ins|Del)Range${end}\\b[^>]*w:id="(\\d+)"`, "gu"))].map((m) => m[1] ?? "").sort();
  expect(of("Start")).toEqual(of("End"));
  return of("Start");
};

test("all an item holds goes with it and comes with a new one: a field round paragraphs, a comment, a section in a cell", async () => {
  const bio = control(++id, para(run("Ann")) + para(run("Teal")), { title: "Bio", kind: "<w:richText/>" });
  const file = word(section("Crew", para(commented(1, run("About"))) + bio, para(field("Who", "Per Strand"))) + para(run("End")), { comments: { 1: "Shorter?" } });
  const [ann] = await itemsOf(file);
  const added = [{ itemAfter: ann?.id ?? "", values: { Bio: "Karl\nWren" } }];
  const gone = [{ removeItem: ann?.id ?? "" }];
  for (const [edits, left] of [[added, [["Ann\nTeal"], ["Karl\nWren"], ["Per Strand"]]], [gone, [["Per Strand"]]]] as const) {
    const direct = await changed(file, edits);
    expect(await valuesIn(direct.file)).toEqual(left);
    const tracked = await changed(file, edits, { tracked: true });
    ranges(tracked.file);
    expect(await texts(await decided(tracked.file, "accept"))).toEqual(await texts(direct.file));
    expect(partOf(await decided(tracked.file, "reject"))).toBe(partOf(file));
  }
  const cell = `<w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${section("Oars", para(field("Oar", "long")), para(field("Oar", "short")))}${para("")}</w:tc></w:tr>`;
  const inCell = word(table(cell) + para(run("End")));
  const [long] = await itemsOf(inCell);
  expect(await valuesIn((await changed(inCell, [{ itemAfter: long?.id ?? "", values: { Oar: "spare" } }], { tracked: true })).file)).toEqual([["long"], ["spare"], ["short"]]);
  expect(await valuesIn((await changed(inCell, [{ removeItem: long?.id ?? "" }])).file)).toEqual([["short"]]);
});

test("a new item is new to the last mark: nothing of the old values is in it, and what is done to it later is decided alone", async () => {
  const [tern] = await itemsOf(inRows);
  const first = await changed(inRows, [{ itemAfter: tern?.id ?? "", values: { Boat: "Gull" } }], { tracked: true });
  expect(partOf(first.file)).not.toContain("w:del ");
  const second = async (file: Uint8Array): Promise<string> => (await itemsOf(file))[1]?.id ?? "";
  // Taken out again before anybody decided, it leaves no trace.
  expect(partOf((await changed(first.file, [{ removeItem: await second(first.file) }], { tracked: true })).file)).toBe(partOf(inRows));
  const empty = await changed(inRows, [{ itemAfter: tern?.id ?? "" }]);
  const after = await changed(empty.file, [{ itemAfter: await second(empty.file), values: { Boat: "Wren", "Berth No.": 9 } }], { tracked: true });
  expect(await valuesIn(await decided(after.file, "reject"))).toEqual(await valuesIn(empty.file));
  // A section of items without a word keeps those it had.
  const bare = word(para(run("Top")) + section("Crew", para("") + para("")) + para(run("End")));
  const more = await changed(bare, [{ itemAfter: (await itemsOf(bare))[0]?.id ?? "" }], { tracked: true });
  expect(partOf(await decided(more.file, "reject"))).toBe(partOf(bare));
  const gull = (await linesOf(first.file)).flatMap((l) => l.fields).find((f) => f.value === "Gull")?.id ?? "";
  const heron = await changed(first.file, [{ field: gull, value: "Heron" }], { tracked: true });
  const back = await changed(heron.file, [{ reject: heron.changes[0]?.pending ?? "" }]);
  expect(partOf(back.file)).not.toMatch(/<\/w:tcPr><\/w:tc>/u);
  const mixed = await changed(first.file, [{ accept: first.changes[0]?.pending ?? "" }, { itemAfter: await second(first.file), values: { Boat: "Wren" } }], { tracked: true });
  expect(mixed.changes.map((c) => [c.kind, c.edit])).toEqual(expect.arrayContaining([["accepted", 0], ["added", 1]]));
});

test("a value goes to the field of just its name, and a picture or a figure that no value can give stays and is said", async () => {
  const two = word(section("Crew", para(field("Who", "Ann") + field("WHO", "Per")), para(run("x"))) + para(run("End")));
  const [ann] = await itemsOf(two);
  expect((await valuesIn((await changed(two, [{ itemAfter: ann?.id ?? "", values: { Who: "Karl", WHO: "Lea" } }])).file))[1]).toEqual(["Karl", "Lea"]);
  const pay = control(++id, anyField("REF rate", "40") + run(" a day"), { title: "Pay", kind: "<w:richText/>" });
  const file = word(section("Crew", para(pay), para(run("x"))) + para(run("End")));
  const [one] = await itemsOf(file);
  expect((await changed(file, [{ itemAfter: one?.id ?? "" }])).notes).toMatchObject([{ code: "item_kept", said: expect.stringContaining('"Pay"') }]);
});

test("the copy of a row in the midst of a joined cell goes on with it, and one with an emptied cell has a paragraph there", async () => {
  const cell = (inner: string, pr = ""): string => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${pr}</w:tcPr>${inner}</w:tc>`;
  const joined = (words: string, pr: string): string => `<w:tr>${cell(para(run(words)), pr)}${cell(para(run("b")))}</w:tr>`;
  const file = word(table(section("Boats", joined("Fleet", '<w:vMerge w:val="restart"/>'), joined("", "<w:vMerge/>"))) + para(run("End")));
  const [top] = await itemsOf(file);
  expect(partOf((await changed(file, [{ itemAfter: top?.id ?? "" }])).file).match(/vMerge w:val="restart"/gu)).toHaveLength(1);
  const struck = `<w:p><w:pPr><w:rPr><w:del w:id="800" w:author="Tove Berg" w:date="2027-03-02T09:00:00Z"/></w:rPr></w:pPr>${tracked("del", 801, "gone")}</w:p>`;
  const emptied = word(table(section("Boats", `<w:tr>${cell(struck)}${cell(para(field("Boat", "Tern")))}</w:tr>`)) + para(run("End")));
  const [tern] = await itemsOf(emptied);
  expect(await valuesIn((await changed(emptied, [{ itemAfter: tern?.id ?? "", values: { Boat: "Gull" } }])).file)).toEqual([["Tern"], ["Gull"]]);
});

test("a new item that somebody else put in comes into this version with its marks whole", async () => {
  const [ann] = await itemsOf(inText);
  const { file: theirs } = await changed(inText, [{ itemAfter: ann?.id ?? "", values: { Who: "Karl" } }], { tracked: true, author: "Tove Berg" });
  const r = await join({ base: inText, theirs, now: inText }, BY);
  if (!r.ok || r.format !== "word") throw new Error(JSON.stringify(r));
  expect(ranges(r.file)).toHaveLength(ranges(theirs).length);
  expect(await valuesIn(await decided(r.file, "accept"))).toEqual([["Ann Teal"], ["Karl"], ["Per Strand"]]);
  expect(await valuesIn(await decided(r.file, "reject"))).toEqual(await valuesIn(inText));
});
