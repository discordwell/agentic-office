// Repeating sections of a form: a part that stands once for each thing it lists, in a table's rows or round whole
// paragraphs, gets one more item with its fields and loses one.
import { expect, test } from "vitest";
import { compare, read, type Edit, type Repeat } from "./index.ts";
import { changed, decided, linesOf, refused, texts } from "./testing/calls.ts";
import { control, para, partOf, run, word } from "./testing/word.ts";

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
