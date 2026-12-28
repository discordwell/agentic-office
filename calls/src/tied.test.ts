// Fields tied to data in the file (w:dataBinding), an own XML part or the file's properties: a new value goes into the
// data and into every field tied to the same place, and where the two disagree the data counts, as in Word.
import { expect, test } from "vitest";
import { changed, decided, linesOf, refused, texts } from "./testing/calls.ts";
import { choices, control, dated, noteMark, para, partOf, run, tick, word } from "./testing/word.ts";

const STORE = "{0A1B2C3D-0000-4000-8000-000000000001}";
const LEASE = `<?xml version="1.0"?><l:lease xmlns:l="urn:quay:lease"><l:tenant>Bo Lind</l:tenant><l:start>2027-03-02T00:00:00</l:start><l:berth kind="n"/><l:power>false</l:power><l:note/></l:lease>`;
const tied = (path: string, store = STORE): string =>
  `<w:dataBinding w:prefixMappings="xmlns:q='urn:quay:lease'" w:xpath="${path}" w:storeItemID="${store}"/>`;
const TENANT = tied("/q:lease[1]/q:tenant[1]");
const berths = choices("North", "South").replace('w:value="north"', 'w:value="n"').replace('w:value="south"', 'w:value="s"');
const lease = word(
  para(run("Tenant: ") + control(1, run("Bo Lind"), { title: "Tenant", props: TENANT })) +
    para(run("Signed by ") + control(2, run("Bo Lind"), { title: "Signed", props: TENANT }) + run(".") + noteMark(2)) +
    para(run("From ") + control(3, run("2 March 2027"), { title: "Start", props: tied("/q:lease[1]/q:start[1]"), kind: dated("d MMMM yyyy") })) +
    para(run("On ") + control(4, run("02.03.27"), { title: "Day", props: tied("/q:lease[1]/q:start[1]"), kind: dated("dd.MM.yy") })) +
    para(run("Berth ") + control(5, run("North"), { title: "Berth", props: tied("/q:lease[1]/q:berth[1]/@kind"), kind: berths })) +
    para(control(6, run("☐"), { title: "Power", props: tied("/q:lease[1]/q:power[1]"), kind: tick(false) }) + run(" Power")),
  {
    header: para(run("Lease of ") + control(7, run("Bo Lind"), { title: "Head", props: TENANT })),
    footnotes: { 2: "" },
    data: { id: STORE, xml: LEASE },
  },
);
const DATA = "/customXml/item1.xml";
const valuesIn = async (file: Uint8Array): Promise<Record<string, unknown>> =>
  Object.fromEntries((await linesOf(file)).flatMap((l) => l.fields).map((f) => [f.name, f.shows ?? f.value]));

test("a tied field's value goes into the data and into every field tied to the same, which follow", async () => {
  for (const tracked of [false, true]) {
    const r = await changed(lease, [{ field: "fld:2", value: "Tove & Berg" }], { tracked });
    expect(await valuesIn(r.file)).toMatchObject({ Tenant: "Tove & Berg", Signed: "Tove & Berg", Head: "Tove & Berg", Berth: "North" });
    expect(partOf(r.file, DATA)).toBe(LEASE.replace("Bo Lind", "Tove &amp; Berg"));
    expect(r.changes.map((c) => [c.part, c.edit ?? null, c.followed ?? false])).toEqual([["body", null, true], ["body", 0, false], ["header", null, true]]);
  }
});

test("each field shows the data as its kind and its pattern do", async () => {
  const r = await changed(lease, [{ field: "fld:3", value: "2027-05-14" }, { field: "fld:5", value: "South" }, { field: "fld:6", value: true }]);
  expect(await valuesIn(r.file)).toMatchObject({ Start: "14 May 2027", Day: "14.05.27", Berth: "South", Power: true });
  const data = partOf(r.file, DATA);
  for (const said of ["<l:start>2027-05-14T00:00:00</l:start>", 'kind="s"', "<l:power>true</l:power>"]) expect(data).toContain(said);
});

test("a rejected value leaves the data as it was too", async () => {
  const r = await changed(lease, [{ field: "fld:1", value: "Tove Berg" }], { tracked: true });
  const back = await decided(r.file, "reject");
  expect([await texts(back), partOf(back, DATA)]).toEqual([await texts(lease), LEASE]);
});

test("where the text and the data differ, read gives what the data holds, and a note says so", async () => {
  const file = word(para(control(1, run("Old"), { title: "A", props: TENANT }) + run(" and ") + control(2, run("Bo Lind"), { title: "B", props: TENANT })), { data: { id: STORE, xml: LEASE } });
  const [a, b] = (await linesOf(file)).flatMap((l) => l.fields);
  expect([a?.value, a?.shows, a?.tied]).toEqual(["Bo Lind", "Old", "<tenant> in customXml/item1.xml"]);
  expect([b?.value, b?.shows]).toEqual(["Bo Lind", undefined]);
  const r = await changed(file, [{ field: "fld:1", value: "Bo Lind" }]);
  expect(await texts(r.file)).toEqual(['⟦control "Bo Lind"⟧ and ⟦control "Bo Lind"⟧']);
  expect(r.notes).toEqual([{ code: "data_differed", line: r.changes[0]?.line, said: 'The field "A" (fld:1) showed "Old" where <tenant> in customXml/item1.xml held "Bo Lind": Word goes by what that holds as it opens the file.' }]);
});

test("a field tied to the file's title changes the title, and makes one where the file has none", async () => {
  const TITLE = `<w:dataBinding w:prefixMappings="xmlns:ns0='http://schemas.openxmlformats.org/package/2006/metadata/core-properties' xmlns:ns1='http://purl.org/dc/elements/1.1/'" w:xpath="/ns1:coreProperties[1]/ns0:title[1]" w:storeItemID="{6C3C8BC8-F283-45AE-878A-BAB7291924A1}"/>`;
  const file = word(para(control(1, run("Title"), { title: "Title", props: TITLE, hint: true })));
  const r = await changed(file, [{ field: "fld:1", value: "The <quay>" }]);
  expect(partOf(r.file, "/docProps/core.xml")).toMatch(/<dc:title[^>]*>The &lt;quay&gt;<\/dc:title>/u);
  expect((await linesOf(r.file))[0]?.fields[0]).toMatchObject({ value: "The <quay>", tied: "the file's title" });
});

test("two edits of one place's data say the same, or are refused", async () => {
  const same = await changed(lease, [{ field: "fld:1", value: "Tove" }, { field: "fld:2", value: "Tove" }]);
  expect(same.changes.map((c) => c.edit ?? null)).toEqual([0, 1, null]);
  expect(same.notes).toEqual([]);
  expect((await refused(lease, [{ field: "fld:1", value: "Tove" }, { field: "fld:2", value: "Bo" }])).refused.map((r) => [r.edit, r.code])).toEqual([[1, "thing_named_twice"]]);
});

test("a field whose path leads to nothing is filled in the text alone, as Word leaves it", async () => {
  const file = word(para(control(1, run("a"), { props: tied("/q:lease[1]/q:gone[1]") })), { data: { id: STORE, xml: LEASE } });
  const r = await changed(file, [{ field: "fld:1", value: "b" }]);
  expect([await texts(r.file), partOf(r.file, DATA)]).toEqual([['⟦control "b"⟧'], LEASE]);
});
