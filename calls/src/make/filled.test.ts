// make, a template filled: its places of every kind and in every part, each in its own look, the rows of a list, and what
// is said of the rest.
import { unreadPart } from "@agentic-office/service/core";
import { expect, test } from "vitest";
import { make, read, type FillValue, type MadeFilled, type Refused } from "../index.ts";
import { field, link, noteMark, para, partOf, replaced, run, table, word } from "../testing/word.ts";

const NOW = new Date("2027-03-02T09:00:00Z");
const texts = async (file: Uint8Array): Promise<string[]> => {
  const r = await read(file);
  if (!r.ok) throw new Error(r.refused[0]?.said);
  return r.lines.map((l) => l.text);
};
async function filled(template: Uint8Array, values: Readonly<Record<string, FillValue>>): Promise<MadeFilled> {
  const r = await make({ as: "word", fill: template, values, now: NOW });
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  expect(unreadPart(template, r.file)).toBeNull();
  return r;
}
async function refused(template: Uint8Array, values: Readonly<Record<string, FillValue>>): Promise<Refused["refused"]> {
  const r = await make({ as: "word", fill: template, values });
  if (r.ok) throw new Error("it was made");
  return r.refused;
}
/** A run of these words with these properties. */
const look = (props: string, text: string): string => `<w:r><w:rPr>${props}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
/** A control round runs, and round whole paragraphs where `content` is some. */
const control = (props: string, content: string): string => `<w:sdt><w:sdtPr>${props}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const hint = (text: string): string => look('<w:rStyle w:val="PlaceholderText"/>', text);
const HINT = "<w:showingPlcHdr/>";

test("a typed mark of any kind takes its value, also where its letters lie in several runs, in the look of its name", async () => {
  const template = word(
    para(run("Between [Client] and {{Yard}}, «Berth», &lt;&lt;Berth&gt;&gt; and {client}.")) + para(`${run("Dear [")}${look("<w:b/>", "Cli")}${look("<w:i/>", "ent")}${run("], welcome.")}`),
  );
  const made = await filled(template, { Client: "Ann & Tove", Yard: "Heron Yard", Berth: 12 });
  expect(await texts(made.file)).toEqual(["Between Ann &amp; Tove and Heron Yard, 12, 12 and Ann &amp; Tove.".replaceAll("&amp;", "&"), "Dear **Ann & Tove**, welcome."]);
  expect(made.filled).toEqual([
    { name: "Client", place: "typed", mark: "[Client]", count: 3, shows: "Ann & Tove" },
    { name: "Yard", place: "typed", mark: "{{Yard}}", count: 1, shows: "Heron Yard" },
    { name: "Berth", place: "typed", mark: "«Berth»", count: 2, shows: "12" },
  ]);
});

test("a merge field gives way to its value, with what its switches say of it, and the file is no main document of a merge", async () => {
  const template = word(
    para(`${run("Fee: ")}${field(String.raw`MERGEFIELD Fee \# "#,##0.00 €"`, "«Fee»")}${field(String.raw`MERGEFIELD Note \b " ("  \f ")"`, "«Note»")}`) +
      para(`<w:fldSimple w:instr=" MERGEFIELD Boat_name \\* Upper "><w:r><w:rPr><w:b/></w:rPr><w:t>«Boat_name»</w:t></w:r></w:fldSimple>${run(" on ")}${field(String.raw`MERGEFIELD Day \@ "d MMM yyyy"`, "«Day»")}`),
    { settings: '<w:mailMerge><w:mainDocumentType w:val="formLetters"/><w:query w:val="SELECT * FROM boats"/></w:mailMerge>' },
  );
  const made = await filled(template, { Fee: 1240.5, Note: null, "Boat name": "Heron", Day: { date: "2027-04-03" } });
  expect(await texts(made.file)).toEqual(["Fee: 1,240.50 €", "**HERON** on 3 Apr 2027"]);
  expect(partOf(made.file)).not.toContain("instrText");
  expect(partOf(made.file, "/word/settings.xml")).not.toContain("mailMerge");
  expect(made.notes.map((n) => n.code)).toEqual(["merge_ended"]);
});

test("a condition comes to the text that its merge fields call for, and stays whole where one of them has no value", async () => {
  const char = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
  const code = (text: string): string => `<w:r><w:instrText xml:space="preserve">${text}</w:instrText></w:r>`;
  const when = (name: string, rest: string): string => `${char("begin")}${code(" IF ")}${field(`MERGEFIELD ${name}`, `«${name}»`)}${code(rest)}${char("separate")}${run("as it was")}${char("end")}`;
  const template = word(
    para(when("Phone", ' = "" "no phone" "one"')) + para(when("Mail", ' = "" "no mail" "by mail"')) + para(when("Hours", ' &gt; 3 "long" "short"')) + para(when("Berth", ' = "2*" "north" "south"')),
  );
  const made = await filled(template, { Phone: "", Mail: "ann teal", Hours: 12 });
  expect(await texts(made.file)).toEqual(["no phone", "by mail", "long", expect.stringContaining("as it was")]);
  expect(made.open).toEqual([{ name: "Berth", place: "merge", mark: "«Berth»", count: 1, sure: true }]);
});

test("a merge field in the code of a link becomes part of its address", async () => {
  const char = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
  const code = (text: string): string => `<w:r><w:instrText xml:space="preserve">${text}</w:instrText></w:r>`;
  const template = word(para(`${char("begin")}${code(' HYPERLINK "mailto:')}${field("MERGEFIELD Mail", "«Mail»")}${code('" ')}${char("separate")}${run("Write to us")}${char("end")}`));
  const made = await filled(template, { Mail: "ann@heron.example" });
  expect(await texts(made.file)).toEqual(["[Write to us](mailto:ann@heron.example)"]);
});

test("brackets round a control are words, and the control is the place", async () => {
  const made = await filled(word(para(`${run("[")}${control('<w:alias w:val="Client"/><w:text/>', run("Name of the client"))}${run("]")}`)), { Client: "Ann" });
  expect(made.filled).toEqual([{ name: "Client", place: "field", mark: "", count: 1, shows: "Ann" }]);
  expect(partOf(made.file).replace(/<[^>]*>/gu, "").trim()).toBe("[Ann]");
});

test("a sum under a row that a list repeated is worked out again", async () => {
  const sum = (code: string): string => `<w:tc><w:p>${field(code, "0.00")}</w:p></w:tc>`;
  const template = word(
    table([["Boat", "Fee"], ["[Boat]", "[Fee]"]]).replace("</w:tbl>", `<w:tr><w:tc>${para(run("Total"))}</w:tc>${sum(String.raw`=SUM(ABOVE) \# "€ #,##0.00"`)}</w:tr></w:tbl>`) + para(run("End")),
  );
  const made = await filled(template, { Boats: [{ Boat: "Heron", Fee: 1240 }, { Boat: "Gig 4", Fee: "27.50" }] });
  expect(partOf(made.file)).toContain(">€ 1,267.50<");
  expect(made.notes).toEqual([]);
});

test("a control takes words, a choice, a day in its own form and a tick, and stays a control without its hint", async () => {
  const day = '<w:alias w:val="Day"/><w:date><w:dateFormat w:val="dddd d MMMM yyyy"/><w:lid w:val="en-GB"/></w:date>';
  const boat = '<w:alias w:val="Boat"/><w:dropDownList><w:listItem w:displayText="Gig 4" w:value="g4"/><w:listItem w:displayText="Heron" w:value="h"/></w:dropDownList>';
  const box = '<w:alias w:val="Insured"/><w14:checkbox><w14:checked w14:val="0"/></w14:checkbox>';
  const template = word(
    para(run("Name: ") + control(`<w:tag w:val="client"/>${HINT}<w:text/>`, hint("Click here"))) +
      para(control(`${day}${HINT}`, hint("a day"))) +
      para(control(`${boat}${HINT}`, hint("Choose"))) +
      para(control(box, run("☐"))) +
      control(`<w:alias w:val="Address"/>${HINT}`, para(hint("Address"), { props: '<w:jc w:val="right"/>' })),
  );
  const made = await filled(template, { Client: "Ann Teal", Day: { date: "2027-04-03" }, Boat: "h", Insured: true, Address: "Quay 2\nWick" });
  const xml = partOf(made.file);
  expect(xml).not.toMatch(/showingPlcHdr|PlaceholderText/u);
  expect(xml.match(/<w:sdt>/gu)).toHaveLength(5);
  expect(xml).toContain('w:fullDate="2027-04-03T00:00:00Z"');
  expect(xml).toContain('<w14:checked w14:val="1"/>');
  expect(xml).toMatch(/<w:jc w:val="right"\/>.*Quay 2<.*<w:br\/>.*Wick</su);
  expect(made.filled.map((f) => [f.name, f.shows])).toEqual([["client", "Ann Teal"], ["Day", "Saturday 3 April 2027"], ["Boat", "Heron"], ["Insured", "☒"], ["Address", "Quay 2\nWick"]]);
});

test("a value that a place does not take refuses the whole call, and says which and what would do", async () => {
  const list = '<w:alias w:val="Boat"/><w:dropDownList><w:listItem w:displayText="Gig 4" w:value="g4"/><w:listItem w:displayText="Heron" w:value="h"/></w:dropDownList>';
  const template = word(para(control(`${list}${HINT}`, hint("Choose"))) + para(run("[Client], [Day]")));
  const why = await refused(template, { Client: true, Boat: "Swan", Day: { date: "3 April" } });
  expect(why.map((r) => [r.edit, r.code])).toEqual([[0, "value_unread"], [1, "choice_unknown"], [2, "date_unread"]]);
  expect(why[1]?.said).toBe('"Swan" is no choice of "Boat". It has: "Gig 4", "Heron".');
});

test("a list repeats the row that holds its columns, once for each of its rows, and a paragraph where there is no table", async () => {
  const template = word(table([["Boat", "Fee"], ["[Boat]", "{{Boats.Fee}} for [Client]"], ["Total", "[Total]"]]) + para(run("- [Task] by [Who]")) + para(run("[Client]")));
  const made = await filled(template, {
    Client: "Ann",
    Total: 67.5,
    Boats: [{ Boat: "Heron", Fee: 40 }, { Boat: "Gig 4", Fee: 27.5 }, { Boat: "Swan" }],
    Tasks: [{ Task: "Tar", Who: "Tove" }, { Task: "Paint", Who: "Karl" }],
  });
  expect(await texts(made.file)).toEqual(expect.arrayContaining(["| Heron | 40 for Ann |", "| Gig 4 | 27.5 for Ann |", "| Swan |  for Ann |", "| Total | 67.5 |"]));
  expect((await texts(made.file)).slice(-3).map((t) => t.replaceAll("\\", ""))).toEqual(["- Tar by Tove", "- Paint by Karl", "Ann"]);
  expect(made.open).toEqual([]);
});

test("rows made ready several times over become as many as the list has, and a list with none takes the row away", async () => {
  const row = ["[Boat]", "[Fee]"];
  const template = word(table([["Boat", "Fee"], row, row, row]) + para(run("End")));
  const made = await filled(template, { Boats: [{ Boat: "Heron", Fee: 40 }] });
  expect((await texts(made.file)).filter((t) => t.startsWith("|"))).toEqual(["| Boat | Fee |", "| Heron | 40 |"]);
  const none = await filled(word(table([["Boat"], ["[Boats.Boat]"]]) + para(run("End"))), { Boats: [] });
  expect((await texts(none.file)).filter((t) => t.startsWith("|"))).toEqual(["| Boat |"]);
});

test("two lists with a column of one name fill each its own rows, and a row's own value stands before a plain one of that name", async () => {
  const template = word(
    table([["Work", "Hours"], ["[Item]", "[Hours]"]]) + para(run("Costs")) + table([["Cost", "Sum"], ["[Item]", "[Total]"]]) + para(run("Total due: [Total]")) + para(run("Task: [Task]")) + para(run("Signed when [Task] is done")),
  );
  const made = await filled(template, {
    Total: 300,
    Work: [{ Item: "Survey", Hours: 3 }],
    Costs: [{ Item: "Travel", Total: 80 }, { Item: "Paint", Total: 20 }],
    Tasks: [{ Task: "Tar" }, { Task: "Row" }],
  });
  expect((await texts(made.file)).filter((t) => t !== "" && !t.includes("⟦table"))).toEqual([
    ...["| Work | Hours |", "| Survey | 3 |", "Costs", "| Cost | Sum |", "| Travel | 80 |", "| Paint | 20 |", "Total due: 300"],
    ...["Task: Tar", "Signed when Tar is done", "Task: Row", "Signed when Row is done"],
  ]);
  expect(made.unused).toEqual([]);
});

test("a field worked out from merge fields goes by the numbers given, as the document's language writes them", async () => {
  const char = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
  const code = (text: string): string => `<w:r><w:instrText xml:space="preserve">${text}</w:instrText></w:r>`;
  const merge = (name: string): string => field(`MERGEFIELD ${name}`, `«${name}»`);
  const worked = (codes: string): string => para(`${char("begin")}${codes}${char("separate")}${run("0")}${char("end")}`);
  const german = para(run("Die Miete ist mit dem Boot zu zahlen und wird nicht von der Werft oder für den Hafen erhoben."));
  const made = await filled(word(german + worked(code(" IF ") + merge("Stunden") + code(' &gt; 100 "viel" "wenig"')) + worked(code(" = ") + merge("Stunden") + code(" * ") + merge("Preis") + code(String.raw` \# "#.##0,00 €"`))), { Stunden: 12.5, Preis: 200 });
  expect((await texts(made.file)).slice(1)).toEqual(["wenig", "2.500,00 €"]);
  const words = await filled(word(para(field(String.raw`MERGEFIELD Fee \* CardText`, "«Fee»"))), { Fee: 1240 });
  expect(await texts(words.file)).toEqual(["one thousand two hundred forty"]);
});

test("a repeating section has an item for each row, without the ids that a file has once", async () => {
  const item = `<w:sdt><w:sdtPr><w:id w:val="77"/><w15:repeatingSectionItem/></w:sdtPr><w:sdtContent>${para(control('<w:alias w:val="Who"/><w:id w:val="78"/><w:text/>', run("somebody")), { id: "0A0B0C0D" })}</w:sdtContent></w:sdt>`;
  const template = word(`<w:sdt xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w:sdtPr><w:alias w:val="Crew"/><w15:repeatingSection/></w:sdtPr><w:sdtContent>${item}</w:sdtContent></w:sdt>`);
  const made = await filled(template, { Crew: [{ Who: "Ann" }, { Who: "Tove" }] });
  const xml = partOf(made.file);
  expect([...xml.matchAll(/<w:t [^>]*>([^<]*)</gu)].map((m) => m[1])).toEqual(["Ann", "Tove"]);
  expect(xml.match(/0A0B0C0D/gu)).toHaveLength(1);
  const ids = [...xml.matchAll(/<w:id w:val="(\d+)"/gu)].map((m) => m[1]);
  expect(new Set(ids).size).toBe(ids.length);
});

test("heads, notes and text boxes are filled as the body is, the copy of a box for old programs too", async () => {
  const inner = (text: string): string => `<w:txbxContent>${para(run(text))}</w:txbxContent>`;
  const box = `<w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="wps"><w:drawing><wps:txbx xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">${inner("For [Client]")}</wps:txbx></w:drawing></mc:Choice><mc:Fallback><w:pict>${inner("For [Client]")}</w:pict></mc:Fallback></mc:AlternateContent></w:r>`;
  const template = word(para(`${run("Hire")}<w:r><w:footnoteReference w:id="1"/></w:r>${box}`), { header: para(run("[Client]")), footnotes: { 1: "Paid by [Client]." } });
  const made = await filled(template, { Client: "Ann" });
  expect(made.filled).toMatchObject([{ name: "Client", count: 3 }]);
  expect(partOf(made.file).match(/For Ann/gu)).toHaveLength(2);
  expect(partOf(made.file, "/word/header1.xml")).toContain(">Ann<");
  expect(partOf(made.file, "/word/footnotes.xml")).toContain("Paid by Ann.");
});

test("the yellow that only the marks had goes with them, and a highlight that words have too stays", async () => {
  const yellow = '<w:highlight w:val="yellow"/>';
  const green = '<w:highlight w:val="green"/>';
  const template = word(para(`${run("For ")}${look(yellow, "[Client]")}${run(" at ")}${look(green, "[Yard]")}`) + para(look(green, "Pay by Friday.")));
  const made = await filled(template, { Client: "Ann", Yard: "Heron Yard" });
  expect(partOf(made.file)).not.toContain("yellow");
  expect(partOf(made.file).match(/green/gu)).toHaveLength(2);
  expect(made.notes.map((n) => n.code)).toEqual(["mark_look_left"]);
});

test("what was not filled is said once by its name, and words that only stand in brackets are none", async () => {
  const template = word(
    para(run("[Client] owes [Fee] and «Berth» [sic] as in [2019] 2 Boat Rep 4, [the remainder left blank].")) + para(control(`<w:alias w:val="Day"/>${HINT}<w:text/>`, hint("a day")) + run(" [Fee] [●]")),
  );
  const made = await filled(template, { Client: "Ann", Colour: "blue" });
  expect(made.open).toEqual([
    { name: "Fee", place: "typed", mark: "[Fee]", count: 2, sure: true },
    { name: "Berth", place: "typed", mark: "«Berth»", count: 1, sure: false },
    { name: "Day", place: "field", mark: "a day", count: 1, sure: true },
    { name: "●", place: "typed", mark: "[●]", count: 1, sure: true },
  ]);
  expect(made.unused).toEqual(["Colour"]);
  expect((await texts(made.file))[0]).toContain("Ann owes [Fee]");
});

test("the new file is nobody's until its author is named, and has the day it was made", async () => {
  const template = word(para(run("[Client]")));
  const core = async (author?: string): Promise<string> => {
    const r = await make({ as: "word", fill: template, values: { Client: "Ann" }, now: NOW, ...(author === undefined ? {} : { author }) });
    return r.ok ? partOf(r.file, "/docProps/core.xml") : "";
  };
  expect(await core("Tove Berg")).toMatch(/creator[^>]*>Tove Berg<.*created[^>]*>2027-03-02T09:00:00Z</su);
  expect(await core()).not.toContain("creator");
});

test("null takes the line of its place away where nothing else stands on it, and an empty word leaves it", async () => {
  const br = "<w:r><w:br/></w:r>";
  const cell = (inner: string): string => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;
  const template = word(
    para(run("[Name]")) +
      para(run("[Firm] ")) +
      para(run("At [Firm]")) +
      control('<w:alias w:val="Firm"/>', para(run("its firm"))) +
      para(`${run("[Name]")}${br}${run("[Firm]")}${br}${run("[Town]")}${br}${run("[Firm]")}`) +
      para(field("MERGEFIELD Firm", "«Firm»")) +
      `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell(para(run("[Firm]")))}${cell(para(run("[Town]")) + para(run("[Firm]")))}</w:tr></w:tbl>` +
      para(run("[Firm]")) +
      table([["Fee"]]) +
      para(run("End")),
    { header: para(run("[Firm]")) },
  );
  const of = async (Firm: string | null): Promise<string[]> => (await texts((await filled(template, { Name: "Ann", Town: "Hull", Firm })).file)).map((t) => t.replaceAll(/\[[^\]]*\] ?/gu, ""));
  const [gone, kept] = [await of(null), await of("")];
  expect(gone.filter((t) => !t.includes("⟦table"))).toEqual(["Ann", "At ", "Ann↵Hull", "|  | Hull |", "", "| Fee |", "End", ""]);
  expect(kept.length).toBeGreaterThan(gone.length + 2);
});

test("a list of no rows takes its row away by the columns it says it has", async () => {
  const template = word(table([["Invoice", "Left"], ["«Invoice»", "«Left»"], ["Total", "«Total»"]]) + para(run("Bye")));
  const made = await filled(template, { Total: "0.00", Lines: { columns: ["Invoice", "Left"], rows: [] } });
  expect((await texts(made.file)).filter((t) => t.startsWith("|"))).toEqual(["| Invoice | Left |", "| Total | 0.00 |"]);
  expect([made.open, made.unused, made.notes]).toEqual([[], [], []]);
  const some = await filled(template, { Total: 7, Lines: { columns: ["Invoice", "Left"], rows: [{ Invoice: "A1", Left: 3 }, { Invoice: "A2", Left: 4 }] } });
  expect((await texts(some.file)).filter((t) => t.startsWith("| A"))).toEqual(["| A1 | 3 |", "| A2 | 4 |"]);
});

test("the places of one name take the values of a list in turn, those of the text before a head's, and a box and its old copy one", async () => {
  const box = (inner: string): string => `<w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="wps"><w:txbxContent>${inner}</w:txbxContent></mc:Choice><mc:Fallback><w:txbxContent>${inner}</w:txbxContent></mc:Fallback></mc:AlternateContent></w:r>`;
  const template = word(para(run("[Day] and [Day]")) + para(box(para(run("Box [Day]")))) + para(run("Last [Day], [Sum]")), { header: para(run("Head [Day]")) });
  const made = await filled(template, { Day: ["1 May", { date: "2027-05-02" }, "3 May", "4 May", "5 May", "6 May"], Sum: [10] });
  const all = `${partOf(made.file)}${partOf(made.file, "/word/header1.xml")}`.replaceAll(/<\/w:p>/gu, "\n").replaceAll(/<[^>]*>/gu, "");
  expect(all.split("\n").map((x) => x.trim()).filter((x) => x !== "")).toEqual([expect.stringMatching(/^1 May and .*2027$/u), "Box 3 May", "Box 3 May", "Last 4 May, 10", "Head 5 May"]);
  expect(made.unused).toEqual(["Day.6"]);
  const fewer = await filled(template, { Day: ["1 May"], Sum: 1 });
  expect(fewer.open).toEqual([{ name: "Day", place: "typed", mark: "[Day]", count: 4, sure: true }]);
  // Days alone are the rows of a list whose column is "date", where no place has the list's own name.
  const days = await filled(word(para(run("Seen on [date]"))), { Visits: [{ date: "1 May" }, { date: "2 May" }] });
  expect(await texts(days.file)).toEqual(["Seen on 1 May", "Seen on 2 May"]);
});

/** A table of rows, each of cells by their markup. */
const rowsOf = (...rows: (readonly string[])[]): string =>
  `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows.map((r) => `<w:tr>${r.join("")}</w:tr>`).join("")}</w:tbl>`;
const cellOf = (inner: string, props = ""): string => `<w:tc><w:tcPr>${props}</w:tcPr>${inner}</w:tc>`;

test("each row's link leads where the row says, and so does each place of a name with several values", async () => {
  const mail = (id: string): string => para(link(id, run("[Mail]")));
  const template = word(rowsOf([cellOf(para(run("[Who]"))), cellOf(mail("rId70"))]) + mail("rId71") + mail("rId72"), { links: { rId70: "mailto:[Mail]", rId71: "mailto:[Mail]", rId72: "mailto:[Mail]" } });
  const links = async (values: Readonly<Record<string, FillValue>>): Promise<string[]> => (await texts((await filled(template, values)).file)).flatMap((t) => t.match(/\[[^\]]*\]\([^)]*\)/gu) ?? []);
  expect(await links({ People: [{ Who: "Ann", Mail: "ann@x.example" }, { Who: "Bob", Mail: "bob@x.example" }], Mail: ["cy@x.example", "di@x.example"] })).toEqual(
    ["ann", "bob", "cy", "di"].map((x) => `[${x}@x.example](mailto:${x}@x.example)`),
  );
});

test("a clause that is given nothing goes with the places and the list in it, whatever these are given", async () => {
  const clause = control('<w:alias w:val="Surety"/>', para(run("A surety of [Sum] is due.")) + para(run("- [Task]")));
  const template = word(clause + para(run("Bye")));
  const made = await filled(template, { Surety: null, Sum: 40, Tasks: [{ Task: "Tar" }, { Task: "Paint" }] });
  expect(await texts(made.file)).toEqual(["Bye"]);
  expect([made.open, made.unused]).toEqual([[], []]);
});

test("a control that is given nothing leaves none of what it asked for", async () => {
  const asks = control(`<w:alias w:val="Ref"/>${HINT}`, hint("Click to enter text."));
  const block = control(`<w:alias w:val="Ref"/>${HINT}`, para(hint("Click to enter text.")));
  for (const Ref of ["", null]) {
    const { file } = await filled(word(para(run("Your ref ") + asks) + rowsOf([cellOf(block)])), { Ref });
    expect(partOf(file)).not.toMatch(/Click|<w:sdt>/u);
    expect(await texts(file)).toEqual(expect.arrayContaining([expect.stringMatching(/^Your ref ?$/u)]));
  }
  const br = "<w:r><w:br/></w:r>";
  const lines = word(para(control('<w:alias w:val="Name"/>', run("name")) + br + run("[Firm]") + br + asks + br + run("[Town]")));
  expect(partOf((await filled(lines, { Name: "Ann", Firm: null, Ref: null, Town: "Rye" })).file).match(/<w:br\/>/gu)).toHaveLength(1);
});

test("what a list without rows leaves behind stays whole: tables apart, a merged cell's words, the letter's own lines, and no note of a row that went", async () => {
  const none = (columns: readonly string[]): FillValue => ({ columns, rows: [] });
  const apart = await filled(word(table([["a"]]) + para(run("[Boat]")) + table([["b"]]) + para(run("End"))), { Boats: none(["Boat"]) });
  expect(partOf(apart.file)).not.toMatch(/<\/w:tbl><w:tbl>/u);
  const merged = rowsOf([cellOf(para(run("Fees")), '<w:vMerge w:val="restart"/>'), cellOf(para(run("[Fee]")))], [cellOf(para(""), "<w:vMerge/>"), cellOf(para(run("Sum")))]);
  expect(await texts((await filled(word(merged + para(run("End"))), { Fees: none(["Fee"]) })).file)).toContain("| Fees | Sum |");
  const letter = await filled(word(para(run("Dear [Name],")) + table([["Name", "Fee"], ["[Name]", "[Fee]"]]) + para(run("End"))), { Fees: none(["Name", "Fee"]) });
  expect(await texts(letter.file)).toContain("Dear [Name],");
  expect(letter.open.map((o) => o.name)).toEqual(["Name"]);
  const noted = await filled(word(rowsOf([cellOf(para(run("Boat")))], [cellOf(para(run("[Boat]") + noteMark(4)))]) + para(run("End")), { footnotes: { 4: "Not for the client." } }), { Boats: none(["Boat"]) });
  expect(partOf(noted.file, "/word/footnotes.xml")).not.toContain("Not for");
});

test("a mark whose other end stands elsewhere stays with what went, and a clause and its own place may both be given nothing", async () => {
  const [begins, ends] = ['<w:bookmarkStart w:id="5" w:name="Rows"/>', '<w:bookmarkEnd w:id="5"/>'];
  const template = word(rowsOf([cellOf(para(begins + run("[Boat]")))], [cellOf(para(run("Total") + ends))]) + control('<w:alias w:val="Clause"/>', para(run("[Sum]")) + para(run("is due"))) + para(run("End")));
  const { file } = await filled(template, { Boats: { columns: ["Boat"], rows: [] }, Clause: null, Sum: null });
  expect(partOf(file)).toContain(begins);
  expect(await texts(file)).toEqual([expect.stringContaining("⟦table"), "| Total |", "End"]);
});

test("a field in a foot that no page has does not stand in the way of the others, and is said", async () => {
  const field = control('<w:alias w:val="Client"/>', run("who"));
  const template = replaced(word(para(field), { header: para(field) }), "/word/document.xml", (xml) => xml.replace('w:headerReference w:type="default"', 'w:headerReference w:type="even"'));
  const made = await filled(template, { Client: "Ann" });
  expect(made.filled).toMatchObject([{ name: "Client", count: 1, shows: "Ann" }]);
  expect(made.notes.map((n) => n.code)).toEqual(["field_unseen"]);
});

test("a sum that stops at an empty cell is said, a list whose rows are none is refused, and nothing less nothing is 0", async () => {
  const template = word(rowsOf([cellOf(para(run("[Boat]"))), cellOf(para(run("[Fee]")))], [cellOf(para(run("Total"))), cellOf(para(field("=SUM(ABOVE)", "0")))]) + para(run("Due [Due]")));
  const rows = (Fee: number | null): FillValue => [{ Boat: "Heron", Fee: 100 }, { Boat: "Swan", Fee }, { Boat: "Gig 4", Fee: 20 }];
  expect((await filled(template, { Boats: rows(null), Due: -0 })).notes.map((n) => n.code)).toEqual(["sum_short"]);
  const whole = await filled(template, { Boats: rows(0), Due: -0 });
  expect(whole.notes).toEqual([]);
  expect(await texts(whole.file)).toEqual(expect.arrayContaining(['| Total | ⟦field =SUM(ABOVE): "120"⟧ |', "Due 0"]));
  expect(await refused(template, { Boats: { columns: ["Boat"], rows: [["Heron"]] } as unknown as FillValue })).toMatchObject([{ edit: 0, code: "value_unread" }]);
});

test("words in guillemets that a value would fill are named as open, for sure or not, and a quotation that holds a place is none", async () => {
  const template = word(para(run("«Amount» by «What to do», to «[Client]» or «Nr. [x] {Yard}», «12».")) + para(run("«What to do» «Our bank account» «Day_of_pay»")));
  const made = await filled(template, { Client: "Ann Teal", X: 7, Our_bank_account: "12-34" });
  expect(await texts(made.file)).toEqual(["«Amount» by «What to do», to «Ann Teal» or «Nr. 7 {Yard}», «12».", "«What to do» 12-34 «Day_of_pay»"]);
  expect(made.open.map((o) => [o.mark, o.count, o.sure])).toEqual([["«Amount»", 1, false], ["«What to do»", 2, false], ["{Yard}", 1, true], ["«Day_of_pay»", 1, true]]);
});

test("of a name that stands in both ways the place that is one for sure is told, and no mark goes on over a control", async () => {
  const day = control(`<w:alias w:val="Day"/>${HINT}<w:text/>`, hint("a day"));
  const made = await filled(word(para(run("«The sum» [The sum]")) + para(run("«Lease of ") + day + run(" for the loft»"))), {});
  expect(made.open.map((o) => [o.mark, o.count, o.sure])).toEqual([["[The sum]", 2, true], ["a day", 1, true]]);
});

test("a day, a fee and a choice in brackets are places, and units are none", async () => {
  const made = await filled(word(para(run("On the [day] of [month] [his/her] [fee] in [kg], [km/h], [min] or [kWh].")) ), {});
  expect(made.open.map((o) => o.name)).toEqual(["day", "month", "his/her", "fee"]);
});
