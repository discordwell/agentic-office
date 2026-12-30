// A form's fields in a line: what stands between their quotes goes into them as their kind takes it, a new one is made
// by its line, and one typed whole on another line is a copy of it. A field stays what it is whatever is written round it.
import { describe, expect, it } from "vitest";
import { each } from "../testing/each.ts";
import { cell, file, grid, p, saved, under, written, type WordSaved } from "../testing/word-folder.ts";
import { reviewed, words } from "../testing/word-marks.ts";
import { choices, control, dated, field, older, para, partOf, run, tick, word } from "../testing/word.ts";

const line = (label: string, inner: string): string => para(run(`${label}: `) + inner + run("."));
const FORM = {
  name: line("Name", control(1, run("Click here"), { title: "Name", tag: "name", hint: true })),
  berth: line("Berth", control(2, run("Pick"), { title: "Berth", kind: choices("Quay", "Slip"), hint: true })),
  day: line("Day", control(3, run("3 May 2026"), { title: "Day", kind: dated("d MMMM yyyy") })),
  paid: line("Paid", control(4, run("☐"), { title: "Paid", kind: tick(false) })),
  old: line("Old", older("Text1", "FORMTEXT", '<w:textInput><w:maxLength w:val="5"/></w:textInput>', "Oars")),
  list: line("Shore", older("Drop1", "FORMDROPDOWN", '<w:ddList><w:listEntry w:val="North"/><w:listEntry w:val="South"/></w:ddList>', "")),
};
const form = (...of: readonly (keyof typeof FORM)[]): Uint8Array => file(...(of.length === 0 ? Object.values(FORM) : of.map((k) => FORM[k])));
const fill = (f: Uint8Array, ...pairs: readonly (readonly [string, string])[]): Promise<WordSaved> => saved(f, written(...pairs));
/** The control's own properties and what it holds, by its title. */
const held = (f: Uint8Array, title: string): string => partOf(f).match(/<w:sdt>.*?<\/w:sdt>/gsu)?.find((x) => x.includes(`w:val="${title}"`)) ?? "";

describe("a field of a form", () => {
  it("takes what is written between its quotes, as its kind stores it", async () => {
    const s = await fill(form(), ['"Click here"', '"Ada Noor"'], ['"Pick"', '"Slip"'], ['"3 May 2026"', '"4 June 2027"'], ["☐", "☒"], ['"Oars"', '"Sails"']);
    expect((await words(s.file)).slice(0, 5)).toEqual(['Name: ⟦control "Ada Noor"⟧.', 'Berth: ⟦control "Slip"⟧.', 'Day: ⟦control "4 June 2027"⟧.', "Paid: ⟦check box ☒⟧.", 'Old: ⟦field FORMTEXT: "Sails"⟧.']);
    expect(held(s.file, "Name")).not.toContain("showingPlcHdr");
    expect(held(s.file, "Day")).toMatch(/w:fullDate="2027-06-04/u);
    expect(held(s.file, "Paid")).toContain('<w14:checked w14:val="1"/>');
  });
  it("is refused a value it does not take, with what it takes", () =>
    each([
      ["a list, a word that it lacks", "berth", ['"Pick"', '"Loft"'], /Quay.*Slip/u],
      ["a date, one in another form", "day", ['"3 May 2026"', '"04/06/2027"'], /4 June 2027|d MMMM yyyy/u],
      ["a date, words that are none", "day", ['"3 May 2026"', '"soon"'], /d MMMM yyyy/u],
      ["an older field, more letters than it holds", "old", ['"Oars"', '"Mainsails"'], /5/u],
      ["an older list, a word that it lacks", "list", ['FORMDROPDOWN: "North"', 'FORMDROPDOWN: "West"'], /North.*South/u],
    ] as const, async (_, k, [was, now], said) => {
      const s = await fill(form(k), [was, now]);
      expect([s.told.match(said) !== null, s.told.includes(`"${now.replace(/.*"(.*)"/u, "$1")}"`)]).toEqual([true, true]);
    }));
  it("is filled alone where another has its tag, and left where its content is locked", async () => {
    const twin = (id: number): string => para(run(`Name ${id}: `) + control(id, run("Click"), { tag: "name" }));
    const s = await saved(file(twin(1), twin(2)), (l) => l.map((x) => (x.includes("Name 2") ? x.replace("Click", "Ada") : x)));
    expect(await words(s.file)).toEqual(['Name 1: ⟦control "Click"⟧', 'Name 2: ⟦control "Ada"⟧']);
    const locked = file(line("Name", control(1, run("Click"), { props: '<w:lock w:val="contentLocked"/>' })));
    expect((await fill(locked, ["Click", "Ada"])).told).toMatch(/lock/iu);
  });
  it("round a source of Word's References stays whole beside an edit, and goes with its words to another line", async () => {
    const source = `<w:sdt><w:sdtPr><w:citation/><w:id w:val="771"/></w:sdtPr><w:sdtContent>${field("CITATION Kil24 \\l 2057", "(Kilnwick, 2024)")}</w:sdtContent></w:sdt>`;
    const loft = file(para(run("The loft was built in 1904 ") + source + run(" and is swept.")), p("The beam is oak."));
    expect(partOf((await saved(loft, written(["is swept", "is tarred"]))).file)).toContain(source);
    const token = '⟦control "⟦field CITATION: "(Kilnwick, 2024)"⟧"⟧';
    const beam = partOf((await saved(loft, written([` ${token}`, ""], ["oak.", `oak ${token}.`]))).file).split("The beam")[1] ?? "";
    expect([beam.includes("<w:citation/>"), beam.includes(" CITATION Kil24 \\l 2057 ")]).toEqual([true, true]);
  });
  it("round a whole paragraph or cell shows and takes words as one among words does", async () => {
    const f = file(control(1, p("Click")), grid("", cell("Day") + control(2, cell("Pick"), { title: "Day" })), p("End."));
    const s = await fill(f, ['"Click"', '"Ada"'], ['"Pick"', '"Noon"']);
    expect([(await words(s.file)).join("\n").match(/⟦control "(?:Ada|Noon)"⟧/gu), partOf(s.file).match(/<w:sdt>/gu)?.length]).toEqual([['⟦control "Ada"⟧', '⟦control "Noon"⟧'], 2]);
    const beside = await saved(f, written(['⟦control "Click"⟧', 'Name: ⟦control "Click"⟧']));
    expect((await words(beside.file))[0]).toBe('Name: ⟦control "Click"⟧');
  });
  it("waits in a tracked save with its words, a tick excepted, which the save says", async () => {
    const f = form("name", "paid");
    const r = await reviewed(f, written(['"Click here"', '"Ada Noor"'], ["☐", "☒"]));
    expect([(await words(r.accepted.file))[0], (await words(r.rejected.file))[0]]).toEqual(['Name: ⟦control "Ada Noor"⟧.', 'Name: ⟦control "Click here"⟧.']);
    expect(r.pending.told).toMatch(/check box.*not tracked|not tracked.*tick|tick.*not/iu);
  });
  it("tied to data of the file, or to its title, writes them there and in its other places", async () => {
    const tie = (path: string, id = "{0B0B0B0B-0000-4000-8000-000000000001}"): string => `<w:dataBinding w:xpath="${path}" w:storeItemID="${id}"/>`;
    const data = { id: "{0B0B0B0B-0000-4000-8000-000000000001}", xml: '<?xml version="1.0" encoding="UTF-8"?><form><name>Ada</name></form>' };
    const f = word([1, 2].map((id) => line(`Name ${id}`, control(id, run("Ada"), { props: tie("/form[1]/name[1]") }))).join(""), { data });
    const s = await saved(f, (l) => l.map((x) => (x.includes("Name 1") ? x.replace("Ada", "Bo") : x)));
    expect([partOf(s.file, "/customXml/item1.xml").includes("<name>Bo</name>"), await words(s.file)]).toEqual([true, ['Name 1: ⟦control "Bo"⟧.', 'Name 2: ⟦control "Bo"⟧.']]);
  });
  it("keeps a form whole where words are typed over it: they go into it, and are held to what it takes", async () => {
    const s = await fill(form("name", "paid"), ['⟦control "Click here"⟧', "Ada Noor"], ["⟦check box ☐⟧", "☒"]);
    expect(await words(s.file)).toEqual(['Name: ⟦control "Ada Noor"⟧.', "Paid: ⟦check box ☒⟧."]);
    expect((await fill(form("berth"), ['⟦control "Pick"⟧', "Loft"])).told).toMatch(/Quay.*Slip/u);
  });
});

describe("a new field", () => {
  const FIELDS = ['Name: ⟦control "Your name"⟧', 'Day: ⟦control "Pick the day" · date d MMMM yyyy⟧', 'Boat: ⟦control "Choose" · Canoe, Raft⟧', "Paid: ⟦check box ☐⟧"];
  it("is made by its line, a prompt in it, and filled like any other", async () => {
    const s = await saved(file(p("Hire form")), under("Hire form", ...FIELDS));
    expect(partOf(s.file).match(/<w:(?:date|dropDownList)\b|<w14:checkbox\b/gu)).toEqual(["<w:date", "<w:dropDownList", "<w14:checkbox"]);
    const t = await fill(s.file, ['"Your name"', '"Ada"'], ['"Pick the day"', '"4 June 2027"'], ['"Choose"', '"Raft"'], ["☐", "☒"]);
    expect((await words(t.file)).slice(1)).toEqual(['Name: ⟦control "Ada"⟧', 'Day: ⟦control "4 June 2027"⟧', 'Boat: ⟦control "Raft"⟧', "Paid: ⟦check box ☒⟧"]);
  });
  it("stands in a blank line's place and in a new table's cell, and goes with its line where that is rejected", async () => {
    const r = await reviewed(file(p("Name: ______"), p("End.")), (l) => written(["______", '⟦control "Your name"⟧'])([...l.slice(0, -1), "", "| Day | ⟦control \"Pick\" · date d MMMM yyyy⟧ |", "", ...l.slice(-1)]));
    expect(partOf(r.accepted.file).match(/<w:sdt>/gu)).toHaveLength(2);
    expect([await words(r.rejected.file), partOf(r.rejected.file).includes("<w:sdt>")]).toEqual([["Name: ______", "End."], false]);
  });
  it("in a form that no field has is refused with the lines that make one", async () => {
    for (const typed of ['⟦drop-down "Canoe, Raft"⟧', "⟦date⟧", '⟦control "Day" · date soon⟧']) {
      const s = await saved(file(p("Hire form")), under("Hire form", `Here: ${typed}`));
      expect(s.told).toMatch(/⟦control "Pick a date" · date d MMMM yyyy⟧.*⟦control "Choose" · First, Second⟧.*⟦check box ☐⟧/su);
    }
  });
  it("typed over another keeps its names, and typed as another of the text shows is one of its kind, named anew", async () => {
    const s = await fill(form("berth"), ['⟦control "Pick"⟧', '⟦control "Pick" · Loft, Yard⟧']);
    expect(held(s.file, "Berth")).toMatch(/w:displayText="Loft".*w:displayText="Yard"/su);
    const t = await saved(form("name", "old"), (l) => under("Old:", 'Again: ⟦control "Click here"⟧', 'Older: ⟦field FORMTEXT: "Oars"⟧')(l));
    const xml = partOf(t.file);
    expect([xml.match(/<w:tag w:val="name"\/>/gu)?.length, new Set(xml.match(/<w:id w:val="[^"]*"/gu)).size, xml.match(/<w:maxLength/gu)?.length, new Set(xml.match(/<w:ffData><w:name w:val="[^"]*"/gu)).size]).toEqual([1, 2, 2, 2]);
  });
});

describe("a field that the program works out", () => {
  const DAY = 'DATE \\@ "d MMMM yyyy"';
  const f = (): Uint8Array => file(para(run("On ") + field(DAY, "3 May 2026") + run(" at noon.")), para(run("Dear ") + field("MERGEFIELD Name \\* Upper", "«Name»") + run(",")), p("End."));
  it("shows its code where that sets the words, and stays as the words beside it change", async () => {
    expect(await words(f())).toEqual([`On ⟦field ${DAY}: "3 May 2026"⟧ at noon.`, 'Dear ⟦field MERGEFIELD Name \\* Upper: "«Name»"⟧,', "End."]);
    const s = await fill(f(), ["at noon", "at six"]);
    expect(partOf(s.file)).toContain(DAY);
  });
  it("goes where its words are written in its place, which the save says", async () => {
    const s = await fill(f(), [`⟦field ${DAY}: "3 May 2026"⟧`, "3 May 2026"]);
    expect([partOf(s.file).includes("DATE"), /DATE/u.test(s.told)]).toEqual([false, true]);
  });
  it("typed whole on another line is a copy of it, code and all, and goes with a rejection", () =>
    each([
      ["a new line", (t: string) => under("End.", `Seen ${t}.`)],
      ["a kept line", (t: string) => written(["End.", `End, ${t}.`])],
      ["a new table's cell", (t: string) => (l: string[]) => [...l.slice(0, -1), "", `| Seen | ${t} |`, "", ...l.slice(-1)]],
    ], async (_, typed) => {
      const r = await reviewed(f(), typed(`⟦field ${DAY}: "3 May 2026"⟧`));
      expect([r.pending, r.accepted, r.rejected].map((x) => partOf(x.file).split(DAY).length - 1)).toEqual([2, 2, 1]);
    }));
  it("typed whole goes with its line's place where the first loses it, and is refused where the text has none", async () => {
    const s = await fill(f(), [`On ⟦field ${DAY}: "3 May 2026"⟧ at`, "At"], ["End.", `End, ⟦field ${DAY}: "3 May 2026"⟧.`]);
    expect([partOf(s.file).split(DAY).length - 1, (await words(s.file)).at(-1)]).toEqual([1, `End, ⟦field ${DAY}: "3 May 2026"⟧.`]);
    const t = await saved(f(), under("End.", 'Fee ⟦field MERGEFIELD Fee: "«Fee»"⟧.'));
    expect(t.problems[0]?.at).toEqual({ file: "body.md", line: 4 });
  });
  it("takes a look written over its line in every run", async () => {
    const s = await saved(f(), (l) => l.map((x) => (x.includes("at noon") ? x.replace("On ", "[14 pt] On ") : x)));
    expect(partOf(s.file).slice(0, partOf(s.file).indexOf("Dear")).match(/<w:sz w:val="28"\/>/gu)?.length).toBeGreaterThanOrEqual(6);
  });
});
