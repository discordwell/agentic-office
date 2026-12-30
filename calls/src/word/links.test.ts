// A link shows as [words](address): its address, its words and what it stands on change where the line writes them, it
// leads to a heading by the heading's words, and what a save cannot write leaves the link as it was, and says so.
import { describe, expect, it } from "vitest";
import { each } from "../testing/each.ts";
import { cell, file as fileOf, grid, p, saved, under, written } from "../testing/word-folder.ts";
import { reviewed, words } from "../testing/word-marks.ts";
import { over } from "../testing/over.ts";
import { refers, sectioned } from "../testing/word-sections.ts";
import { field, HEADING, link, marked, noteMark, para, partOf, run, textBox, word } from "../testing/word.ts";

const PLAN = "https://thrush.example/plan";
const LOFT = "https://thrush.example/loft";
const links = { rIdA: PLAN };
/** A paragraph with a link of these words between others. */
const see = (id = "rIdA", shown = "the plan"): string => para(run("See ") + link(id, run(shown)) + run(" first."));
const one = (more = ""): Uint8Array => word(see() + more, { links });
/** Each link of a part of the file, its words and where it leads: a field's too. */
function to(file: Uint8Array, part = "/word/document.xml"): string[][] {
  const at = part.replace("/word/", "/word/_rels/");
  const rels = `${at}.rels`;
  const xml = partOf(file, part).replace(/<w:del [^>]*>.*?<\/w:del>/gsu, "");
  const text = (x: string): string => x.replace(/<w:instrText.*?<\/w:instrText>|<[^>]*>/gsu, "");
  const made = [...xml.matchAll(/<w:hyperlink ([^>]*)>(.*?)<\/w:hyperlink>/gsu)].map((m) => {
    const id = /r:id="([^"]+)"/u.exec(m[1] ?? "")?.[1];
    const address = id === undefined ? `#${/w:anchor="([^"]+)"/u.exec(m[1] ?? "")?.[1]}` : new RegExp(`(?:Id="${id}"[^>]*Target="([^"]+)")|(?:Target="([^"]+)"[^>]*Id="${id}")`, "u").exec(partOf(file, rels))?.slice(1).find((x) => x !== undefined);
    return [text(m[2] ?? ""), address ?? "?"];
  });
  const fields = [...xml.matchAll(/HYPERLINK (\\l )?"([^"]*)".*?"separate"\/><\/w:r>(.*?)<w:r><w:fldChar w:fldCharType="end"/gsu)].map((m) => [text(m[3] ?? ""), `${m[1] === undefined ? "" : "#"}${m[2]}`]);
  return [...made, ...fields];
}
const readdress = written([PLAN, LOFT]);

describe("a link's address", () => {
  it("changes for that link alone where two share it, and with its words in one save", async () => {
    const s = await saved(one(see()), (l) => l.map((x, k) => (k === 0 ? x.replace(PLAN, LOFT).replace("the plan", "the loft") : x)));
    expect(to(s.file)).toEqual([["the loft", LOFT], ["the plan", PLAN]]);
  });
  it("changes wherever it stands", () =>
    each([
      ["a field's code", () => fileOf(para(run("See ") + field(`HYPERLINK "${PLAN}" \\o "Plan"`, "the plan"))), "/word/document.xml", '\\o "Plan"'],
      ["a cell", () => word(grid("", cell("x").replace(run("x"), link("rIdA", run("the plan")))), { links }), "/word/document.xml", ""],
      ["a header, by its own", () => over(sectioned(p("Tides."), refers("header", "H1"), { H1: para(link("rIdA", run("the plan"))) }), { "/word/_rels/H1.xml.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdA" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${PLAN}" TargetMode="External"/></Relationships>` }), "/word/H1.xml", ""],
      ["a text box, both its forms", () => word(para(run("Fees: ") + textBox(see())), { links }), "/word/document.xml", ""],
    ], async (_, make, part, kept) => {
      const s = await saved(make(), { "body.md": readdress, "header-footer.md": readdress });
      expect(new Set(to(s.file, part).map((x) => x.join(" ")))).toEqual(new Set([`the plan ${LOFT}`]));
      expect(partOf(s.file, part)).toContain(kept);
    }));
  it("in a tracked save changes directly, which the save says, while its words wait", async () => {
    const s = await saved(one(), written([PLAN, LOFT], ["See ", "Read "]), { tracked: true });
    expect([to(s.file), /link.*not tracked|not tracked.*link|no tracked change of a link/iu.test(s.told), partOf(s.file).includes("<w:ins ")]).toEqual([[["the plan", LOFT]], true, true]);
  });
  it("leads to a bookmark of the file by #name, and is refused where it has none or is no address", async () => {
    const f = one(para(marked("berths", 4, run("Berths"))));
    expect(to((await saved(f, written([PLAN, "#berths"]))).file)).toEqual([["the plan", "#berths"]]);
    for (const bad of ["#moorings", "the plan"]) {
      const s = await saved(f, written([`(${PLAN})`, `(${bad})`], ["first", "at once"]));
      expect([s.problems.length > 0 || /left as|not written/u.test(s.told), to(s.file ?? f)]).toEqual([true, [["the plan", PLAN]]]);
    }
  });
  it("is said where its new words read as another web address than it opens", async () => {
    const s = await saved(word(see("rIdA", "thrush.example/plan"), { links }), written(["[thrush.example/plan]", "[plover.example/rooms]"]));
    expect(s.told).toMatch(/read as another web address/u);
  });
});

describe("a new link", () => {
  it("goes on words the line has, and is made in the file's link style", async () => {
    const s = await saved(fileOf(p("Ask at the loft.")), written(["the loft", `[the loft](${LOFT})`]));
    expect([to(s.file), partOf(s.file, "/word/styles.xml").includes('w:styleId="Hyperlink"')]).toEqual([[["the loft", LOFT]], true]);
    expect(partOf(s.file)).toContain('<w:rStyle w:val="Hyperlink"/>');
  });
  it("stands in new words of any kind, and goes with them where a tracked save's change is rejected", () =>
    each([
      ["a new line", () => under("Ask.", `Read [the loft](${LOFT}).`)],
      ["a new item", () => under("Ask.", `- [the loft](${LOFT})`)],
      ["a new table's cell", () => (l: string[]) => [...l.slice(0, -1), "", "| a | b |", `| x | [the loft](${LOFT}) |`, "", ...l.slice(-1)]],
      ["words typed with it in a kept line", () => written(["Ask.", `Ask at [the loft](${LOFT}).`])],
    ], async (_, typed) => {
      const r = await reviewed(fileOf(p("Ask.")), typed());
      expect([to(r.pending.file), to(r.accepted.file), await words(r.rejected.file)]).toEqual([[["the loft", LOFT]], [["the loft", LOFT]], ["Ask."]]);
    }));
  it("stands in a new footnote", async () => {
    const f = word(para(run("Tides") + noteMark(1)), { footnotes: { 1: "At noon." } });
    const s = await saved(f, { "notes.md": written(["At noon", `At noon, see [the loft](${LOFT})`]) });
    expect(to(s.file, "/word/footnotes.xml")).toEqual([["the loft", LOFT]]);
  });
  it("on words of one's own pending insertion splits it, and stays or goes with it", async () => {
    const first = await saved(fileOf(p("Ask.")), written(["Ask.", "Ask at the loft."]), { tracked: true });
    const r = await reviewed(first.file, written(["the loft.", `[the loft](${LOFT}).`]));
    expect([to(r.accepted.file), to(r.rejected.file), await words(r.rejected.file)]).toEqual([[["the loft", LOFT]], [], ["Ask."]]);
  });
  it("takes in words beside a link where the line writes it round them", async () => {
    const s = await saved(one(), written([`[the plan](${PLAN}) first`, `[the plan first](${PLAN})`]));
    expect(to(s.file)).toEqual([["the plan first", PLAN]]);
  });
  it("a save cannot write is left out and said, and the line's other words are written", async () => {
    const s = await saved(fileOf(p("Ask.")), under("Ask.", "Read [the loft](the loft) today."));
    expect([to(s.file ?? fileOf(p(""))), /the loft/u.test(s.told)]).toEqual([[], true]);
  });
});

describe("a link taken off", () => {
  it("leaves its words without the link's look, all of them or a part", async () => {
    const styled = word(see().replace("<w:t ", '<w:t ').replace(run("the plan"), run("the plan").replace("<w:r>", '<w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr>')), { links });
    const s = await saved(styled, written([`[the plan](${PLAN})`, "the plan"]));
    expect([to(s.file), partOf(s.file).includes("Hyperlink"), await words(s.file)]).toEqual([[], false, ["See the plan first."]]);
    expect(to((await saved(styled, written([`[the plan](${PLAN})`, `the [plan](${PLAN})`]))).file)).toEqual([["plan", PLAN]]);
  });
  it("goes with its words where they are taken out, and comes back with them where that is rejected", async () => {
    const r = await reviewed(one(), written([`[the plan](${PLAN}) `, ""]));
    expect([to(r.accepted.file), to(r.rejected.file)]).toEqual([[], [["the plan", PLAN]]]);
  });
});

describe("a link that names a heading by its words", () => {
  const moorings = (more = ""): Uint8Array => fileOf(p("Ten berths are let."), para(run("Mooring fees"), { props: HEADING }), p("By the metre."), para(run("2.1 Winter storage"), { props: HEADING }), more);
  it("leads to it, by a bookmark the save puts there and says", async () => {
    const s = await saved(moorings(), written(["Ten berths", "[Ten berths](#mooring-fees)"]));
    expect([to(s.file), /body\.md line 2: bookmark/u.test(s.told)]).toEqual([[["Ten berths", "#mooring_fees"]], true]);
    expect(partOf(s.file)).toMatch(/w:name="mooring_fees"\/><w:r><w:t[^>]*>Mooring fees</u);
    const again = await saved(s.file, written(["By the metre", "[By the metre](#mooring-fees)"]));
    expect(partOf(again.file).match(/<w:bookmarkStart/gu)).toHaveLength(1);
  });
  it("leads to the heading whose words it names", () =>
    each([
      ["with a typed number, by its words with it or without", "#winter-storage", (l: string[]) => l],
      ["with a typed number", "#21-winter-storage", (l: string[]) => l],
      ["typed in the same save", "#rope-store", under("By the metre.", "# Rope store")],
      ["whose words the save changes, by the new ones", "#mooring-dues", written(["Mooring fees", "Mooring dues"])],
    ], async (_, name, more) => {
      const s = await saved(moorings(), (l) => written(["Ten berths", `[Ten berths](${name})`])(more(l)));
      const at = to(s.file)[0]?.[1]?.slice(1) ?? "-";
      expect(partOf(s.file)).toContain(`w:name="${at}"`);
    }));
  it("is left out and said where its name is no one heading's", () =>
    each([
      ["fits two headings", "#mooring-fees", para(run("Mooring fees"), { props: HEADING })],
      ["fits none", "#rates", ""],
    ], async (_, name, more) => {
      const s = await saved(moorings(more), written(["Ten berths are", `[Ten berths](${name}) were`]));
      expect([await words(s.file ?? moorings()).then((l) => l[0]), /The link on "Ten berths" was not written/u.test(s.told)]).toEqual(["Ten berths were let.", true]);
    }));
});

describe("a save that takes out a place", () => {
  const tide = para(marked("tide", 9, run("High water is at noon.")));
  const jump = (name: string, shown: string): string => `<w:hyperlink w:anchor="${name}">${run(shown)}</w:hyperlink>`;
  it("names what it is on, tracked too", () =>
    each([
      ["a link to it", para(run("See ") + jump("tide", "the tide") + run("."))],
      ["a field that shows it, in a cell", grid("", cell("x").replace(run("x"), field("REF tide \\h", "the tide"))) + p("End.")],
    ], async (_, blocks) => {
      for (const as of [{}, { tracked: true }])
        expect((await saved(fileOf(tide, blocks), (l) => l.slice(1), as)).told).toMatch(/this save took out/u);
    }));
  it("names no link that led nowhere before, that goes too, or that leads to the head of the file", async () => {
    const rest = para(run("Or ") + jump("moon", "the moon")) + para(run("Back ") + jump("_top", "up")) + para(run("See ") + jump("tide", "the tide"));
    expect((await saved(fileOf(tide, rest), (l) => l.filter((x) => !/High water|the tide/u.test(x)))).told).not.toMatch(/this save took out/u);
  });
});
