// A list of contents brought up to date with a change is Word's own over the headings that it collects: it changes line
// by line, in the form its entries have, and is left alone, with a word why, where the file's own numbers say otherwise.
import { describe, expect, it } from "vitest";
import type { Edit } from "../index.ts";
import { each } from "../testing/each.ts";
import { changed, named } from "../testing/calls.ts";
import { file as fileOf, p, saved } from "../testing/word-folder.ts";
import { body, marks, turned } from "../testing/word-marks.ts";
import { caption, clauses } from "../testing/word-refs.ts";
import { entries, styled, toc, TOC_STYLES, type Entry } from "../testing/word-toc.ts";
import { field, para, partOf, run, table, word } from "../testing/word.ts";

const H1 = "Heading1";
const FULL = 'TOC \\o "1-3" \\h \\z \\u';
const HOUSE = ["Boats", "Oars", "Ropes"];
/** A file with a list of these entries over these blocks. */
const listed = (all: readonly Entry[], blocks: string, instr = FULL, styles = ""): Uint8Array => word(toc(all, instr) + blocks, { styles: `${TOC_STYLES}${styles}` });
const one = (words: string, page = "2"): Entry => [1, words, page];
const heads = (all: readonly string[], style = H1): string => all.map((h) => styled(style, h) + p(`The keeper sees to ${h}.`)).join("");
const house = (): Uint8Array => listed(HOUSE.map((h) => one(h)), heads(HOUSE));
/** The file changed at the lines that hold these words, its list of contents brought up to date. */
async function updated(f: Uint8Array, edits: readonly { readonly at: string; readonly text?: string; readonly after?: string }[], tracked = false) {
  const all: Edit[] = [];
  for (const { at, text, after } of edits) {
    const line = await named(f, at);
    all.push(after !== undefined ? { after: line, text: after } : text === undefined ? { remove: line } : { line, text });
  }
  return changed(f, all, { onlyAsked: false, tracked });
}
const NETS = { at: "The keeper sees to Oars.", after: "# Nets" };
const numbered = (id: string, more: string, level = 0): string =>
  `<w:style w:type="paragraph" w:customStyle="1" w:styleId="${id}"><w:name w:val="${id}"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="7"/></w:numPr>${more}</w:pPr></w:style>`;
/** Rules whose headings Word numbers, 1. and on, under a list of these entries. */
const rules = (all: readonly string[], instr = FULL, outline = '<w:outlineLvl w:val="0"/>'): Uint8Array =>
  clauses(toc(all.map((e) => one(e)), instr) + heads(HOUSE, "Rule"), { styles: `${TOC_STYLES}${numbered("Rule", outline)}` });
/** An entry whose number stands before a tab. */
const tabbed = (number: string, words: string): string => `${number}</w:t><w:tab/><w:t xml:space="preserve">${words}`;

describe("a list of contents", () => {
  it("has an entry for a heading put in, none for one taken out, and the new words of one renamed", async () => {
    const r = await updated(house(), [NETS, { at: "# Ropes" }, { at: "# Boats", text: "# Skiffs" }]);
    expect(await entries(r.file)).toEqual(["Skiffs⇥2", "Oars⇥2", "Nets⇥2"]);
  });
  it("moves an entry with its heading's level, and a paragraph's own level counts only where \\u asks for it", async () => {
    const r = await updated(listed([one("Boats"), [2, "Oars", "2"]], styled(H1, "Boats") + styled("Heading2", "Oars")), [{ at: "## Oars", text: "# Oars" }]);
    expect([await entries(r.file), partOf(r.file).match(/<w:pStyle w:val="TOC\d"/gu)?.map((x) => x.at(-2))]).toEqual([["Boats⇥2", "Oars⇥2"], ["1", "1"]]);
    const own = para(run("Slips"), { props: '<w:outlineLvl w:val="0"/>' });
    const at = async (instr: string, ...had: string[]) => entries((await updated(listed(had.map((h) => one(h)), heads(["Boats"]) + own, instr), [{ at: "# Boats", text: "[Heading 1] # Punts" }])).file);
    expect([await at(FULL, "Boats", "Slips"), await at('TOC \\o "1-3" \\h \\z', "Boats")]).toEqual([["Punts⇥2", "Slips⇥2"], ["Punts⇥2"]]);
  });
  it("collects a heading in a control and in a cell, and neither the list's own title nor one whose level is the text's", async () => {
    const inside = `<w:sdt><w:sdtContent>${styled(H1, "Skiffs")}</w:sdtContent></w:sdt>`;
    const cell = table([["x", "y"]]).replace(/<w:p>(?:(?!<\/w:p>).)*x(?:(?!<\/w:p>).)*<\/w:p>/u, styled(H1, "Berths"));
    const text = para(run("No heading"), { props: `<w:pStyle w:val="${H1}"/><w:outlineLvl w:val="9"/>` });
    const f = word(styled("TOCHeading", "Contents") + toc([one("Boats")]) + heads(["Boats"]) + inside + cell + text, { styles: TOC_STYLES });
    expect(await entries((await updated(f, [{ at: "# Boats", text: "# Punts" }])).file)).toEqual(["Punts", "Skiffs", "Berths"]);
  });
  it("of the part a bookmark marks takes a new heading of its part alone", async () => {
    const part = (name: string, id: number, h: string): string => `<w:bookmarkStart w:id="${id}" w:name="${name}"/>${heads([h])}<w:bookmarkEnd w:id="${id}"/>`;
    const f = word(toc([one("Oars")], 'TOC \\o "1-3" \\b PartB') + part("PartA", 1, "Boats") + part("PartB", 2, "Oars"), { styles: TOC_STYLES });
    expect(await entries((await updated(f, [{ at: "sees to Boats", after: "# Nets" }])).file)).toEqual(["Oars⇥2"]);
    expect(await entries((await updated(f, [{ at: "# Oars", after: "# Nets" }])).file)).toEqual(["Oars⇥2", "Nets"]);
  });
  it("in a content control is brought up to date like another", async () => {
    const f = word(`<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Table of Contents"/></w:docPartObj></w:sdtPr><w:sdtContent>${toc(HOUSE.map((h) => one(h)))}</w:sdtContent></w:sdt>${heads(HOUSE)}`, { styles: TOC_STYLES });
    expect(partOf((await updated(f, [NETS])).file).match(/<w:pStyle w:val="TOC1"/gu)).toHaveLength(4);
  });
  it("of the captions of one label has a new one, and the numbers of the others", async () => {
    const f = clauses(toc(HOUSE.map((w, k) => one(`Figure ${k + 1}: ${w}`)), 'TOC \\h \\z \\c "Figure"') + HOUSE.map((w, k) => caption(k + 1, w)).join(""), { styles: TOC_STYLES });
    const at = (await named(f, "⟧: Boats").catch(() => named(f, ": Boats")));
    const r = await changed(f, [{ after: at, text: "[Caption] Figure 2: Nets" }], { onlyAsked: false });
    expect(await entries(r.file)).toEqual(["Figure 1: Boats⇥2", "Figure 2: Nets⇥2", "Figure 3: Oars⇥2", "Figure 4: Ropes⇥2"]);
  });
  it("keeps the page break after its end", async () => {
    const PAGE = '<w:r><w:br w:type="page"/></w:r>';
    const f = word(toc(HOUSE.map((h) => one(h))).replace(/<\/w:p>$/u, `${PAGE}</w:p>`) + heads(HOUSE), { styles: TOC_STYLES });
    const { file: now } = await updated(f, [NETS, { at: "# Ropes" }]);
    const xml = partOf(now);
    expect(await entries(now)).toEqual(["Boats⇥2", "Oars⇥2", "Nets⇥2"]);
    expect(xml.slice(xml.indexOf('w:fldCharType="end"'), xml.indexOf(`w:val="${H1}"`))).toContain('<w:br w:type="page"/>');
  });
});

describe("the changes of a list in a tracked save", () => {
  it("are one entry put in and one struck, the others as they were, and both answers are whole lists", async () => {
    const f = rules(["1. Boats", "2. Oars", "3. Ropes"]);
    const r = await updated(f, [{ at: "sees to Boats.", after: "[Rule] Nets" }], true);
    const list = body(r.file).slice(0, body(r.file).lastIndexOf('w:val="TOC1"'));
    expect(await entries(r.file)).toEqual(["1. Boats⇥2", "2. Nets⇥2", "3. Oars⇥2", "4. Ropes⇥2"]);
    expect(list.match(/<w:delText[^>]*>[^<]*/gu)?.map((x) => x.replace(/^[^>]*>/u, ""))).toEqual(["2", "3"].slice(0, 1));
    const answer = async (choice: "accept" | "reject") => entries((await saved(r.file, turned(choice))).file);
    expect(await answer("accept")).toEqual(["1. Boats⇥2", "2. Nets⇥2", "3. Oars⇥2", "4. Ropes⇥2"]);
    expect(await answer("reject")).toEqual(["1. Boats⇥2", "2. Oars⇥2", "3. Ropes⇥2"]);
  });
  it("strike the entry alone of a heading that goes, the first and the last too, and leave a list that fits", async () => {
    for (const gone of ["Boats", "Ropes"]) {
      const r = await updated(house(), [{ at: `# ${gone}` }], true);
      expect(marks(body(r.file).split(`w:val="${H1}"`)[0] ?? "").filter((m) => m === "¶ del").length).toBeLessThanOrEqual(1);
      expect(await entries((await saved(r.file, turned("accept"))).file)).toEqual(HOUSE.filter((h) => h !== gone).map((h) => `${h}⇥2`));
    }
    const same = await updated(house(), [{ at: "sees to Oars.", text: "The keeper dries the oars." }], true);
    expect(marks(body(same.file).split(`w:val="${H1}"`)[0] ?? "")).toEqual([]);
  });
});

describe("the entries of a list keep the form they have", () => {
  const link = (h: string, k: number): string =>
    `<w:hyperlink w:anchor="_Toc${k}" w:history="1">${run(h)}<w:r><w:tab/></w:r>${field(`PAGEREF _Toc${k} \\h`, "2")}</w:hyperlink>`;
  it("a new one has a link to its heading and its page as a field, where the others have", async () => {
    const made = toc(HOUSE.map((h) => one(`@${h}@`, ""))).replace(/<w:r><w:t[^>]*>@(\w+)@<\/w:t><\/w:r>/gu, (_, h: string) => link(h, HOUSE.indexOf(h) + 1));
    const marked = HOUSE.map((h, k) => `<w:p><w:pPr><w:pStyle w:val="${H1}"/></w:pPr><w:bookmarkStart w:id="${k + 1}" w:name="_Toc${k + 1}"/>${run(h)}<w:bookmarkEnd w:id="${k + 1}"/></w:p>${p(`The keeper sees to ${h}.`)}`).join("");
    const r = await updated(word(made + marked, { styles: TOC_STYLES }), [NETS]);
    const xml = partOf(r.file);
    const to = /<w:bookmarkStart w:id="\d+" w:name="([^"]+)"\/><w:r><w:t[^>]*>Nets</u.exec(xml)?.[1] ?? "-";
    expect([xml.match(/PAGEREF \S+ \\h/gu)?.[2], new RegExp(`HYPERLINK \\\\l "${to}"|w:anchor="${to}"`, "u").test(xml)]).toEqual([`PAGEREF ${to} \\h`, true]);
  });
  it("has the numbers as its entries write them", () =>
    each([
      ["a number and a full stop", ["1. Boats", "2. Oars", "3. Ropes"], ["1. Boats⇥2", "2. Oars⇥2", "3. Nets⇥2", "4. Ropes⇥2"]],
      ["a number and a tab", [tabbed("1.", "Boats"), tabbed("2.", "Oars"), tabbed("3.", "Ropes")], ["1.⇥Boats⇥2", "2.⇥Oars⇥2", "3.⇥Nets⇥2", "4.⇥Ropes⇥2"]],
      ["a number with no full stop", [tabbed("1", "Boats"), tabbed("2", "Oars"), tabbed("3", "Ropes")], ["1⇥Boats⇥2", "2⇥Oars⇥2", "3⇥Nets⇥2", "4⇥Ropes⇥2"]],
      ["no number", HOUSE, ["Boats⇥2", "Oars⇥2", "Nets⇥2", "Ropes⇥2"]],
    ], async (_, was, now) => {
      const r = await updated(rules(was), [{ at: "sees to Oars.", after: "[Rule] Nets" }]);
      expect(await entries(r.file)).toEqual(now);
    }));
  it("and a number typed in the headings keeps the tab that the list has after it", async () => {
    const f = listed([one(tabbed("1.", "Boats")), one(tabbed("Schedule 1", "Fees"))], heads(["1. Boats", "Schedule 1 Fees"]));
    const r = await updated(f, [{ at: "sees to Schedule", after: "# Schedule 2 Keys" }]);
    expect(await entries(r.file)).toEqual(["1.⇥Boats⇥2", "Schedule 1⇥Fees⇥2", "Schedule 2⇥Keys"]);
  });
  it("and it takes in no heading of a kind that it had no entry for, and keeps those its switches do not collect", async () => {
    const signed = `${numbered("Rule", '<w:outlineLvl w:val="0"/>')}<w:style w:type="paragraph" w:customStyle="1" w:styleId="Signed"><w:name w:val="Signed"/><w:basedOn w:val="Rule"/><w:pPr><w:numPr><w:numId w:val="0"/></w:numPr></w:pPr></w:style>`;
    const f = clauses(toc(HOUSE.map((h, k) => one(`${k + 1}. ${h}`))) + heads(HOUSE, "Rule") + styled("Signed", "Signed for the house"), { styles: `${TOC_STYLES}${signed}` });
    const NOW = ["1. Boats⇥2", "2. Oars⇥2", "3. Nets⇥2", "4. Ropes⇥2"];
    expect(await entries((await updated(f, [{ at: "sees to Oars.", after: "[Rule] Nets" }])).file)).toEqual(NOW);
    const bare = rules(["1. Boats", "2. Oars", "3. Ropes"], 'TOC \\o "1-3" \\h \\z', "");
    expect(await entries((await updated(bare, [{ at: "sees to Oars.", after: "[Rule] Nets" }])).file)).toEqual(NOW);
  });
});

describe("a list is left as it is", () => {
  it("where it cannot tell what is in it", () =>
    each([
      ["where its numbers are not those the file's lists give, which is said", () => rules(["11. Boats", "12. Oars", "13. Ropes"]), "[Rule] Nets", ["renumbered", "contents_left"]],
      ["where the part it names has no bookmark", () => listed([one("Boats")], heads(HOUSE), 'TOC \\o "1-3" \\b Gone'), "# Nets", []],
    ], async (_, make, text, said) => {
      const f = make();
      const r = await updated(f, [{ at: "sees to Oars.", after: text }]);
      expect(await entries(r.file)).toEqual(await entries(f));
      expect(r.notes.map((n) => n.code)).toEqual(said);
    }));
  it("where the file has no heading for it and it shows Word's line for none", async () => {
    const f = listed([one("No table of contents entries found.", "")], p("Tides."));
    expect(await entries((await updated(f, [{ at: "Tides.", text: "Tides today." }])).file)).toEqual(["No table of contents entries found."]);
  });
});

describe("the lines of a list in the folder", () => {
  it("go all together or not at all", async () => {
    const f = fileOf(toc(HOUSE.map((h) => one(h))), heads(HOUSE));
    const some = await saved(f, (l) => l.filter((x) => !x.includes('TOC: "Oars')));
    expect([some.problems.map((x) => x.at?.line), (await entries(some.file ?? f)).length]).toEqual([[2], 3]);
    const all = await saved(f, (l) => l.filter((x) => !x.includes("⟦field TOC")));
    expect(partOf(all.file)).not.toContain("TOC \\o");
  });
});
