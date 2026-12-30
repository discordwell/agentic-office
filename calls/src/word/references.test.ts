// A live reference shows the number its clause has: a save that moves the numbers writes them into it, a number typed
// over it leads it to the clause of that number, and one typed in new words is live where it can mean one clause only.
import { describe, expect, it } from "vitest";
import { each } from "../testing/each.ts";
import { laidOut, p, saved, under, written, type SaveAs, type WordSaved } from "../testing/word-folder.ts";
import { reviewed, turned } from "../testing/word-marks.ts";
import { at, clauses, held, leads, pierRules, read, ref, refs } from "../testing/word-refs.ts";
import { field, noteMark, para, partOf, replaced, run, tracked } from "../testing/word.ts";

const live = (shown: string): string => `⟦field REF: "${shown}"⟧`;
type Lines = (lines: string[]) => string[];
const both = (...edits: readonly Lines[]): Lines => (lines) => edits.reduce((l, by) => by(l), lines);
/** A clause "Dogs" before "Swimming", which moves every later number one up. */
const dogs: Lines = (lines) => lines.flatMap((l) => (l.endsWith("Swimming") ? ["[Head] Dogs", l] : [l]));
const add = (text: string): Lines => under("tied at both ends.", `[Text] ${text}`);
const direct = (typed: Lines, as?: SaveAs): Promise<WordSaved> => saved(pierRules(), typed, as);
const line = async (file: Uint8Array, part: string): Promise<string> => (await read(file)).find((l) => l.includes(part))?.replace(/^\s*(?:- )?(?:⟨[^⟩]*⟩ )?/u, "") ?? "";
/** The words of the clause that the bookmark holds. */
const clauseOf = (file: Uint8Array, name = ""): string => {
  const xml = partOf(file);
  const id = new RegExp(`<w:bookmarkStart w:id="(\\d+)" w:name="${name}"/>`, "u").exec(xml)?.[1] ?? "-";
  return xml.slice(xml.indexOf(`w:name="${name}"/>`), xml.indexOf(`<w:bookmarkEnd w:id="${id}"/>`)).replace(/^[^>]*>|<[^>]*>/gu, "");
};

describe("a save that moves the numbers of clauses", () => {
  it("writes them into every reference, and says which; tracked, both answers have the numbers that hold then", async () => {
    const s = await direct(dogs);
    expect(await refs(s.file)).toEqual(["4", "5", "5", "4.1(b)", "4"]);
    expect(s.told).toMatch(/⟨2\.⟩ to ⟨3\.1⟩, are now ⟨3\.⟩ to ⟨4\.1⟩/u);
    const r = await reviewed(pierRules(), dogs);
    expect([await refs(r.pending.file), await refs(r.accepted.file)]).toEqual([await refs(s.file), await refs(s.file)]);
    expect(await refs(r.rejected.file)).toEqual(["3", "4", "4", "3.1(b)", "3"]);
  });
  it("follows a clause that moves, with the reference in it", async () => {
    const s = await direct((l) => {
      const k = l.findIndex((x) => x.endsWith("Lights"));
      return [...l.slice(0, 3), ...l.slice(k, k + 3), ...l.slice(3, k), ...l.slice(k + 3)];
    });
    expect([await refs(s.file), leads(s.file)]).toEqual([["4", "2", "4.1(b)", "2", "4"], ["_Ref103", "_Ref104", "_Ref131", "_Ref104", "_Ref103"]]);
  });
  it("writes it wherever the number stands", () =>
    each([
      ["a simple field", '<w:fldSimple w:instr=" REF _Ref103 \\r \\h "><w:r><w:t>3</w:t></w:r></w:fldSimple>'],
      ["a colleague's insertion", `<w:ins w:id="70" w:author="Tove Berg" w:date="2027-03-01T09:00:00Z">${run("Nets, as ")}${ref(103, "3")}${run(" says")}</w:ins>`],
      ["a colleague's new number", field("REF _Ref103 \\r \\h", "3").replace(run("3"), tracked("del", 71, "9") + tracked("ins", 72, "3"))],
      ["a sign of the direction before the number", field("REF _Ref103 \\r \\h", "3").replace(run("3"), `<w:r><w:rPr><w:cs/></w:rPr><w:t>\u200e</w:t></w:r>${run("3")}`)],
      ["a sign in the number's run", field("REF _Ref103 \\r \\h", "\u200e3")],
    ], async (_, runs) => {
      for (const as of [{}, { tracked: true }]) {
        const s = await saved(pierRules(para(run("Rods: ") + runs + run("."))), dogs, as);
        expect((await line(s.file, "Rods:")).replace("\u200e", "")).toMatch(/^Rods: (?:Nets, as )?4(?: says)?\.$/u);
      }
    }));
  it("writes them into a footnote's reference too", async () => {
    const f = pierRules(para(run("Rods") + noteMark(1)), { footnotes: { 1: "See clause @." } });
    const noted = replaced(f, "/word/footnotes.xml", (xml) => xml.replace(/<w:t[^>]*> See clause @\.<\/w:t><\/w:r>/u, `<w:t xml:space="preserve"> See clause </w:t></w:r>${ref(103, "3")}`));
    expect((await laidOut((await saved(noted, dogs)).file)).get("notes.md")).toContain(`See clause ${live("4")}`);
  });
  it("counts once a colleague's clause before it is decided", async () => {
    const mark = '<w:rPr><w:ins w:id="42" w:author="Tove Berg" w:date="2027-03-01T09:00:00Z"/></w:rPr>';
    const f = clauses(at("Head", tracked("ins", 41, "Oars")).replace("</w:pPr>", `${mark}</w:pPr>`) + at("Head", held(103, "Keys")) + para(run("As clause ") + ref(103, "2") + run(" says.")));
    const now = async (choice: "accept" | "reject") => refs((await saved(f, turned(choice))).file);
    expect([await now("accept"), await now("reject")]).toEqual([["2"], ["1"]]);
  });
});

describe("a number typed over a reference's", () => {
  const fee = (was: string, now: string): Lines => written([`A fee is due as clause ${live(was)}`, `A fee falls due as clause ${live(now)}`]);
  it("leads it to the clause of that number, which the save says, and which a tracked save's rejection takes back", async () => {
    const s = await direct(fee("3", "4"));
    expect([leads(s.file).at(-1), await line(s.file, "A fee")]).toEqual(["_Ref104", "A fee falls due as clause 4 asks."]);
    expect(s.told).toContain('its reference "3" leads to "4. Lights" now');
    const r = await reviewed(pierRules(), fee("3", "4"));
    expect([leads(r.accepted.file).at(-1), leads(r.rejected.file).at(-1)]).toEqual(["_Ref104", "_Ref103"]);
  });
  it("leads it to a clause that no reference named before", async () => {
    const s = await direct(fee("3", "4.1"));
    expect([(await refs(s.file)).at(-1), clauseOf(s.file, leads(s.file).at(-1))]).toEqual(["4.1", "The lamps are lit at dusk."]);
  });
  it("is right where its clause has it once the save is written", async () => {
    const s = await direct(both(fee("3", "4"), dogs));
    expect([(await refs(s.file)).at(-1), leads(s.file).at(-1), s.told.includes("leads to")]).toEqual(["4", "_Ref103", false]);
  });
  it("reads (a) in the clause its own stands in", async () => {
    const f = pierRules(at("Head", run("Nets")) + at("Text", run("A net may be used:")) + at("Item", run("by day; and")));
    const s = await saved(f, written([live("3.1(b)"), live("(a)")]));
    expect(clauseOf(s.file, leads(s.file)[3])).toBe("from the end; and");
  });
  it("of no clause leaves it, writes the rest of the line and says so", async () => {
    const s = await direct(fee("3", "44"));
    expect([await line(s.file, "A fee"), leads(s.file).at(-1)]).toEqual(["A fee falls due as clause 3 asks.", "_Ref103"]);
    expect(s.told).toMatch(/44.*was not written/u);
  });
  it("corrects one that showed an old number", async () => {
    const s = await saved(pierRules(para(run("Lamps, clause ") + ref(104, "9"))), written([live("9"), live("4")]));
    expect([(await refs(s.file)).at(-1), s.told.includes('its reference "9" reads "4" now')]).toEqual(["4", true]);
  });
  it("over a page field's is the number that field shows, each entry's its own", async () => {
    const entry = (words: string, id: number, page: string): string => para(run(`${words} on page `) + field(`PAGEREF _Ref${id} \\h`, page));
    const f = pierRules(entry("Rods", 103, "4") + entry("Lamps", 104, "5"));
    const s = await saved(f, (l) => l.map((x) => (x.includes("Rods on") ? x.replace('"4"', '"5"') : x.replace('page ⟦field PAGEREF: "5"', 'page ⟦field PAGEREF: "6"'))));
    expect([await line(s.file, "Rods on"), await line(s.file, "Lamps on")]).toEqual(["Rods on page 5", "Lamps on page 6"]);
    expect(partOf(s.file).match(/PAGEREF _Ref\d+/gu)).toEqual(["PAGEREF _Ref103", "PAGEREF _Ref104"]);
  });
});

describe("a reference in new words", () => {
  it("typed as a number or a field leads to the clause of its number", () =>
    each([
      ["as its field", `Rods are kept as clauses ${live("4.1")} and ${live("5")} say.`],
      ["plain", "Rods are kept as clauses 4.1 and 5 say."],
    ], async (_, text) => {
      for (const as of [{}, { tracked: true }]) {
        const s = await direct(add(text), as);
        expect(await refs(s.file)).toEqual(["3", "4", "4.1", "5", "4", "3.1(b)", "3"]);
        expect([clauseOf(s.file, leads(s.file)[2]), leads(s.file)[3]]).toEqual(["The lamps are lit at dusk.", "_Ref105"]);
        expect(s.told).toContain('its "5" is a live reference to "5. Fees" now');
      }
    }));
  it("is live in a kept line and in a new table's cell", async () => {
    const s = await direct(both(written(["at both ends", "at both ends, as clause 5 asks"]), (l) => [...l.slice(0, -1), "", "| Rule | Where |", "| Lamps | See clause 4 |", "", ...l.slice(-1)]));
    expect([leads(s.file)[2], leads(s.file).at(-1)]).toEqual(["_Ref105", "_Ref104"]);
  });
  it("reads the number as the save leaves it, and says which clause a plain one may mean where it moved", async () => {
    const s = await direct(both(add(`Rods are kept as clause ${live("5.1")} says.`), dogs));
    expect(clauseOf(s.file, leads(s.file)[2])).toBe("The lamps are lit at dusk.");
    const t = await direct(both(add("Rods are kept as clause 4 says."), dogs));
    expect(leads(t.file)).toHaveLength(5);
    expect(t.told).toContain(`write ${live("5")} for the first, or ${live("4")} for the second`);
  });
  it("stays words where it names no clause of the file", () =>
    each([
      ["another document's clause", "Read clause 4 of the old lease and clause 5 of the Slipways Act."],
      ["a number no clause has, or no number of one", "Read section 44 and clause 5% first."],
      ["the line's own label", "Clause 5: Fees again"],
    ], async (_, text) => {
      const s = await direct(add(text));
      expect([leads(s.file).length, await line(s.file, text)]).toEqual([5, text]);
    }));
  it("stays words in a document whose own references are, and where only an old phrase's number changed", async () => {
    const own = clauses(at("Head", run("Boats")) + at("Head", run("Fees, see clause 1.")) + p("End."));
    expect(leads((await saved(own, under("End.", "Rods are kept as clause 2 says."))).file)).toEqual([]);
    const f = pierRules(p("Lamps are as clause 4 says."));
    expect(leads((await saved(f, written(["as clause 4 says", "as clause 5 says"]))).file)).toHaveLength(5);
  });
  it("typed as a field of a number no clause has is the words it shows, and the save says so", async () => {
    const s = await direct(add(`See clauses ${live("44")} and ${live("5")}.`));
    expect([await line(s.file, "See clauses"), leads(s.file)[2]]).toEqual(["See clauses 44 and 5.", "_Ref105"]);
    expect(s.told).toMatch(/"44" stands there as words/u);
  });
});

describe("a number typed in ⟨ ⟩", () => {
  it("is taken where the save makes it so, and put right and said where the document numbers the line otherwise", async () => {
    const s = await direct(both(dogs, (l) => l.map((x) => x.replace("⟨5.⟩ Fees", "⟨6.⟩ Fees"))));
    expect(s.told).not.toMatch(/put right/u);
    const t = await direct(written(["⟨5.⟩ Fees", "⟨7.⟩ Fees"]));
    expect([t.told.includes("⟨7.⟩ typed was put right"), (await read(t.file)).includes("- ⟨5.⟩ Fees")]).toEqual([true, true]);
  });
  it("is taken off a new heading, and said, where the document numbers none", async () => {
    const s = await saved(clauses(p("Rakes hang here.")), (l) => ["# ⟨1⟩ Dowel", ...l]);
    expect([await read(s.file), /⟨1⟩ was taken off/u.test(s.told)]).toEqual([["# Dowel", "Rakes hang here."], true]);
  });
  it("makes new lines a numbered list", async () => {
    const s = await saved(clauses(p("Bring these.")), under("Bring these.", "- ⟨1.⟩ Chisel", "- ⟨2.⟩ Mallet"));
    expect(await read(s.file)).toEqual(["Bring these.", "- ⟨1.⟩ Chisel", "- ⟨2.⟩ Mallet"]);
  });
});
it("an item that moves or joins a list is said by the number it has there", async () => {
  const s = await direct((l) => [...l.slice(0, 7), l[8] ?? "", l[7] ?? "", ...l.slice(9)]);
  expect(s.told).toMatch(/moved "(?:from the end; and|after six\.)" here from line \d+, as item (?:\(a\)|\(b\)|3\.1\([ab]\))/u);
});
