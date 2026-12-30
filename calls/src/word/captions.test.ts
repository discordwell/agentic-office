// The numbers of captions as Word counts them: a caption put in or taken out counts the others on, with what refers to
// them and the list of figures, and one typed on a new line is counted as the document's others are.
import { describe, expect, it } from "vitest";
import { each } from "../testing/each.ts";
import { p, saved, under } from "../testing/word-folder.ts";
import { reviewed, turned } from "../testing/word-marks.ts";
import { at, caption, clauses, leads, read, seen } from "../testing/word-refs.ts";
import { field, HEADING, marked, para, partOf, run, textBox } from "../testing/word.ts";

const BOATS = ["The quay", "The slip", "The boat house"];
const boats = (more = "", code?: string, shown?: readonly string[]): Uint8Array =>
  clauses(BOATS.map((words, k) => caption(k + 1, words, code, shown?.[k]) + seen(k + 1, shown?.[k])).join("") + more);
const ferry = (typed = 'Figure ⟦field SEQ: "2"⟧: The ferry') => under('See ⟦field REF: "Figure 1"⟧', `[Caption] ${typed}`);
const COUNTED = ["Figure 1: The quay", "See Figure 1.", "Figure 2: The ferry", "Figure 3: The slip", "See Figure 3.", "Figure 4: The boat house", "See Figure 4."];

describe("a caption", () => {
  it("put in counts those after it on, and what refers to them, which the save says; tracked, both answers hold", async () => {
    const s = await saved(boats(), ferry());
    expect([await read(s.file), /Figure 2 to Figure 3, are now Figure 3 to Figure 4/u.test(s.told)]).toEqual([COUNTED, true]);
    const r = await reviewed(boats(), ferry());
    expect([await read(r.pending.file), await read(r.accepted.file), await read(r.rejected.file)]).toEqual([COUNTED, COUNTED, await read(boats())]);
  });
  it("taken out counts them back", async () => {
    const s = await saved(boats(), (l) => l.filter((x) => !x.includes("The slip") && !x.includes("Figure 2")));
    expect(await read(s.file)).toEqual(["Figure 1: The quay", "See Figure 1.", "Figure 2: The boat house", "See Figure 2."]);
  });
  it("typed with its number or a field is counted as the others are, by a field of its own", () =>
    each([
      ["as words", "Figure 2: The ferry"],
      ["with one more than the last", "Figure 4: The ferry"],
    ], async (_, typed) => {
      const s = await saved(boats(), ferry(typed));
      expect([await read(s.file), partOf(s.file).match(/SEQ Figure/gu)?.length]).toEqual([COUNTED, 4]);
    }));
  it("counts with those of its own label, and in the numbers they show", async () => {
    const f = clauses(caption(1, "The quay") + at("Caption", run("Table ") + field("SEQ Table \\* ARABIC", "1") + run(": Tides")));
    expect(await read((await saved(f, under("The quay", "[Caption] Table 1: Fees"))).file)).toEqual(["Figure 1: The quay", "Table 1: Fees", "Table 2: Tides"]);
    const roman = boats("", "SEQ Figure \\* ROMAN", ["I", "II", "III"]);
    expect((await read((await saved(roman, under("⟧: The quay", '[Caption] Figure ⟦field SEQ Figure \\* ROMAN: "II"⟧: The ferry'))).file)).filter((l) => l.startsWith("Fig"))).toEqual(["Figure I: The quay", "Figure II: The ferry", "Figure III: The slip", "Figure IV: The boat house"]);
  });
  it("stays words in a sentence, and where the document's own are words", async () => {
    const s = await saved(boats(p("Ask.")), under("Ask.", "Figure 4 shows the ferry."));
    expect(partOf(s.file).match(/SEQ Figure/gu)).toHaveLength(3);
    const t = await saved(clauses(at("Caption", run("Figure 1: The quay"))), under("The quay", "[Caption] Figure 2: The ferry"));
    expect(partOf(t.file)).not.toContain("SEQ");
  });
  it("leaves the numbers as they are where they were not as Word counts them, or a text box holds one", async () => {
    const odd = boats("", undefined, ["1", "5", "7"]);
    expect((await read((await saved(odd, ferry())).file)).slice(3)).toEqual((await read(odd)).slice(2));
    const boxed = clauses(caption(1, "The quay") + para(run("Seen: ") + textBox(caption(2, "The slip"))) + caption(3, "The boat house"));
    expect((await read((await saved(boxed, under("The quay", "[Caption] Figure 2: The ferry"))).file)).at(-1)).toBe("Figure 3: The boat house");
  });
  it("is led to by a reference typed with it, and an old one by the number it had", async () => {
    const s = await saved(boats(p("Ask.")), (l) => under("Ask.", 'The ferry is ⟦field REF: "Figure 2"⟧, the boat house Figure 3.')(ferry()(l)));
    expect((await read(s.file)).at(-1)).toBe("The ferry is Figure 2, the boat house Figure 4.");
    expect(leads(s.file).at(-1)).toBe("_Ref703");
  });
  it("counts on where a colleague's before it is rejected", async () => {
    const mark = '<w:rPr><w:ins w:id="42" w:author="Tove Berg" w:date="2027-03-01T09:00:00Z"/></w:rPr></w:pPr>';
    const theirs = at("Caption", `<w:ins w:id="43" w:author="Tove Berg" w:date="2027-03-01T09:00:00Z">${run("Figure ")}${field("SEQ Figure \\* ARABIC", "1")}${run(": The jetty")}</w:ins>`).replace("</w:pPr>", mark);
    const f = clauses(theirs + caption(2, "The slip") + seen(2));
    expect(await read((await saved(f, turned("reject"))).file)).toEqual(["Figure 1: The slip", "See Figure 1."]);
  });
});

describe("captions numbered by chapter", () => {
  let id = 0;
  const chapter = (words: string): string => para(run(words), { props: `${HEADING}<w:numPr><w:ilvl w:val="0"/><w:numId w:val="7"/></w:numPr>` });
  const figure = (of: string, k: number, words: string): string => {
    const name = `_Ref80${++id}`;
    return at("Caption", marked(name, id, `${run("Figure ")}${field("STYLEREF 1 \\s", of)}${run("-")}${field("SEQ Figure \\* ARABIC \\s 1", `${k}`)}`) + run(`: ${words}`)) + para(run("See ") + field(`REF ${name} \\h`, `Figure ${of}-${k}`) + run("."));
  };
  const river = (second = "2"): Uint8Array => clauses(chapter("The quay") + figure("1", 1, "The steps") + chapter("The slip") + figure(second, 1, "The rails"));
  const all = async (f: Uint8Array) => (await read(f)).filter((l) => /^(?:Figure|See)/u.test(l));
  it("count on in their chapter after a new one", () =>
    each([
      ["as its fields", 'Figure ⟦field STYLEREF: "2"⟧-⟦field SEQ: "1"⟧: The cradle'],
      ["as words", "Figure 2-1: The cradle"],
    ], async (_, typed) => {
      const s = await saved(river(), (l) => l.flatMap((x) => (x.includes("The rails") ? [`[Caption] ${typed}`, x] : [x])));
      expect(await all(s.file)).toEqual(["Figure 1-1: The steps", "See Figure 1-1.", "Figure 2-1: The cradle", "Figure 2-2: The rails", "See Figure 2-2."]);
    }));
  it("follow the chapter's number, and stay where the file's were not as Word counts them", async () => {
    const first = (l: string[]) => [`${l[0]?.replace(/^\{\w+\} /u, "").replace("The quay", "Rules").replace(/⟨[^⟩]*⟩ /u, "")}`, ...l];
    expect(await all((await saved(river(), first)).file)).toEqual(["Figure 2-1: The steps", "See Figure 2-1.", "Figure 3-1: The rails", "See Figure 3-1."]);
    expect(await all((await saved(river("7"), first)).file)).toContain("Figure 7-1: The rails");
  });
});
