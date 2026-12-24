// A caption put in, taken out or typed with another number: the save counts the captions of its series on, as Word
// counts them, tracked where the save is, and the references to them and the list of figures follow. A series whose
// numbers were not as Word counts them before the save is left as it is.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { twoFormBoxRun } from "./testing/text-boxes.ts";
import { begin, drawing, fld, para, run } from "./testing/toc.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const NEW = 'Figure ⟦field SEQ: "2"⟧: The ferry at low water';
const caption = (k: number, words: string, code = " SEQ Figure \\* ARABIC ", shown = `${k}`): string =>
  `<w:p><w:pPr><w:pStyle w:val="Caption"/></w:pPr><w:bookmarkStart w:id="${k}" w:name="_Ref700${k}"/>${run("Figure ")}${begin(code)}${run(shown)}${fld("end")}<w:bookmarkEnd w:id="${k}"/>${run(`: ${words}`)}</w:p>`;
const mention = (k: number, shown = `${k}`): string =>
  `<w:p>${run("It is the one in ")}${begin(` REF _Ref700${k} \\h `)}${run(`Figure ${shown}`)}${fld("end")}${run(".")}</w:p>`;
const BOATS = ["The quay", "The slip", "The boat house"];
const figures = (of: readonly string[] = BOATS): string => of.map((words, k) => caption(k + 1, words) + mention(k + 1)).join("");

const entry = (words: string, page: string): string => `${run(words)}<w:r><w:tab/></w:r>${run(page)}`;
/** A list of these figures as Word makes one, on its own field code. */
const listOf = (of: readonly string[]): string =>
  of
    .map(
      (words, k) =>
        `<w:p><w:pPr><w:pStyle w:val="TableofFigures"/></w:pPr>${k === 0 ? begin(' TOC \\h \\z \\c "Figure" ') : ""}${entry(`Figure ${k + 1}: ${words}`, "1")}${k === of.length - 1 ? fld("end") : ""}</w:p>`,
    )
    .join("");

/** Captions in text boxes, as Word sets one under a picture that text runs round: each stands in the file a second time, for older programs. */
const boxed = (shown: readonly number[]): string =>
  shown.map((n, k) => `<w:p>${twoFormBoxRun(caption(n, BOATS[k] ?? ""), caption(n, BOATS[k] ?? ""), 60 + k)}</w:p>`).join("");
const checked = async (...args: string[]): Promise<string[]> => (await runAo(["check", ...args], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- "));

/** The lines of the folder's body, each as the page has it. */
const lines = (file: string): string[] =>
  bodyLines(file)
    .filter((l) => l.startsWith("{"))
    .map((l) => l.replace(/^\{\w+\} (?:\[[^\]]*\] )?/u, "").replace(/⟦field \w+[^:]*: "([^"]*)"⟧/gu, "$1"))
    .filter((l) => l !== "");
const numbered = (file: string): string[] => lines(file).filter((l) => /^(?:Figure|It is)/u.test(l));

async function saved(file: string, edit: (body: string[]) => string[], ...how: string[]): Promise<string> {
  return drawnAs(null, file, edit, ...how);
}
/** The same where a layout draws the saved file on `pages`. */
async function drawnAs(pages: readonly (readonly string[])[] | null, file: string, edit: (body: string[]) => string[], ...how: string[]): Promise<string> {
  await runAo(["open", file, ...how], {});
  editBody(file, edit);
  const out = await runAo(["save", file], pages === null ? { PATH: "" } : drawing(pages));
  expect(out.exit, out.text).toBe(0);
  return out.text;
}
/** The caption `line` put in as one more under the line that holds `words`. */
const under = (words: string, line = NEW) => (body: string[]): string[] =>
  body.flatMap((l) => (l.includes(words) ? [l, `[Caption] ${line}`] : [l]));
const without = (words: string) => (body: string[]): string[] => body.filter((l) => !l.includes(words));

const COUNTED = [
  "Figure 1: The quay", "It is the one in Figure 1.", "Figure 2: The ferry at low water", "Figure 3: The slip",
  "It is the one in Figure 3.", "Figure 4: The boat house", "It is the one in Figure 4.",
];

describe("a save that changes the captions", () => {
  it("counts those after a new one on, and what refers to them", async () => {
    const file = wordFile("Boats.docx", figures());
    const text = await saved(file, under("in ⟦field REF: \"Figure 1\"⟧"));
    expect(text).toContain("this save changed the numbers of captions: body.md lines 4-6, Figure 2 to Figure 3, are now Figure 3 to Figure 4.");
    expect(text).toContain("every other block but for those numbers");
    expect(numbered(file)).toEqual(COUNTED);
    expect(mainXml(file)).not.toMatch(/<w:(?:ins|del) /u);
  });

  it("strikes the old number and writes the new one where the save is tracked", async () => {
    const file = wordFile("Boats.docx", figures());
    await saved(file, under("in ⟦field REF: \"Figure 1\"⟧"), "--track");
    expect(numbered(file)).toEqual(COUNTED);
    const struck = [...mainXml(file).matchAll(/<w:delText[^>]*>([^<]*)</gu)].map((m) => m[1]);
    expect(struck).toEqual(["2", "Figure 2", "3", "Figure 3"]);
  });

  it("counts the number of a simple field on, which ao check then reads as it shows", async () => {
    const simple = (k: number, words: string): string =>
      `<w:p><w:pPr><w:pStyle w:val="Caption"/></w:pPr>${run("Figure ")}<w:fldSimple w:instr=" SEQ Figure \\* ARABIC ">${run(`${k}`)}</w:fldSimple>${run(`: ${words}`)}</w:p>`;
    const file = wordFile("Boats.docx", BOATS.map((words, k) => simple(k + 1, words)).join(""));
    await saved(file, under("The quay"), "--track");
    expect(numbered(file)).toEqual(["Figure 1: The quay", "Figure 2: The ferry at low water", "Figure 3: The slip", "Figure 4: The boat house"]);
    expect((await runAo(["check", file], { PATH: "" })).text).toContain("nothing to mend found");
  });

  it("counts back after one taken out, and ao check misses no number", async () => {
    const file = wordFile("Boats.docx", figures([...BOATS, "The bell"]));
    const before = wordFile("Boats before.docx", figures([...BOATS, "The bell"]));
    await saved(file, (body) => without(": The slip")(without("Figure 2\"⟧.")(body)));
    expect(numbered(file)).toEqual([
      "Figure 1: The quay", "It is the one in Figure 1.", "Figure 2: The boat house", "It is the one in Figure 2.",
      "Figure 3: The bell", "It is the one in Figure 3.",
    ]);
    expect((await runAo(["check", file, "--against", before], { PATH: "" })).text).toContain("nothing to mend found");
  });

  it("counts in roman numbers and anew under each heading where the field asks for it", async () => {
    const own = " SEQ Figure \\* roman \\s 1 ";
    const file = wordFile(
      "Boats.docx",
      [para("The harbour", "Heading1"), caption(1, "The quay", own, "i"), caption(2, "The slip", own, "ii"), para("The river", "Heading1"), caption(3, "The weir", own, "i")].join(""),
    );
    await saved(file, under("The quay", 'Figure ⟦field SEQ Figure \\* roman \\s 1: "ii"⟧: The ferry at low water'));
    expect(numbered(file)).toEqual(["Figure i: The quay", "Figure ii: The ferry at low water", "Figure iii: The slip", "Figure i: The weir"]);
  });

  it("leaves numbers as they are that were not as Word counts them, or that a text box holds one of", async () => {
    const odd = wordFile("Boats.docx", caption(1, "The quay") + caption(2, "The slip", undefined, "7"));
    await saved(odd, under("The quay"));
    expect(numbered(odd)).toEqual(["Figure 1: The quay", "Figure 2: The ferry at low water", "Figure 7: The slip"]);
    const box = `<w:p><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:90pt;height:40pt"><v:textbox><w:txbxContent>${caption(3, "The bell")}</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>`;
    const boxed = wordFile("Boats.docx", caption(1, "The quay") + caption(2, "The slip") + box);
    await saved(boxed, under("The quay"));
    expect(numbered(boxed)).toEqual(["Figure 1: The quay", "Figure 2: The ferry at low water", "Figure 2: The slip"]);
  });
});

describe("a caption typed on a new line", () => {
  const LAST = ["Figure 4: The ferry at low water"];

  it("has a field like the others' for its number, typed as words or as one more than the last", async () => {
    for (const line of ["Figure 4: The ferry at low water", NEW.replace('"2"', '"4"')]) {
      const file = wordFile("Boats.docx", figures());
      await saved(file, under("in ⟦field REF: \"Figure 3\"⟧", line));
      expect(numbered(file).slice(-1)).toEqual(LAST);
      expect(mainXml(file).match(/SEQ Figure/gu)).toHaveLength(4);
    }
  });

  it("counts the others on where every number was typed as it should be after it", async () => {
    for (const how of [[], ["--track"]]) {
      const file = wordFile("Boats.docx", figures());
      const on = (l: string): string => l.replace(/(Figure (?:⟦field SEQ: ")?)([23])/u, (_, a: string, k: string) => `${a}${Number(k) + 1}`);
      await saved(file, (body) => under("in ⟦field REF: \"Figure 1\"⟧", "Figure 2: The ferry at low water")(body.map(on)), ...how);
      expect(numbered(file)).toEqual(COUNTED);
    }
  });

  it("counts with the captions of its own label", async () => {
    const tables = [caption(4, "The tides", " SEQ Table \\* ARABIC ", "1"), caption(5, "The tolls", " SEQ Table \\* ARABIC ", "2")].map((c) => c.replace("Figure ", "Table "));
    const file = wordFile("Boats.docx", figures() + tables.join(""));
    await saved(file, under("The tides", "Table ⟦field SEQ: \"2\"⟧: The crews"));
    expect(lines(file).filter((l) => /^(?:Figure|Table)/u.test(l))).toEqual([
      "Figure 1: The quay", "Figure 2: The slip", "Figure 3: The boat house", "Table 1: The tides", "Table 2: The crews", "Table 3: The tolls",
    ]);
  });

  it("stays words in a sentence, and where the captions are words", async () => {
    const file = wordFile("Boats.docx", figures());
    await saved(file, (body) => [...body.slice(0, -1), "Figure 3 shows the boat house.", ...body.slice(-1)]);
    expect(lines(file).at(-1)).toBe("Figure 3 shows the boat house.");
    expect(mainXml(file).match(/SEQ Figure/gu)).toHaveLength(3);
    const plain = wordFile("Boats.docx", para("Figure 1: The quay", "Caption") + para("The quay is old."));
    await saved(plain, under("The quay is old", "Figure 2: The slip"));
    expect(mainXml(plain)).not.toContain("SEQ");
  });
});

describe("a reference typed to a caption", () => {
  const shows = (xml: string): string => [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((m) => m[1]).join("");
  /** Each paragraph with these words, and the caption that each reference in it leads to. */
  const leads = (file: string, words: string): string[] => {
    const paras = mainXml(file).match(/<w:p>(?:(?!<\/w:p>).)*<\/w:p>/gsu) ?? [];
    return paras
      .filter((p) => shows(p).includes(words))
      .map((p) => {
        const names = [...p.matchAll(/ REF (\S+) /gu)].map((m) => m[1] ?? "");
        return [shows(p), ...names.map((x) => shows(paras.find((q) => q.includes(`w:name="${x}"`)) ?? ""))].join(" -> ");
      });
  };
  const two = (line: string, number: string) => (body: string[]): string[] =>
    under("in ⟦field REF: \"Figure 1\"⟧", `Figure ${number}: The ferry at low water`)(
      body.flatMap((l) => (l.includes("in ⟦field REF: \"Figure 1\"⟧") ? [line, l] : [l])),
    );

  it("leads to the new one though an old one had its number, as a field or as words, whatever number was typed", async () => {
    for (const number of ["2", "4"])
      for (const typed of [`⟦field REF: "Figure ${number}"⟧`, `Figure ${number}`])
        for (const how of [[], ["--track"]]) {
          const file = wordFile("Boats.docx", figures());
          await saved(file, two(`The ferry in ${typed} goes at noon.`, number), ...how);
          expect(numbered(file).filter((l) => l.startsWith("Figure"))).toEqual(COUNTED.filter((l) => l.startsWith("Figure")));
          expect(leads(file, "goes at noon")).toEqual(["The ferry in Figure 2 goes at noon. -> Figure 2: The ferry at low water"]);
        }
  });

  it("leads to an old one by the number it had, and stays words where it is another document's", async () => {
    const file = wordFile("Boats.docx", figures());
    await saved(file, two("The oars in Figure 3 are new, unlike Figure 3 of the old report.", "2"));
    expect(leads(file, "The oars")).toEqual(["The oars in Figure 4 are new, unlike Figure 3 of the old report. -> Figure 4: The boat house"]);
  });

  it("stays words where the document's own are", async () => {
    const file = wordFile("Boats.docx", caption(1, "The quay") + para("See Figure 1.") + caption(2, "The slip"));
    await saved(file, (body) => [...body.slice(0, -1), "The rails in Figure 2 are new.", ...body.slice(-1)]);
    expect(leads(file, "The rails")).toEqual(["The rails in Figure 2 are new."]);
  });
});

describe("the list of figures", () => {
  const LIST = ["Figure 1: The quay⇥1", "Figure 2: The ferry at low water⇥1", "Figure 3: The slip⇥1", "Figure 4: The boat house⇥1"];
  const listed = (file: string): string[] => lines(file).filter((l) => l.includes("⇥"));

  it("has the new caption and the numbers of the others, its other lines as they were", async () => {
    const file = wordFile("Boats.docx", listOf(BOATS) + figures());
    const text = await saved(file, under("in ⟦field REF: \"Figure 1\"⟧"));
    expect(text).toContain("The list of captions was updated to the captions; its page numbers were not checked, as no LibreOffice was found.");
    expect(listed(file)).toEqual(LIST);
    const styles = [...mainXml(file).matchAll(/<w:p>(?:(?!<\/w:p>).)*?w:val="TableofFigures"/gsu)];
    expect(styles).toHaveLength(4);
  });

  it("gives a caption that a page starts with that page", async () => {
    const file = wordFile("Boats.docx", listOf(BOATS) + figures());
    const [first, second] = [COUNTED.slice(0, 3), COUNTED.slice(3)];
    await drawnAs([[...LIST.map((l) => l.replace("⇥", " ")), ...first], second], file, under("in ⟦field REF: \"Figure 1\"⟧"));
    expect(listed(file)).toEqual(["Figure 1: The quay⇥1", "Figure 2: The ferry at low water⇥1", "Figure 3: The slip⇥2", "Figure 4: The boat house⇥2"]);
  });

  it("has one inserted line and the numbers struck where the save is tracked", async () => {
    const file = wordFile("Boats.docx", listOf(BOATS) + figures());
    await saved(file, under("in ⟦field REF: \"Figure 1\"⟧"), "--track");
    expect(listed(file)).toEqual(LIST);
    const list = mainXml(file).split('w:val="Caption"')[0] ?? "";
    expect([...list.matchAll(/<w:delText[^>]*>([^<]*)</gu)].map((m) => m[1])).toEqual(["2", "3"]);
  });

  it("is named by ao check where it was left behind its captions", async () => {
    const before = wordFile("Boats.docx", listOf(BOATS) + figures());
    const now = wordFile("Boats.docx", listOf(BOATS) + figures(["The quay", "The bell", "The slip", "The boat house"]));
    const { text } = await runAo(["check", now, "--against", before], { PATH: "" });
    expect(text.split("\n").filter((l) => l.startsWith("- "))).toEqual([
      '- the list of each figure: it lacks "The bell" and numbers "The slip" 2, not 3, "The boat house" 3, not 4. Write its entries again from the captions, each with its page.',
    ]);
  });
});

describe("ao check on captions that stand in text boxes", () => {
  it("counts each once, though the file holds its box twice", async () => {
    expect(await checked(wordFile("Boats.docx", boxed([1, 2, 3])))).toEqual([]);
    const wrong = wordFile("Boats.docx", boxed([1, 3, 2]));
    const line = "- the captions of each Figure: they count 1, 3, 2, not 1, 2, 3 on. Write each caption's number in its place's order, and those the text refers to with them.";
    expect(await checked(wrong)).toEqual([line]);
    expect(await checked(wrong, "--against", wordFile("Boats.docx", boxed([1, 2, 3])))).toEqual([line]);
  });
});

describe("ao check on captions whose numbers start anew", () => {
  it("says nothing where a caption of the series starts them, as an annex's first does", async () => {
    const [first, on] = [" SEQ Figure \\* ARABIC \\r 1 ", " SEQ Figure \\* ARABIC "];
    const annex = (code: string): string => figures(["The quay", "The slip"]) + para("Annex", "Heading1") + caption(4, "The bell", code, "1") + caption(5, "The tide board", on, "2");
    expect(await checked(wordFile("Boats.docx", annex(first)))).toEqual([]);
    expect(await checked(wordFile("Boats.docx", annex(on)))).toEqual([expect.stringContaining("the captions of each Figure: they count 1, 2, 1, 2, not 1, 2, 3 on")]);
  });
});
