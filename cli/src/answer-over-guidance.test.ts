// An answer of several paragraphs typed in place of a form's grey guidance: every paragraph takes the look its words
// have, and none the grey of the guidance the save replaces, whether the form holds one such cell or many.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const GREY = '<w:rPr><w:color w:val="808080"/></w:rPr>';
const para = (text: string, look = ""): string =>
  `<w:p><w:r>${look}<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const row = (words: string): string =>
  `<w:tr>${words
    .split("|")
    .map((c) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${c}</w:tc>`)
    .join("")}</w:tr>`;
const table = (...rows: string[]): string =>
  `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid>${rows.map(row).join("")}</w:tbl>`;

/** The colour of each run that holds `words`, as the saved file has it; "" for none of its own. */
const colours = (file: string, words: readonly string[]): string[] => {
  const runs = [...mainXml(file, "/word/document.xml").matchAll(/<w:r[ >](?:(?!<\/w:r>)[\s\S])*<\/w:r>/gu)];
  return words.map((w) => {
    const run = runs.find((r) => r[0].includes(w))?.[0] ?? "no such run";
    return run === "no such run" ? run : (/<w:color w:val="(\w+)"/u.exec(run)?.[1] ?? "");
  });
};
async function answered(body: string, edit: (l: string) => string, flags: readonly string[]) {
  const file = wordFile("Orchard form.docx", `${body}${para("The end.")}`);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) => ls.flatMap((l) => edit(l).split("\n")));
  const out = await runAo(["save", file, ...flags], {});
  expect(out.exit, out.text).toBe(0);
  return { file, text: out.text };
}

const WORDS = ["First of it", "Second of it", "Third of it"];
/** The guidance's line, its words and the colour the line shows on them gone for the answer's paragraphs. */
const over = (words: string, between: string) => (l: string) =>
  l.includes(words)
    ? l
        .replace(/\[colour 808080\] /u, "")
        .replace(/\[([^\]]*)\]\{colour 808080\}/u, "$1")
        .replace(words, WORDS.map((w) => `${w}.`).join(between))
    : l;
const ask = (n: string): string => para(`Question ${n}: why should an orchard stand here, and who will look after it?`);

describe("an answer of three paragraphs in place of grey guidance", () => {
  for (const flags of [[], ["--track"]]) {
    const how = flags.length === 0 ? "" : ", tracked";
    it(`takes none of the grey in a cell${how}`, async () => {
      const { file, text } = await answered(
        table(ask("one"), para("Type your answer here.", GREY)),
        over("Type your answer here.", " ¶ "),
        flags,
      );
      expect(colours(file, WORDS)).toEqual(["", "", ""]);
      expect(text).not.toContain("(Normal · colour 808080)");
    });
    it(`takes none of the grey in the body${how}`, async () => {
      const { file } = await answered(
        `${ask("one")}${para("Type your answer here.", GREY)}`,
        over("Type your answer here.", "\n"),
        flags,
      );
      expect(colours(file, WORDS)).toEqual(["", "", ""]);
    });
  }

  it("takes none of the grey where the guidance above it is answered in the same save", async () => {
    const { file } = await answered(
      table(ask("one"), ask("two"), para("Say when.", GREY), para("Type your answer here.", GREY)),
      (l) => over("Type your answer here.", " ¶ ")(over("Say when.", " ¶ ")(l).replaceAll("of it", "in May")),
      [],
    );
    expect(colours(file, [...WORDS.map((w) => w.replace("of it", "in May")), ...WORDS])).toEqual(
      ["", "", "", "", "", ""],
    );
  });

  it("keeps the look of a paragraph a save changes in part", async () => {
    const blue = '<w:rPr><w:color w:val="1F3864"/></w:rPr>';
    const { file } = await answered(
      `${para("The orchard is old.", blue)}${ask("one")}${para("We prune the trees each winter and pick in autumn.", blue)}`,
      (l) => l.replace("each winter", "each March").replace(/^(.*pick in autumn.*)$/u, "$1\nThird of it."),
      [],
    );
    expect(colours(file, ["Third of it"])).toEqual(["1F3864"]);
  });
});

/** Both columns of a form, each question beside a box that holds the same guidance, and one box of three lines of it. */
const GUIDE = para("Type your answer here.", GREY);
const FORM = `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${["Aim", "Site", "People", "Cost"]
  .map((q) => row(`${para(q)}|${GUIDE}`))
  .join("")}${row(`${para("More")}|${GUIDE}${GUIDE}${GUIDE}`)}</w:tbl>`;
/** A save of `file` whose first box still holding guidance is answered in three paragraphs that name `box`. */
async function fill(file: string, box: string, flags: readonly string[]): Promise<string[]> {
  let left = true;
  editBody(file, (ls) =>
    ls.map((l) => {
      if (!left || !l.includes("Type your answer here.")) return l;
      left = false;
      return l.replace(
        /\[?Type your answer here\.(?:\]\{[^}]*\})?/u,
        WORDS.map((w) => w.replace("it", `${box}.`)).join(" ¶ "),
      );
    }),
  );
  const out = await runAo(["save", file, ...flags], {});
  expect(out.exit, out.text).toBe(0);
  return colours(file, WORDS.map((w) => w.replace("it", box)));
}

describe("a form most of whose words are grey guidance", () => {
  it("shows the grey on the guidance and not on the table's line", async () => {
    const file = wordFile("Orchard form.docx", `${FORM}${para("The end.")}`);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, (ls) => {
      expect(ls.find((l) => l.includes("⟦table"))).not.toContain("colour");
      expect(ls.find((l) => l.includes("Site"))).toMatch(/\| Site \| \[Type your answer here\.\]\{colour 808080\} \|$/u);
      return ls;
    });
  });

  for (const flags of [[], ["--track"]])
    it(`gets answers with none of the grey, one box a save${flags.length === 0 ? "" : ", tracked"}`, async () => {
      const file = wordFile("Orchard form.docx", `${FORM}${para("The end.")}`);
      expect((await runAo(["open", file], {})).exit).toBe(0);
      for (const box of ["Aim", "Site", "People", "Cost"])
        expect(await fill(file, box, flags), box).toEqual(["", "", ""]);
      expect(colours(file, ["Type your answer"])).toEqual(["808080"]);
    });

  it("gets a plain answer in a box that is a table of its own, and in the body under a heading", async () => {
    const ask = `<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>Why here?</w:t></w:r></w:p>`;
    const box = wordFile("Box.docx", `${ask}${table(GUIDE)}${ask}${table(GUIDE)}<w:p/>`);
    expect((await runAo(["open", box], {})).exit).toBe(0);
    expect(await fill(box, "Aim", [])).toEqual(["", "", ""]);
    const file = wordFile("Body.docx", `${ask}${GUIDE}${ask}${GUIDE}${ask}${GUIDE}`);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, (ls) => {
      const at = ls.findIndex((l) => l.includes("Type your answer here."));
      return ls.flatMap((l, i) => (i === at ? over("Type your answer here.", "\n")(l).split("\n") : [l]));
    });
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    expect(colours(file, WORDS)).toEqual(["", "", ""]);
  });
});

describe("the receipt of an answer whose line still writes the guidance's grey", () => {
  const SAID = "its new words are in the pale colour of the words they took the place of";
  const kept = (l: string): string => l.replace("Type your answer here.", "Pears and plums on the south wall.");
  it.each([
    ["in a cell", FORM],
    ["in the body", `${ask("one")}${GUIDE}`],
  ])("says so %s", async (_where, body) => {
    const { file, text } = await answered(body, kept, []);
    expect(colours(file, ["Pears and plums"])).toEqual(["808080"]);
    expect(text).toContain(SAID);
  });
  it("says nothing of a figure, of words changed in part, or of an answer written plain", async () => {
    const pale = `${ask("one")}${table(para("4.3 m", GREY), para("High water is at nine in the morning.", GREY), GUIDE)}`;
    const { text } = await answered(
      pale,
      (l) =>
        over("Type your answer here.", " ¶ ")(l).replace("4.3 m", "4.8 m").replace("at nine", "at ten"),
      [],
    );
    expect(text).toContain("4.8 m");
    expect(text).not.toContain(SAID);
  });
});

it("a table set by hand in a colour its text is read in shows it on its line, and reworded cells and new lines keep it", async () => {
  const navy = '<w:rPr><w:color w:val="1F3864"/></w:rPr>';
  const { file, text } = await answered(
    table(para("Pears by the wall", navy), para("Plums by the gate", navy)),
    (l) => {
      if (l.includes("⟦table")) expect(l).toContain("colour 1F3864");
      return l.replace("Plums by the gate", "First of it. ¶ Second of it.");
    },
    [],
  );
  expect(colours(file, WORDS.slice(0, 2))).toEqual(["1F3864", "1F3864"]);
  expect(text).not.toContain("made its style's colour");
});
