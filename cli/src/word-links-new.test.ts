// Links on what a save adds to a Word file, a new line, a row, a table, a cell's paragraph and a note, and on a line that
// is moved; and a link that cannot be written, which leaves its line's other edits standing.
import { writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import {
  cell,
  decided,
  edited,
  link,
  linkedFile,
  linksIn,
  par,
  run,
  styled,
  wordsOf,
} from "./testing/word-links.ts";
import { partText } from "./testing/word-notes.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const ROOMS = "https://thrush.example/rooms";
const URLS = { rIdA: ROOMS };
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell(par(run("Stall")))}${cell(par(run("By the gate")))}</w:tr></w:tbl>`;

describe("a new line's link", () => {
  it("is made on its words, a list item's and one written with <u> too, and leads where the line says", async () => {
    const file = linkedFile("Yard notes.docx", par(run("Come early.")), {}, false);
    const saved = await edited(file, [
      [
        "Come early.",
        "Come early.\nSee [the plan](https://thrush.example/plan) first, or <u>[write](mailto:desk@thrush.example)</u>.\n- **[The fees](https://thrush.example/fees)**",
      ],
    ]);
    expect(saved.exit, saved.text).toBe(0);
    expect(linksIn(file)).toEqual([
      ["the plan", "https://thrush.example/plan"],
      ["write", "mailto:desk@thrush.example"],
      ["The fees", "https://thrush.example/fees"],
    ]);
    expect(styled(file)).toEqual(["the plan", "write", "The fees"]);
    expect(mainXml(file)).not.toContain("<w:u ");
  });

  it("goes with the line's words when a tracked save's insertion is rejected", async () => {
    const file = linkedFile("Yard notes.docx", par(run("Come early.")), {});
    const saved = await edited(
      file,
      [["Come early.", "Come early.\n[The plan](https://thrush.example/plan) is on the site."]],
      "--track",
    );
    expect(saved.exit, saved.text).toBe(0);
    expect(linksIn(file)).toEqual([["The plan", "https://thrush.example/plan"]]);
    expect(wordsOf(decided(file, "reject"))).toBe("Come early.");
    expect(wordsOf(decided(file, "accept"))).toBe("Come early.The plan is on the site.");
  });

  it("is made in a new row, in a cell's second paragraph and in a new table", async () => {
    const file = linkedFile(
      "Yard notes.docx",
      `${par(run("Stalls."))}${TABLE}${par(run("End."))}`,
      {},
    );
    const saved = await edited(file, [
      [
        "By the gate |",
        "By the gate |\n| Loft | See [the loft](https://thrush.example/loft) ¶ or [the barn](https://thrush.example/barn) |",
      ],
      ["End.", "End.\n| Paddock | [the paddock](https://thrush.example/paddock) |"],
    ]);
    expect(saved.exit, saved.text).toBe(0);
    expect(linksIn(file)).toEqual([
      ["the loft", "https://thrush.example/loft"],
      ["the barn", "https://thrush.example/barn"],
      ["the paddock", "https://thrush.example/paddock"],
    ]);
  });

  it("is made in a new table whose line says its cells' face, in that face", async () => {
    const file = linkedFile("Yard notes.docx", par(run("Stalls.")), {});
    const loft = "[the loft](https://thrush.example/loft)";
    const barn = "[See [the barn](https://thrush.example/barn)]{Cambria 12 pt}";
    const saved = await edited(file, [
      ["Stalls.", `Stalls.\n[Georgia 9 pt] ⟦table⟧\n| Loft | See ${loft} |\n| Barn | ${barn} |`],
    ]);
    expect(saved.exit, saved.text).toBe(0);
    expect(linksIn(file)).toEqual([
      ["the loft", "https://thrush.example/loft"],
      ["the barn", "https://thrush.example/barn"],
    ]);
    expect(styled(file)).toEqual(["the loft", "the barn"]);
    const look = (words: string): string =>
      new RegExp(`<w:rPr>((?:(?!</w:rPr>).)*)</w:rPr><w:t[^>]*>${words}<`, "u").exec(
        mainXml(file),
      )?.[1] ?? "";
    for (const words of ["Loft", "the loft"])
      expect(look(words), words).toMatch(/w:ascii="Georgia"[\s\S]*<w:sz w:val="18"\/>/u);
    expect(look("the barn")).toMatch(/w:ascii="Cambria"[\s\S]*<w:sz w:val="24"\/>/u);
  });

  it("stays on a line that is moved", async () => {
    const line = `Read <u>[the rules](${ROOMS})</u> first.`;
    const file = linkedFile(
      "Yard notes.docx",
      par(run("Read "), link("rIdA", "the rules"), run(" first.")) +
        par(run("Then come.")) +
        par(run("Bring boots.")),
      URLS,
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, (ls) => {
      const mine = ls.filter((l) => l.includes(line));
      return ls.flatMap((l) => (l.includes(line) ? [] : l.includes("Bring") ? [l, ...mine] : [l]));
    });
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(wordsOf(mainXml(file))).toBe("Then come.Bring boots.Read the rules first.");
    expect(linksIn(file)).toEqual([["the rules", ROOMS]]);
    expect(styled(file)).toEqual(["the rules"]);
  });

  it("is made in a new footnote's words, in the link's style, made where the file has none", async () => {
    const file = linkedFile("Yard notes.docx", par(run("The yard opens at six.")), {}, false);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, (ls) => ls.map((l) => l.replace("at six.", "at six[^1].")));
    writeFileSync(
      `${file}.ao/notes.md`,
      "[^1]: From [the yard's log](https://thrush.example/log), read in May.\n",
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(linksIn(file, "footnotes")).toEqual([["the yard's log", "https://thrush.example/log"]]);
    expect(partText(file, "/word/footnotes.xml")).toContain('<w:rStyle w:val="Hyperlink"/>');
    expect(partText(file, "/word/styles.xml")).toContain('w:styleId="Hyperlink"');
  });
});

describe("a link a save cannot write", () => {
  it("is left as the line had it and said, and the line's other edits are written", async () => {
    const file = linkedFile(
      "Yard notes.docx",
      par(run("Thrush members book at "), link("rIdA", "the rooms"), run(".")),
      URLS,
    );
    const saved = await edited(file, [
      ["Thrush members", "Plover members"],
      [`(${ROOMS})`, "(plover.example/rooms)"],
    ]);
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain("Some lines were not written");
    expect(saved.text).toContain('"plover.example/rooms" is no whole address');
    expect(wordsOf(mainXml(file))).toBe("Plover members book at the rooms.");
    expect(linksIn(file)).toEqual([["the rooms", ROOMS]]);
    // The line now lacks only its link: written with a whole address, it saves.
    editBody(file, (ls) => ls.map((l) => l.replace(ROOMS, "https://plover.example/rooms")));
    const again = await runAo(["save", file], {});
    expect(again.exit, again.text).toBe(0);
    expect(linksIn(file)).toEqual([["the rooms", "https://plover.example/rooms"]]);
  });

  it("leaves a new line's words plain, once", async () => {
    const file = linkedFile("Yard notes.docx", par(run("Come early.")), {});
    const saved = await edited(file, [
      ["Come early.", "Come early.\nSee <u>[the plan](the plan.pdf)</u>."],
    ]);
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain('The link on "the plan" was not written');
    expect(wordsOf(mainXml(file))).toBe("Come early.See the plan.");
    expect(mainXml(file)).not.toContain("<w:u ");
    const again = await runAo(["save", file], {});
    expect(again.exit, again.text).toBe(0);
    expect(wordsOf(mainXml(file))).toBe("Come early.See the plan.");
  });
});
