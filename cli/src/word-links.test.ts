// A link in a Word file changes by its line: the address in its ( ) is the address of that link alone, words written
// [words](address) become a link in the document's Hyperlink style, and words written without theirs keep their place
// and lose the link and its look. A link by a HYPERLINK field shows and changes as any other. Word tracks no change of
// a link, so a tracked save says that it is not.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, reopenedLines } from "./testing/files.ts";
import {
  addressesOf,
  bookmark,
  decided,
  link,
  linkedFile,
  linkField,
  linksIn,
  par,
  relationship,
  run,
  simpleLink,
} from "./testing/word-links.ts";
import { partText } from "./testing/word-notes.ts";
import { mainXml, wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const ROOMS = "https://thrush.example/rooms";
const FEES = "https://thrush.example/fees";
const URLS = { rIdA: ROOMS, rIdB: FEES };

/** The file opened, its body's lines edited by word pairs, and saved. */
async function edited(
  file: string,
  pairs: readonly (readonly [string, string])[],
  ...flags: string[]
): Promise<{ readonly exit: number; readonly text: string }> {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const all = bodyLines(file).join("\n");
  for (const [was] of pairs) expect(all).toContain(was);
  editBody(file, (ls) => ls.map((l) => pairs.reduce((s, [was, now]) => s.replace(was, now), l)));
  return runAo(["save", file, ...flags], {});
}
const wordsOf = (xml: string): string =>
  [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu)].map((m) => m[1]).join("");
/** The runs of a file's body that carry a link's style, by their words. */
const styled = (file: string): string[] =>
  [...mainXml(file).matchAll(/<w:r(?: [^>]*)?>(?:(?!<\/w:r>)[\s\S])*?<\/w:r>/gu)]
    .filter((m) => m[0].includes('w:rStyle w:val="Hyperlink"'))
    .map((m) => wordsOf(m[0]));

describe("a link's address", () => {
  it("changes for that link alone where two links share one relationship", async () => {
    const file = linkedFile(
      "Tack room.docx",
      par(run("Book "), link("rIdA", "a stall"), run(" or "), link("rIdA", "a loft"), run(".")),
      URLS,
    );
    const saved = await edited(file, [
      [`[a stall](${ROOMS})`, "[a stall](https://thrush.example/stalls)"],
    ]);
    expect(saved.exit, saved.text).toBe(0);
    expect(linksIn(file)).toEqual([
      ["a stall", "https://thrush.example/stalls"],
      ["a loft", ROOMS],
    ]);
    expect(saved.text).toContain('link on "a stall" set to https://thrush.example/stalls');
    expect(saved.text).not.toContain("not tracked");
  });

  it("changes with the line's words in one save, and leaves no relationship to the old address", async () => {
    const file = linkedFile(
      "Tack room.docx",
      par(run("Thrush members book at "), link("rIdA", "thrush.example/rooms"), run(".")),
      { rIdA: ROOMS },
    );
    const saved = await edited(file, [
      ["Thrush members", "Plover members"],
      [
        `<u>[thrush.example/rooms](${ROOMS})</u>`,
        "[plover.example/rooms](https://plover.example/rooms)",
      ],
    ]);
    expect(saved.exit, saved.text).toBe(0);
    expect(wordsOf(mainXml(file))).toBe("Plover members book at plover.example/rooms.");
    expect(linksIn(file)).toEqual([["plover.example/rooms", "https://plover.example/rooms"]]);
    expect(addressesOf(file)).toEqual(["https://plover.example/rooms"]);
    expect(styled(file).join("")).toBe("plover.example/rooms");
    expect(mainXml(file)).not.toContain("<w:u ");
  });

  it("changes in a HYPERLINK field's code, complex or simple, and keeps its other switches", async () => {
    const file = linkedFile(
      "Tack room.docx",
      par(
        run("See "),
        linkField(`HYPERLINK "${FEES}" \\o "Fees of the year"`, "the fees"),
        run("."),
      ) + par(run("Or "), simpleLink(`HYPERLINK &quot;${ROOMS}&quot;`, "the rooms"), run(".")),
      {},
    );
    const saved = await edited(
      file,
      [
        [`[the fees](${FEES})`, "[the fees](https://thrush.example/fees-new)"],
        [`[the rooms](${ROOMS})`, "[the rooms](mailto:desk@thrush.example)"],
      ],
      "--track",
    );
    expect(saved.exit, saved.text).toBe(0);
    const xml = mainXml(file);
    expect(xml).toMatch(
      /<w:instrText[^>]*> HYPERLINK "https:\/\/thrush\.example\/fees-new" \\o "Fees of the year" <\/w:instrText>/u,
    );
    expect(xml).toMatch(/w:instr=" HYPERLINK &quot;mailto:desk@thrush\.example&quot; "/u);
    expect((await reopenedLines(file)).join("\n")).toContain(
      "[the fees](https://thrush.example/fees-new)",
    );
  });

  it("is said not to be tracked in a tracked save, whose words are", async () => {
    const file = linkedFile(
      "Tack room.docx",
      par(run("Book at "), link("rIdA", "the rooms"), run(".")),
      URLS,
    );
    const saved = await edited(
      file,
      [
        ["Book at", "Reserve at"],
        [`(${ROOMS})`, "(https://thrush.example/lofts)"],
      ],
      "--track",
    );
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.text).toMatch(
      /link on "the rooms" set to https:\/\/thrush\.example\/lofts \(not tracked: Word records no change of a link\)/u,
    );
    expect(mainXml(file)).toMatch(/<w:del [\s\S]*Book[\s\S]*<w:ins [\s\S]*Reserve/u);
    expect(linksIn(file)).toEqual([["the rooms", "https://thrush.example/lofts"]]);
  });

  it("leads to a bookmark of the file by #name, and to none the file lacks", async () => {
    const make = (): string =>
      linkedFile(
        "Tack room.docx",
        par(bookmark(1, "Rules", run("Rules of the yard"))) +
          par(run("Read "), link("rIdA", "the rules"), run(".")),
        URLS,
      );
    const file = make();
    const saved = await edited(file, [[`(${ROOMS})`, "(#Rules)"]]);
    expect(saved.exit, saved.text).toBe(0);
    expect(linksIn(file)).toEqual([["the rules", "#Rules"]]);
    const other = make();
    const refused = await edited(other, [[`(${ROOMS})`, "(#Prices)"]]);
    expect(refused.exit).toBe(1);
    expect(refused.text).toContain('no bookmark named "Prices"');
    expect(linksIn(other)).toEqual([["the rules", ROOMS]]);
  });

  it("changes in a table's cell", async () => {
    const cell = (inner: string): string =>
      `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;
    const file = linkedFile(
      "Tack room.docx",
      `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell(par(run("Stall")))}${cell(par(run("See "), link("rIdA", "the plan"), run(" first")))}</w:tr></w:tbl>${par(run("End."))}`,
      URLS,
    );
    const saved = await edited(file, [[`(${ROOMS})`, "(https://thrush.example/plan)"]]);
    expect(saved.exit, saved.text).toBe(0);
    expect(linksIn(file)).toEqual([["the plan", "https://thrush.example/plan"]]);
  });

  it("changes in a header, whose own relationship it is", async () => {
    const file = wordFileWithParts(
      "Tack room.docx",
      `${par(run("Stalls."))}<w:sectPr><w:headerReference w:type="default" r:id="rIdHead"/><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>`,
      [
        {
          id: "rIdHead",
          file: "header1.xml",
          kind: "header",
          blocks: par(run("Yard: "), link("rIdA", "our site")),
          rels: relationship("rIdA", ROOMS),
        },
      ],
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const path = `${file}.ao/header-footer.md`;
    writeFileSync(
      path,
      readFileSync(path, "utf8").replace(`(${ROOMS})`, "(https://plover.example/)"),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(linksIn(file, "header1")).toEqual([["our site", "https://plover.example/"]]);
  });

  it("is refused by its words where it is no address", async () => {
    const file = linkedFile(
      "Tack room.docx",
      par(run("Book at "), link("rIdA", "the rooms"), run(".")),
      URLS,
    );
    const saved = await edited(file, [[`(${ROOMS})`, "(thrush.example/lofts)"]]);
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain(
      'The link on "the rooms" was not written: "thrush.example/lofts" is no whole address',
    );
    expect(saved.text).toContain("https://");
    expect(linksIn(file)).toEqual([["the rooms", ROOMS]]);
  });
});

describe("a new link", () => {
  it("goes on words the line has, in Word's Hyperlink style, made where the file has none", async () => {
    const file = linkedFile(
      "Yard notes.docx",
      par(run("Our yard rules are on the site.")),
      {},
      false,
    );
    const saved = await edited(file, [
      ["yard rules", "[yard rules](https://thrush.example/rules)"],
    ]);
    expect(saved.exit, saved.text).toBe(0);
    expect(linksIn(file)).toEqual([["yard rules", "https://thrush.example/rules"]]);
    expect(styled(file)).toEqual(["yard rules"]);
    const style = /<w:style [^>]*w:styleId="Hyperlink"[\s\S]*?<\/w:style>/u.exec(
      partText(file, "/word/styles.xml"),
    );
    expect(style?.[0]).toMatch(
      /<w:color w:val="[0-9A-F]{6}" w:themeColor="hyperlink"\/><w:u w:val="single"\/>/u,
    );
    expect(style?.[0]).not.toContain("w:qFormat");
    expect(wordsOf(mainXml(file))).toBe("Our yard rules are on the site.");
  });

  it("goes on words typed with it, inside the tracked insertion that adds them", async () => {
    const file = linkedFile("Yard notes.docx", par(run("Our yard rules are here.")), {});
    const saved = await edited(
      file,
      [["are here", "are here, with [the price list](mailto:desk@thrush.example) by post"]],
      "--track",
    );
    expect(saved.exit, saved.text).toBe(0);
    expect(linksIn(file)).toEqual([["the price list", "mailto:desk@thrush.example"]]);
    const inside = /<w:hyperlink [^>]*>([\s\S]*?)<\/w:hyperlink>/u.exec(mainXml(file))?.[1] ?? "";
    expect(inside).toMatch(/^<w:ins [\s\S]*<\/w:ins>$/u);
    expect(mainXml(file)).not.toMatch(/<w:ins (?:(?!<\/w:ins>)[\s\S])*<w:hyperlink/u);
    expect(wordsOf(decided(file, "reject"))).toBe("Our yard rules are here.");
  });

  it("takes in words beside a link, and a link's words typed on stand in it or outside it as the line writes", async () => {
    const make = (): string =>
      linkedFile(
        "Yard notes.docx",
        par(run("See "), link("rIdA", "the plan"), run(" and the map.")),
        URLS,
      );
    const wider = make();
    const one = await edited(wider, [
      [`[the plan](${ROOMS})</u> and the map`, `[the plan and the map](${ROOMS})</u>`],
    ]);
    expect(one.exit, one.text).toBe(0);
    expect(linksIn(wider)).toEqual([["the plan and the map", ROOMS]]);
    const beside = make();
    const two = await edited(beside, [["</u> and", "</u> of today and"]]);
    expect(two.exit, two.text).toBe(0);
    expect(linksIn(beside)).toEqual([["the plan", ROOMS]]);
    expect(styled(beside)).toEqual(["the plan"]);
  });
});

describe("a link taken off", () => {
  it("leaves its words, without the link's style and underline, though the line keeps its <u>", async () => {
    for (const now of ["the plan", "<u>the plan</u>"]) {
      const file = linkedFile(
        "Yard notes.docx",
        par(run("See "), link("rIdA", "the plan"), run(" here.")),
        URLS,
      );
      const saved = await edited(file, [[`<u>[the plan](${ROOMS})</u>`, now]]);
      expect(saved.exit, saved.text).toBe(0);
      expect(saved.text).toContain('link taken off "the plan"');
      expect(linksIn(file)).toEqual([]);
      expect(styled(file)).toEqual([]);
      expect(mainXml(file)).not.toContain("<w:u ");
      expect(wordsOf(mainXml(file))).toBe("See the plan here.");
    }
  });

  it("goes from a part of its words, and the rest keeps it", async () => {
    const file = linkedFile(
      "Yard notes.docx",
      par(linkField(`HYPERLINK "${FEES}"`, "the fees of the yard")),
      {},
    );
    const saved = await edited(file, [
      [`<u>[the fees of the yard](${FEES})</u>`, `the <u>[fees](${FEES})</u> of the yard`],
    ]);
    expect(saved.exit, saved.text).toBe(0);
    const lines = (await reopenedLines(file)).join("\n");
    expect(lines).toContain(`the <u>[fees](${FEES})</u> of the yard`);
    expect(styled(file)).toEqual(["fees"]);
  });

  it("goes with its words where they are deleted", async () => {
    const file = linkedFile(
      "Yard notes.docx",
      par(run("Ask at the desk. "), link("rIdA", "Our plan"), run(" is old.")),
      URLS,
    );
    const saved = await edited(file, [[`<u>[Our plan](${ROOMS})</u> is old.`, "Come early."]]);
    expect(saved.exit, saved.text).toBe(0);
    expect(linksIn(file)).toEqual([]);
    expect(wordsOf(mainXml(file))).toBe("Ask at the desk. Come early.");
  });
});
