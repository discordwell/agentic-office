// Lines of a Word file written with anchors of the agent's own making, {q1aaaa}: one no line of the document has is no
// anchor, and its line is new, said once for all; one a sign off that of a line that is on no line now is that line.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { newFile } from "./testing/new-file.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, props = "", look = ""): string =>
  `<w:p>${props === "" ? "" : `<w:pPr>${props}</w:pPr>`}<w:r>${look === "" ? "" : `<w:rPr>${look}</w:rPr>`}<w:t>${text}</w:t></w:r></w:p>`;
const cell = (text: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(text)}</w:tc>`;
const row = (...cells: string[]): string => `<w:tr>${cells.map(cell).join("")}</w:tr>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${row("Item", "Count")}${row("Bailer", "1")}</w:tbl>`;
const STORE = "The store is open until six.";
/** A store's rules: the second line has a look that no style gives it, by which it is known again. */
const store = (...more: string[]): string =>
  wordFile(
    "Boat store.docx",
    [para("The store holds what a boat needs."), para(STORE, '<w:ind w:left="431"/>', "<w:smallCaps/>"), ...more, TABLE, para("Ask at the desk.")].join(""),
  );
/** The texts of the body's paragraphs, those in a pending deletion left out. */
const texts = (file: string): string[] =>
  [...mainXml(file).matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].map(([p]) =>
    [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu)].map((m) => m[1]).join(""),
  );
const save = async (file: string, edit: (lines: string[]) => string[], track: readonly string[] = []) => {
  if ((await runAo(["open", file], {})).exit !== 0) throw new Error("not opened");
  editBody(file, edit);
  return runAo(["save", file, ...track], {});
};
/** An anchor one sign off this one. */
const off = (a: string): string => `${a.slice(0, 5)}${a.endsWith("x") ? "y" : "x"}`;
const anchorOf = (lines: readonly string[], part: string): string =>
  /^\{(\w{6})\}/u.exec(lines.find((l) => l.includes(part)) ?? "")?.[1] ?? "";
const notes = (text: string): string[] => text.split("\n").filter((l) => /\bno anchors? of this document\b/u.test(l));

const RULES = [
  "{q1aaaa} # House rules",
  "{q2aaaa} Keep the slip clear.",
  "{q3aaaa} - Ropes are coiled.",
  "{q4aaaa} - from the end; and",
  "{q5aaaa} Nobody dives.",
];
const WORDS = ["House rules", "Keep the slip clear.", "Ropes are coiled.", "from the end; and", "Nobody dives."];

for (const track of [[], ["--track"]] as const) {
  describe(`lines with anchors of the agent's own${track.length === 0 ? "" : ", tracked"}`, () => {
    it("are new lines of a standing document, said once for all", async () => {
      const file = store();
      const r = await save(file, inserted(STORE, ...RULES), track);
      expect(r.exit, r.text).toBe(0);
      expect(texts(file).slice(2, 7)).toEqual(WORDS);
      expect(notes(r.text)).toEqual([
        "- note: body.md lines 3-7: {q1aaaa} and 4 more are no anchors of this document: their lines were read as written with none, and a save gives each its own",
      ]);
      expect(bodyLines(file).join("\n")).not.toContain("{q");
    });

    it("are new rows of a table, and a new table's line and rows", async () => {
      const file = store();
      const added = ["{q1aaaa} Prices:", "{q2aaaa} ⟦table⟧", "{q3aaaa} | What | Price |", "{q4aaaa} | Berth | 40 |"];
      const r = await save(file, (ls) => inserted("Bailer", "{qx7qx7} | Spare fender | 2 |")(inserted("The store holds", ...added)(ls)), track);
      expect(r.exit, r.text).toBe(0);
      expect(texts(file).slice(1, 13)).toEqual(["Prices:", "What", "Price", "Berth", "40", STORE, "Item", "Count", "Bailer", "1", "Spare fender", "2"]);
      expect(notes(r.text)).toHaveLength(1);
    });

    it("a sign off a missing line's are that line, with its look, and said", async () => {
      const file = store();
      let [was, typed] = ["", ""];
      const r = await save(file, (ls) => {
        was = anchorOf(ls, STORE);
        typed = off(was);
        return ls.map((l) => l.replace(`{${was}}`, `{${typed}}`).replace("until six", "until nine"));
      }, track);
      expect(r.exit, r.text).toBe(0);
      expect(notes(r.text)).toEqual([
        `- note: body.md line 2: {${typed}} is no anchor of this document: read as {${was}}, which is on no other line`,
      ]);
      expect(anchorOf(bodyLines(file), "until nine")).toBe(was);
      expect(mainXml(file)).toMatch(/<w:ind w:left="431"\/>(?:(?!<\/w:p>)[\s\S])*<w:smallCaps\/>(?:(?!<\/w:p>)[\s\S])*nine/u);
    });

    it("a sign off one that still stands are new lines", async () => {
      const file = store();
      const r = await save(file, (ls) => inserted(STORE, `{${off(anchorOf(ls, STORE))}} Oil is kept outside.`)(ls), track);
      expect(r.exit, r.text).toBe(0);
      expect(texts(file).slice(1, 3)).toEqual([STORE, "Oil is kept outside."]);
      expect(notes(r.text)).toHaveLength(1);
    });
  });
}

describe("lines with anchors of the agent's own", () => {
  it("are the lines of a new document", async () => {
    const file = await newFile("House rules.docx", ["", ...RULES]);
    const r = await runAo(["save", file], {});
    expect(r.exit, r.text).toBe(0);
    expect(texts(file).filter((t) => t !== "")).toEqual(WORDS);
    expect(notes(r.text)).toHaveLength(1);
    expect(readFileSync(`${file}.ao/body.md`, "utf8")).toMatch(/^\{(?!q1)\w{6}\} # House rules$/mu);
  });

  it("take a comment under them, and may have one name twice", async () => {
    const file = store();
    const r = await save(file, inserted(STORE, "{q1aaaa} Keep the slip clear.", '↳ comment on "slip": Which one?', "{q1aaaa} Nobody dives."));
    expect(r.exit, r.text).toBe(0);
    expect(texts(file).slice(2, 4)).toEqual(["Keep the slip clear.", "Nobody dives."]);
    expect(bodyLines(file).some((l) => /↳ comment .*on "slip": Which one\?/u.test(l))).toBe(true);
  });

  it("may be short, after a list's marker, or at the start of a cell", async () => {
    const file = store();
    const r = await save(file, inserted(STORE, "{q1} Keep the slip clear.", "{new-2} Nobody dives.", "- {q3aaaa} Ropes are coiled.", "| {q4aaaa} Berth | {q5aaaa} 40 |"));
    expect(r.exit, r.text).toBe(0);
    expect(texts(file).slice(2, 7)).toEqual(["Keep the slip clear.", "Nobody dives.", "Ropes are coiled.", "Berth", "40"]);
    expect(notes(r.text)).toHaveLength(1);
  });

  it("are no reading of words a template has in braces, which are never left out", async () => {
    const typed = ["{tenant} pays the rent.", "{party1} signs first.", "{party1} Both sign.", "{date1}, the day it starts"];
    for (const line of typed) {
      const file = store();
      const r = await save(file, inserted(STORE, line));
      expect(r.exit === 0 ? texts(file)[2] : r.text).toContain(line.slice(0, line.indexOf("}") + 1));
      expect(notes(r.text)).toEqual([]);
    }
    const file = store(para("Signed by {party2} today."));
    const r = await save(file, inserted(STORE, "{line1} Both sign."));
    expect(r.exit).toBe(1);
    expect(r.text).toContain("{line1} is not an anchor");
    expect(r.text).toContain("A new line has none: write its words alone, or \\{line1} where they start with words in braces.");
    editBody(file, (ls) => ls.map((l) => l.replace(/^\{line1\}/u, "\\{line1}")));
    const again = await runAo(["save", file], {});
    expect(again.exit, again.text).toBe(0);
    expect(texts(file)[2]).toBe("{line1} Both sign.");
  });

  it("give one line no anchor twice where another says its old words", async () => {
    const file = store();
    const r = await save(file, (ls) => {
      const was = anchorOf(ls, STORE);
      return ls.flatMap((l) => (l.includes(STORE) ? [`{${off(was)}} The store is open until nine.`, `{q1aaaa} ${STORE}`] : [l]));
    });
    expect(r.exit, r.text).toBe(0);
    expect(texts(file).slice(1, 3)).toEqual(["The store is open until nine.", STORE]);
  });

  it("write nothing where a mistyped anchor is all that changed", async () => {
    const file = store();
    const before = readFileSync(file);
    let was = "";
    const r = await save(file, (ls) => {
      was = anchorOf(ls, STORE);
      return ls.map((l) => l.replace(`{${was}}`, `{${off(was)}}`));
    });
    expect(r.exit, r.text).toBe(0);
    expect(readFileSync(file).equals(before)).toBe(true);
    expect(anchorOf(bodyLines(file), STORE)).toBe(was);
  });

  it("are read off a whole body typed again with them, whose lines are the document's as before", async () => {
    const file = store();
    const plain = (xml: string): string => xml.replaceAll(' xml:space="preserve"', "").replaceAll("</w:t></w:r><w:r><w:rPr><w:smallCaps/></w:rPr><w:t>", "");
    const before = plain(mainXml(file));
    const r = await save(file, (ls) => ls.map((l, i) => l.replace(/^\{\w{6}\}/u, `{r${i}aaaa}`).replace("until six", "until nine")));
    expect(r.exit, r.text).toBe(0);
    expect(r.text).toMatch(/^Saved Boat store\.docx: 1 change,/u);
    expect(r.text).not.toContain("takes out most of the body");
    expect(plain(mainXml(file))).toBe(before.replace("until six", "until nine"));
  });

  it("of a heading line in another file of the folder keep their refusal", async () => {
    const file = wordFile("Pages.docx", para("A page."), para("The head of each page."));
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const head = /^\{(\w{6})\}.*The head of each page/mu.exec(readFileSync(`${file}.ao/header-footer.md`, "utf8"))?.[1] ?? "";
    expect(head).not.toBe("");
    const r = await save(file, inserted("A page.", `{${head}} Under it.`));
    expect(r.exit).toBe(1);
    expect(r.text).toContain("header-footer.md");
  });
});
