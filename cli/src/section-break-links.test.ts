// A section break written in a save, and the header and footer each section shows after it. Word's new section shows
// the one before's until Link to Previous is turned off; the folder's line where a section ends says which it shows, so
// own words there give that part its own copy, as turning the link off in Word does, also when the line kept its words.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile, wordFileWithParts, type StoryPart } from "./testing/word.ts";

afterEach(removeCopies);

type Kind = "header" | "footer";
const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const SETUP =
  '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const ref = (kind: Kind, id: string): string =>
  `<w:${kind}Reference w:type="default" r:id="${id}"/>`;
/** A section's last paragraph as Word writes it: its words, and the section's properties in its own. */
const wordEnds = (text: string, refs = ""): string =>
  `<w:p><w:pPr><w:sectPr>${refs}${SETUP}</w:sectPr></w:pPr><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
/** An empty paragraph that holds only the section's properties, as python-docx's add_section writes it. */
const pyEnds = (refs = ""): string =>
  `<w:p><w:pPr><w:sectPr>${refs}${SETUP}</w:sectPr></w:pPr></w:p>`;
/** The body's own section properties, which end its last section. */
const last = (refs = ""): string => `<w:sectPr>${refs}${SETUP}</w:sectPr>`;
const part = (kind: Kind, id: string, text: string): StoryPart => ({
  id,
  file: `${kind}-${id}.xml`,
  kind,
  blocks: para(text),
});

/** Three sections as python-docx writes them: the second's footer its own, the last one's the second's. */
const report = (): string =>
  wordFileWithParts(
    "Report.docx",
    `${para("Part one.")}${pyEnds(ref("footer", "rIdF1"))}${para("Part two.")}${para("Part two, more.")}${pyEnds(ref("footer", "rIdF2"))}${para("Annex.")}${last()}`,
    [part("footer", "rIdF1", "Footer one"), part("footer", "rIdF2", "Footer two")],
  );

const sections = (file: string): string[] =>
  mainXml(file).match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/gu) ?? [];
const textOf = (xml: string): string =>
  [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu)].map((m) => m[1] ?? "").join("");

/** The part section k (from 0) shows of a kind: its own, or the nearest one's before it, as Word inherits it. */
function shown(file: string, k: number, kind: Kind): string {
  const rels = mainXml(file, "/word/_rels/document.xml.rels");
  const find = new RegExp(`<w:${kind}Reference w:type="default" r:id="([^"]+)"`, "u");
  for (let s = k; s >= 0; s--) {
    const id = find.exec(sections(file)[s] ?? "")?.[1];
    const target = new RegExp(`Id="${id ?? "-"}"[^>]*Target="([^"]+)"`, "u").exec(rels)?.[1];
    if (target !== undefined) return `/word/${target}`;
  }
  return "";
}
/** What each section shows of a kind, in words. */
const shownTexts = (file: string, kind: Kind): string[] =>
  sections(file).map((_, k) => textOf(mainXml(file, shown(file, k, kind))));
const hfLines = (file: string): string[] =>
  readFileSync(join(`${file}.ao`, "header-footer.md"), "utf8")
    .split("\n")
    .filter((l) => l !== "")
    .map((l) => l.replace(/^\{[0-9a-z]{6}\} /u, ""));

const END = "end of the document";
const endLine = (file: string): string => bodyLines(file).find((l) => l.includes(END)) ?? "";
/** Where `marker`'s line is in body.md as the agent left it, from 1. */
const lineNo = (file: string, marker: string): number =>
  bodyLines(file).findIndex((l) => l.includes(marker)) + 1;
const COPY = (kinds: string): string => `its own ${kinds}, a copy of the one it showed`;

describe("a new section break, and the header and footer each section shows", () => {
  it("a break before the end line: the end line's own footer, kept as it was, gives the new last section its own", async () => {
    // Letters, as Word writes them: section 2's footer is its own, and its line says so.
    const file = wordFileWithParts(
      "Letters.docx",
      `${para("Dear Ivy,")}${wordEnds("Yours, Maisie", ref("footer", "rIdF1"))}${para("Dear Rob,")}${para("Yours, Maisie")}${last(ref("footer", "rIdF2"))}`,
      [part("footer", "rIdF1", "Ref 0412"), part("footer", "rIdF2", "Ref 0415")],
    );
    await runAo(["open", file], {});
    const end = endLine(file);
    expect(end).toMatch(/· own footer\] ⟦end of the document⟧$/u);
    const added = [end.replace(END, "section break · next page"), "Dear Cara,", "Thanks, Maisie"];
    editBody(file, (ls) => ls.flatMap((l) => (l === end ? [...added, end] : [l])));
    const at = lineNo(file, END);
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(sections(file)).toHaveLength(3);
    expect(shown(file, 2, "footer")).not.toBe(shown(file, 1, "footer"));
    expect(shownTexts(file, "footer")).toEqual(["Ref 0412", "Ref 0415", "Ref 0415"]);
    expect(saved.text).toContain(`body.md line ${at}: ${COPY("footer")}`);
    expect(hfLines(file)).toEqual([
      "[section 1 · footer] Ref 0412",
      "[section 2 · footer] Ref 0415",
      "[section 3 · footer] Ref 0415",
    ]);
    expect(endLine(file)).toMatch(/· own footer\] ⟦end of the document⟧$/u);
  });

  it("several breaks in one section: each line's own footer gives its part its own, the end line's too", async () => {
    // One section with a footer: its end line names no link, since no section is before it.
    const file = wordFileWithParts(
      "Letters.docx",
      `${para("Dear Ivy,")}${para("Yours, Maisie")}${last(ref("footer", "rIdF1"))}`,
      [part("footer", "rIdF1", "Ref 0412")],
    );
    await runAo(["open", file], {});
    const end = endLine(file);
    const own = end.replace("] ⟦", " · own footer] ⟦");
    const added = [
      "⟦section break · next page⟧",
      "Dear Rob,",
      "Yours, Maisie",
      own.replace(END, "section break · next page"),
      "Dear Cara,",
      "Yours, Maisie",
    ];
    editBody(file, (ls) => ls.flatMap((l) => (l === end ? [...added, own] : [l])));
    const at = lineNo(file, END);
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(sections(file)).toHaveLength(3);
    expect(new Set([0, 1, 2].map((k) => shown(file, k, "footer"))).size).toBe(3);
    expect(shownTexts(file, "footer")).toEqual(["Ref 0412", "Ref 0412", "Ref 0412"]);
    expect(saved.text).toContain(`body.md line ${at}: ${COPY("footer")}`);
    expect(hfLines(file)).toEqual([
      "[section 1 · footer] Ref 0412",
      "[section 2 · footer] Ref 0412",
      "[section 3 · footer] Ref 0412",
    ]);
  });

  it("a break before a kept section break line, as python-docx writes sections: that line's own footer gives its part its own", async () => {
    // python-docx: each break an empty paragraph with the section's properties, the last one's with no references.
    const file = report();
    await runAo(["open", file], {});
    const kept = bodyLines(file).find((l) => l.includes("· own footer] ⟦section break")) ?? "";
    expect(kept).not.toBe("");
    editBody(file, inserted("Part two.", "⟦section break · next page⟧"));
    const at = lineNo(file, kept);
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(sections(file)).toHaveLength(4);
    const parts = [0, 1, 2, 3].map((k) => shown(file, k, "footer"));
    expect(parts[2]).not.toBe(parts[1]);
    expect(parts[3]).toBe(parts[2]);
    const two = "Footer two";
    expect(shownTexts(file, "footer")).toEqual(["Footer one", two, two, two]);
    expect(saved.text).toContain(`body.md line ${at}: ${COPY("footer")}`);
    expect(hfLines(file)).toEqual([
      "[section 1 · footer] Footer one",
      "[section 2 · footer] Footer two",
      "[sections 3, 4 · footer] Footer two",
    ]);
  });

  it("a break before a kept section break line whose words turn to the section before's: its part follows the one before", async () => {
    const file = report();
    await runAo(["open", file], {});
    const linked = (l: string): string =>
      l.replace("· own footer] ⟦section", "· footer as the section before] ⟦section");
    editBody(file, (ls) => inserted("Part two.", "⟦section break · next page⟧")(ls.map(linked)));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(sections(file)).toHaveLength(4);
    expect(new Set([1, 2, 3].map((k) => shown(file, k, "footer"))).size).toBe(1);
    const two = "Footer two";
    expect(shownTexts(file, "footer")).toEqual(["Footer one", two, two, two]);
    expect(hfLines(file)).toEqual([
      "[section 1 · footer] Footer one",
      "[sections 2, 3, 4 · footer] Footer two",
    ]);
  });

  it("a new break right before a kept break line, which would leave a section empty, is refused", async () => {
    // python-docx writes a break in an empty paragraph, Word in the section's last one: two lines of the folder each.
    for (const ends of [`${para("Yours, Maisie")}${pyEnds()}`, wordEnds("Yours, Maisie")]) {
      const file = wordFile("Letters.docx", `${para("Dear Ivy,")}${ends}${para("Dear Rob,")}`);
      await runAo(["open", file], {});
      const kept = bodyLines(file).find((l) => l.includes("⟦section break")) ?? "";
      expect(kept).not.toBe("");
      editBody(file, (ls) =>
        ls.flatMap((l) => (l === kept ? ["⟦section break · next page⟧", l] : [l])),
      );
      const saved = await runAo(["save", file], {});
      expect(saved.exit).toBe(1);
      expect(saved.text).toContain(
        "A section break right before another leaves a section with nothing in it",
      );
      expect(sections(file)).toHaveLength(2);
    }
  });

  it("the end line's own header, own footer, both or neither decide what the part after a new break shows", async () => {
    for (const words of ["own header", "own footer", "own header and footer", null]) {
      const file = wordFileWithParts(
        "Report.docx",
        `${para("One.")}${para("Two.")}${last(`${ref("header", "rIdH1")}${ref("footer", "rIdF1")}`)}`,
        [part("header", "rIdH1", "Head"), part("footer", "rIdF1", "Foot")],
      );
      await runAo(["open", file], {});
      // The new break goes after the base's last line, so its part is new lines alone.
      const own = words === null ? "" : ` · ${words}`;
      const added = ["⟦section break · next page⟧", "Three."];
      editBody(file, (ls) =>
        ls.flatMap((l) => (l.includes(END) ? [...added, l.replace("] ⟦", `${own}] ⟦`)] : [l])),
      );
      const at = lineNo(file, END);
      const saved = await runAo(["save", file], {});
      expect(saved.exit, `${words}: ${saved.text}`).toBe(0);
      const asked = (kind: Kind): boolean => own.includes(kind);
      const apart = (kind: Kind): boolean => shown(file, 1, kind) !== shown(file, 0, kind);
      const kinds: Kind[] = ["header", "footer"];
      expect(kinds.map(apart), `${words}`).toEqual(kinds.map(asked));
      expect([shownTexts(file, "header"), shownTexts(file, "footer")]).toEqual([
        ["Head", "Head"],
        ["Foot", "Foot"],
      ]);
      if (words === null) expect(saved.text).not.toContain("a copy of the one it showed");
      else expect(saved.text).toContain(`body.md line ${at}: ${COPY(words.slice(4))}`);
    }
  });
});
