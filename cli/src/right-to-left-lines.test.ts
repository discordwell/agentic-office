// Lines typed in Hebrew or Arabic are written as Word writes them: a paragraph, a list item, a cell or a note of such
// words runs from right to left with its words, a new table of them has its first column at the right, and words of
// another script among them keep their own way. An edge named in [ ] is the page's. A file that stands keeps its
// directions, but for what is typed over in the other language whole, and one whose own such lines stand from the left
// gets its new ones as those are.
import { writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { partText } from "./testing/word-notes.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const p = (words: string, pPr = "", rPr = ""): string =>
  `<w:p>${pPr === "" ? "" : `<w:pPr>${pPr}</w:pPr>`}<w:r>${rPr === "" ? "" : `<w:rPr>${rPr}</w:rPr>`}<w:t>${words}</w:t></w:r></w:p>`;
const cell = (inner: string): string => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;
const ENGLISH = `${p("The gate closes at six.")}${p("Bring a coat.", '<w:jc w:val="right"/>')}<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell(p("Berth"))}${cell("<w:p/>")}</w:tr><w:tr>${cell(p("Key"))}${cell(p("Loft"))}</w:tr></w:tbl>${p("Ask at the loft.")}`;
const LEFT = ["<w:bidi/>", "<w:rtl/>"] as const;
const HEBREW = `${p("השער נסגר בשש.", ...LEFT)}${p("נא להביא מעיל.", ...LEFT)}`;

/** The paragraph that holds `words`, whole. */
const paraOf = (xml: string, words: string): string =>
  [...xml.matchAll(/<w:p[ >](?:(?!<w:p[ >])[\s\S])*?<\/w:p>/gu)].map((m) => m[0]).find((x) => x.includes(words)) ?? "";
const runs = (para: string): { words: string; left: boolean }[] =>
  [...para.matchAll(/<w:r>(<w:rPr>[\s\S]*?<\/w:rPr>)?<w:t(?: [^>]*)?>([^<]*)</gu)].map((m) => ({
    words: m[2] ?? "",
    left: m[1]?.includes("<w:rtl/>") === true,
  }));
const turned = (para: string): boolean => para.includes("<w:bidi/>");
const jc = (para: string): string | undefined => /<w:jc w:val="(\w+)"/u.exec(para)?.[1];

/** The file with the lines `edit` leaves, saved, and what the save says. */
async function save(body: string, edit: (lines: string[]) => string[], tracked = false, notes: string[] = []) {
  const file = wordFile("Gate rules.docx", body);
  expect((await runAo(["open", file, ...(tracked ? ["--track"] : [])], {})).exit).toBe(0);
  editBody(file, edit);
  if (notes.length > 0) writeFileSync(join(`${file}.ao`, "notes.md"), `${notes.join("\n")}\n`);
  const { exit, text } = await runAo(["save", file], {});
  expect(exit, text).toBe(0);
  return { file, text, xml: mainXml(file) };
}
const under =
  (words: string, ...lines: string[]) =>
  (all: string[]): string[] =>
    all.flatMap((l) => (l.includes(words) ? [l, "", ...lines] : [l]));
const instead =
  (from: string, to: string) =>
  (all: string[]): string[] =>
    all.map((l) => l.replace(from, to));

for (const tracked of [false, true])
  describe(`words typed from right to left${tracked ? ", tracked" : ""}`, () => {
    it("run so in a new line, a list item and a heading, with other words among them their own way", async () => {
      const { xml, text } = await save(
        ENGLISH,
        under("six", "# נוהל השער", "", "נא לסגור Quay 5 בלילה.", "", "- מפתח", "", "الرجاء إغلاق الباب."),
        tracked,
      );
      for (const words of ["נוהל", "בלילה", "מפתח", "الباب"]) expect(turned(paraOf(xml, words)), words).toBe(true);
      expect(runs(paraOf(xml, "בלילה"))).toEqual([
        { words: "נא לסגור ", left: true },
        { words: "Quay 5", left: false },
        { words: " בלילה.", left: true },
      ]);
      expect(turned(paraOf(xml, "Ask at"))).toBe(false);
      expect(text).toContain("the new lines of right-to-left words start at the right edge");
      expect(text.split("right-to-left words")).toHaveLength(2);
    });

    it("run so among the words of an English line, which stays as it is", async () => {
      const { xml } = await save(ENGLISH, under("six", "The word שער is a gate."), tracked);
      expect(turned(paraOf(xml, "is a gate"))).toBe(false);
      expect(runs(paraOf(xml, "is a gate"))).toEqual([
        { words: "The word ", left: false },
        { words: "שער", left: true },
        { words: " is a gate.", left: false },
      ]);
    });

    it("stand at the edge of the page their line names", async () => {
      const { file, xml } = await save(
        ENGLISH,
        under("six", "[right-aligned] חתימה", "", "[left-aligned] עמוד", "", "[centered] סוף"),
        tracked,
      );
      // w:jc's right is the left edge of a paragraph that runs from the right.
      expect(jc(paraOf(xml, "חתימה"))).not.toBe("right");
      expect(jc(paraOf(xml, "עמוד"))).toBe("right");
      expect(jc(paraOf(xml, "סוף"))).toBe("center");
      expect(bodyLines(file).find((l) => l.includes("עמוד"))).toContain("[left-aligned]");
    });

    it("make a new table's first column the right one, figures with them", async () => {
      const { xml } = await save(
        ENGLISH,
        under("Ask at", "⟦table⟧", "| פריט | כמות |", "| חבל | [right-aligned] 12 |", "| מחיר | 340 ₪ |", "| טמפרטורה | -5 |"),
        tracked,
      );
      const table = xml.slice(xml.lastIndexOf("<w:tbl>"));
      expect(table).toContain("<w:bidiVisual/>");
      expect(turned(paraOf(table, ">12<"))).toBe(true);
      expect(jc(paraOf(table, ">12<"))).not.toBe("right");
      expect(runs(paraOf(table, "340"))).toEqual([{ words: "340 ₪", left: true }]);
      expect(runs(paraOf(table, ">-5<"))).toEqual([{ words: "-5", left: false }]);
      expect(xml.slice(0, xml.lastIndexOf("<w:tbl>"))).not.toContain("<w:bidiVisual/>");
    });

    it("turn a line they are typed over, an empty cell and a new row's cell", async () => {
      const { xml } = await save(
        ENGLISH,
        (all) =>
          under("Loft", "| רציף | 12 |")(instead("| Berth |  |", "| Berth | מזח |")(instead("Bring a coat.", "להביא מעיל.")(all))).filter(
            (l, k, lines) => l !== "" || !(lines[k + 1] ?? "").startsWith("| רציף"),
          ),
        tracked,
      );
      expect(turned(paraOf(xml, "מעיל"))).toBe(true);
      expect(jc(paraOf(xml, "מעיל"))).toBe("left");
      expect(/<w:pPrChange [^>]*><w:pPr><w:jc w:val="right"\/><\/w:pPr>/u.test(paraOf(xml, "מעיל"))).toBe(tracked);
      expect(turned(paraOf(xml, "מזח"))).toBe(true);
      expect(turned(paraOf(xml, "רציף"))).toBe(true);
      expect(turned(paraOf(xml, "Berth"))).toBe(false);
      expect(xml).not.toContain("<w:bidiVisual/>");
    });

    it("run so in a note", async () => {
      const { file } = await save(ENGLISH, instead("six.", "six.[^1]"), tracked, ["[^1]: גם בחורף."]);
      expect(turned(paraOf(partText(file, "word/footnotes.xml"), "בחורף"))).toBe(true);
    });
  });

describe("a file whose lines run from right to left", () => {
  it("keeps them, takes a new one like them, and a new English line runs its own way", async () => {
    const { xml, text } = await save(HEBREW, under("מעיל", "מפתח", "", "Signed in English."));
    expect(xml).toContain(HEBREW);
    expect(turned(paraOf(xml, "מפתח"))).toBe(true);
    expect(turned(paraOf(xml, "Signed"))).toBe(false);
    expect(text).not.toContain("marked as");
  });

  it("shows and takes the page's edges, and bold as Word draws such words", async () => {
    const { file, xml } = await save(
      `${p("השער נסגר בשש.", '<w:bidi/><w:jc w:val="right"/>', LEFT[1])}${p("נא להביא מעיל.", ...LEFT)}`,
      (all) => {
        expect(all.find((l) => l.includes("השער"))).toContain("[left-aligned]");
        return instead("נא להביא", "[left-aligned] נא **להביא**")(all);
      },
    );
    expect(jc(paraOf(xml, "מעיל"))).toBe("right");
    expect(paraOf(xml, ">להביא<")).toContain("<w:b/><w:bCs/><w:rtl/>");
    expect(bodyLines(file).find((l) => l.includes("מעיל"))).toContain("[left-aligned]");
  });

  // Its figures stand at the right edge, which w:jc calls left there.
  const row = (words: string, figure: string, trPr = ""): string =>
    `<w:tr>${trPr}${cell(p(words, ...LEFT))}${cell(p(figure, '<w:bidi/><w:jc w:val="left"/>', LEFT[1]))}</w:tr>`;
  const TABLE = `${HEBREW}<w:tbl><w:tblPr><w:bidiVisual/><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${row("פריט", "מחיר", "<w:trPr><w:tblHeader/></w:trPr>")}${row("חבל", "340")}${row("Buoy", "80")}</w:tbl>${p("התשלום במשרד.", ...LEFT)}`;
  const tables = (xml: string): string[] => [...xml.matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>/gu)].map((m) => m[0]);

  it.each([
    ["English words has its first column at the left", ["| Item | Price |", "| Rope | 95 |"], false, "right"],
    ["Hebrew words has it at the right", ["| שם | מחיר |", "| משוט | 95 |"], true, "left"],
    ["figures alone stands as the one before it", ["| 2031 | 2032 |", "| 95 | 96 |"], true, "left"],
  ] as const)("a new table like theirs of %s, its figures at the right of their cells", async (_, typed, left, edge) => {
    const { xml } = await save(TABLE, under("במשרד", "⟦table⟧", ...typed));
    const [theirs = "", made = ""] = tables(xml);
    expect(TABLE).toContain(theirs);
    expect(made.includes("<w:bidiVisual/>")).toBe(left);
    expect(turned(paraOf(made, ">95<"))).toBe(left);
    expect(jc(paraOf(made, ">95<"))).toBe(edge);
  });

  it("a table of theirs parted in two keeps its first column at the right in both", async () => {
    const { xml } = await save(TABLE, (all) => all.flatMap((l) => (l.includes("Buoy") ? ["", "ועוד:", "", l] : [l])));
    expect(tables(xml).map((t) => t.includes("<w:bidiVisual/>"))).toEqual([true, true]);
  });

  const PAGE = [["השער נסגר בשש.", "The gate closes at six."], ["נא להביא מעיל.", "Bring a coat."], ["פריט", "Item"], ["מחיר", "Price"], ["חבל", "Rope"]] as const;
  const ALIKE = TABLE.replace(row("Buoy", "80"), "");
  const LATIN = PAGE.reduce((t, [he, en]) => t.replace(he, en), ALIKE.replace(p("התשלום במשרד.", ...LEFT), p("Pay at the office.")))
    .replaceAll(/<w:bidi\/>|<w:rtl\/>|<w:bidiVisual\/>/gu, "")
    .replaceAll('"left"', '"right"');

  it.each([
    ["Hebrew", TABLE, false],
    ["Hebrew", TABLE, true],
    ["English", LATIN, false],
  ] as const)("turns with its %s words typed over in the other language, and back with them", async (_, page, tracked) => {
    const left = page === TABLE;
    const typed = (back: boolean) => (all: string[]) =>
      all.map((l) => (l.trimStart().startsWith("↳") ? l : PAGE.reduce((t, [he, en]) => (left === back ? t.replace(en, he) : t.replace(he, en)), l)));
    // The lines and cells of PAGE, then a figure, for a page of Hebrew a row of another word, and a line changed in part.
    const ways = (xml: string) => [...xml.replaceAll(/<w:pPrChange[\s\S]*?<\/w:pPrChange>/gu, "").matchAll(/<w:p>[\s\S]*?<\/w:p>/gu)].map((m) => turned(m[0]));
    const kept = Array<boolean>(left ? 4 : 2).fill(left);
    const { file, xml, text } = await save(page, (all) => typed(false)(all).map((l) => l.replace("במשרד", "ב-Quay 5")), tracked);
    expect(ways(xml), text).toEqual([...PAGE.map(() => !left), ...kept]);
    expect(xml.replace(/<w:tblPrChange[\s\S]*?<\/w:tblPrChange>/u, "").includes("<w:bidiVisual/>")).toBe(!left);
    // The figures' header stays at the page's right edge with them.
    expect(jc(paraOf(xml, left ? ">Price<" : ">מחיר<"))).toBe(left ? "right" : "left");
    editBody(file, typed(true));
    const again = await runAo(["save", file], {});
    expect(again.exit, again.text).toBe(0);
    const back = mainXml(file);
    expect(ways(back)).toEqual([...PAGE.map(() => left), ...kept]);
    expect(back.includes("<w:bidiVisual/>")).toBe(left);
    expect(back).not.toMatch(/<w:(?:pPr|tblPr)Change/u);
  });

  it("a table typed over in the other language in two saves turns with the last", async () => {
    const { file, xml } = await save(TABLE, (all) => all.map((l) => l.replace("פריט", "Item of ours").replace("מחיר", "Price each")));
    expect(xml).toContain("<w:bidiVisual/>");
    editBody(file, instead("חבל", "Rope"));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(mainXml(file)).not.toContain("<w:bidiVisual/>");
  });

  it("a new line of such words is not said to stand at the left", async () => {
    const { text } = await save(TABLE, (all) => all.map((l) => l.replace("| 340 |", "| 340 ¶ ליום |")));
    expect(text).toContain('new line "ליום"');
    expect(text).not.toContain("left-aligned");
  });

  it("that no line says so gets its new ones from the left too", async () => {
    const { xml } = await save(`${p("השער נסגר בשש.")}${p("נא להביא מעיל.")}`, under("מעיל", "מפתח"));
    expect(xml).not.toContain("<w:bidi/>");
    expect(xml).not.toContain("<w:rtl/>");
  });
});

it("a new document's Hebrew is checked as Hebrew, and its Arabic as Arabic", async () => {
  for (const [words, tag] of [["השער נסגר.", "he-IL"], ["الرجاء إغلاق الباب.", "ar-SA"]] as const) {
    const file = wordFile("Gate.docx", ENGLISH);
    await runAo(["open", file], {});
    editBody(file, under("six", words));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(/<w:docDefaults>[\s\S]*?<w:lang [^>]*w:bidi="([^"]*)"/u.exec(partText(file, "word/styles.xml"))?.[1]).toBe(tag);
  }
});
