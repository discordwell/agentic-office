// What went wrong once in a person's Word file with changes, comments, notes or a list of contents in it, and must not again.
import { expect, test } from "vitest";
import type { Edit } from "../index.ts";
import { each } from "../testing/each.ts";
import { changed, decided, named, refused } from "../testing/calls.ts";
import { marks, turned, words } from "../testing/word-marks.ts";
import { file, p, saved, written } from "../testing/word-folder.ts";
import { entries, styled, toc, TOC_STYLES } from "../testing/word-toc.ts";
import { commented, marked, para, partOf, run, table, textBox, tracked, word } from "../testing/word.ts";

const WAIT = para(run("Boats wait ") + tracked("del", 90, "ten ") + tracked("ins", 91, "fifteen ") + run("minutes at the gate."));
const isUnder = (l: string): boolean => /^\s*↳ /u.test(l);

test("a save that decides a reviewer's changes of a line and edits the line writes both, in a cell too", () =>
  each([
    ["words of the line that no change holds", "reject", "Boats wait fifteen minutes", "Small boats wait fifteen minutes", "Small boats wait ten minutes at the gate."],
    ["the same, with one change accepted and one rejected", "both", "at the gate", "at the lock", "Boats wait minutes at the lock."],
    ["the line typed as the reject leaves it", "reject", "wait fifteen minutes", "wait ten minutes", "Boats wait ten minutes at the gate."],
    ["the line typed so with other words edited", "reject", "wait fifteen minutes at the gate", "wait ten long minutes at the lock", "Boats wait ten long minutes at the lock."],
  ], async (_, how, was, now, reads) => {
    const cell = table([["Lock", "X"]]).replace(para(run("X")), WAIT);
    const decide = (l: string): string => (how === "reject" || l.includes("insertion") ? l.replace("pending", "reject") : l.replace("pending", "accept"));
    for (const made of [file(p("Rules."), WAIT), file(cell, p("Rules."))])
      for (const track of [false, true]) {
        const s = await saved(made, (all) => all.map((l) => (isUnder(l) ? decide(l) : l.replace(was, now))), { tracked: track });
        expect([s.problems, partOf(s.file).includes("Tove Berg")]).toEqual([[], false]);
        expect((await words(await decided(s.file, "accept"))).join("\n")).toContain(reads);
        expect(marks(s.xml()).length > 0).toBe(track && !reads.startsWith("Boats wait ten minutes at the gate"));
      }
  }));

test("a new footnote that cannot be made is refused with the way that works, and names no file that a caller has not", async () => {
  const made = word(p("Oars are dried."), {});
  const { refused: why } = await refused(made, [{ line: await named(made, "Oars"), text: "Oars are dried.[^7]" }]);
  expect(why).toHaveLength(1);
  expect(why[0]?.said).not.toMatch(/notes\.md|body\.md/u);
  expect(why[0]?.said).toMatch(/note/u);
});

test("a list of contents is said to be left behind only where it takes in the heading that changed", async () => {
  // The second one is behind before the change, which is not the change's doing.
  for (const entry of ["Berths", "Quays"]) {
    const made = word(toc([[1, entry, "2"]], 'TOC \\o "1-1" \\h') + styled("Heading1", "Berths") + styled("Heading2", "Dues"), { styles: TOC_STYLES });
    const codes = async (was: string, text: string): Promise<string[]> => (await changed(made, [{ line: await named(made, was), text }])).notes.map((n) => n.code);
    expect(await codes("## Dues", "## Fees")).toEqual([]);
    expect(await codes("# Berths", "# Moorings")).toEqual(["contents_left"]);
  }
});

test("a table in the head of a page keeps its cells joined past a picture, a box or a table that one of them holds", async () => {
  const cell = (inner: string, merge = ""): string => `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/>${merge}</w:tcPr>${inner}</w:tc>`;
  const [down, on] = ['<w:vMerge w:val="restart"/>', "<w:vMerge/>"];
  for (const held of [para(textBox(p("Founded in 1921"))) + p("By post:"), table([["Tel.", "0412"]]) + p("By post:")]) {
    const rows = [cell(p("Heron Rowers"), down) + cell(held), cell("<w:p/>", on) + cell(p("The Slip 4")), cell("<w:p/>", on) + cell(p("Open on Sundays"))];
    const header = `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>${rows.map((r) => `<w:tr>${r}</w:tr>`).join("")}</w:tbl><w:p/>`;
    const made = word(p("We meet on Monday."), { header });
    for (const track of [false, true]) {
      const s = await saved(made, written(["Monday", "Tuesday"]), { tracked: track });
      expect([s.problems, s.xml("/word/header1.xml") === partOf(made, "/word/header1.xml")]).toEqual([[], true]);
    }
    const s = await saved(made, { "header-footer.md": written(["By post:", "By letter:"]) });
    expect(s.xml("/word/header1.xml").match(/<w:vMerge[^>]*>/gu)).toEqual([down, on, on]);
  }
});

test("a reviewer's words are struck with no space beside them that is not theirs", () =>
  each([
    ["with the space before it", "The boatman has a key", " and a rope", " for the loft."],
    ["with the space after it", "The boatman has a key ", "and a rope ", "for the loft."],
    ["that says words of the line again", "The boatman has a key", " and a key", " for the loft."],
  ], async (_, before, theirs, after) => {
    const made = file(para(run(before) + tracked("ins", 40, theirs) + run(after)), p("Ropes hang."));
    const s = await saved(made, written([` ${theirs.trim()}`, ""]), { tracked: true });
    expect(marks(s.xml())).toEqual(["ins", "del"]);
    const back = await saved(s.file, turned("reject", "Tove Berg"));
    expect((await words(await decided(back.file, "accept")))[0]).toBe("The boatman has a key for the loft.");
  }));

test("a reviewer's join of two cells, accepted, keeps the lower cell's words, in the upper one", async () => {
  const merge = (id: number, to: string): string => `<w:cellMerge w:id="${id}" w:author="Tove Berg" w:date="2027-03-02T09:00:00Z" w:vMerge="${to}"/>`;
  const cell = (inner: string, pr = ""): string => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${pr}</w:tcPr>${inner}</w:tc>`;
  const joined = (...of: readonly string[]): Uint8Array =>
    file(`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${of.map((inner, k) => `<w:tr>${cell(inner, merge(61 + k, k === 0 ? "rest" : "cont"))}${cell(p(`Row ${k + 1}`))}</w:tr>`).join("")}</w:tbl>`, p("Keys."));
  const accepted = async (made: Uint8Array): Promise<string[]> => (await words((await saved(made, turned("accept"))).file)).slice(0, -1);
  expect(await accepted(joined(p("Upper loft"), "<w:p/>", p("Lower loft") + p("Ask first.")))).toEqual(["| Upper loft ¶ Lower loft ¶ Ask first. | Row 1 |", "| ⟨merged above⟩ | Row 2 |", "| ⟨merged above⟩ | Row 3 |"]);
  expect(await accepted(joined("<w:p/>", p("Lower loft")))).toEqual(["| Lower loft | Row 1 |", "| ⟨merged above⟩ | Row 2 |"]);
  // With one half decided the cells are two still, and the words go up with the other.
  const half = await saved(joined(p("Upper loft"), p("Lower loft")), (all) => all.map((l, k) => (k === all.findLastIndex(isUnder) ? l.replace("pending", "accept") : l)));
  expect((await words(half.file)).slice(0, 2)).toEqual(["| Upper loft | Row 1 |", "| Lower loft | Row 2 |"]);
  expect(await accepted(half.file)).toEqual(["| Upper loft ¶ Lower loft | Row 1 |", "| ⟨merged above⟩ | Row 2 |"]);
});

test("a comment and a bookmark on one word stand on it alone once a tracked edit of the line is rejected", async () => {
  // The words between a mark's two ends, struck ones in [ ].
  const on = (xml: string, kind: string): string =>
    [...(new RegExp(`<w:${kind}Start\\b[^>]*>(.*?)<w:${kind}End\\b`, "su").exec(xml)?.[1] ?? "").matchAll(/<w:(t|delText)\b[^>]*>([^<]*)</gu)].map((m) => (m[1] === "t" ? m[2] : `[${m[2]}]`)).join("");
  const made = word(para(run("The ") + marked("Bond", 5, commented(3, run("deposit"))) + run(" is held by the landlord.")) + p("Dogs stay out."), { comments: { 3: "How much?" } });
  for (const [text, pending] of [["The keys are held by the agent.", "[deposit]keys"], ["Another sentence, in other words.", "[deposit]"], ["The deposits are held here.", "[deposit]deposits"], ["The is held by the landlord.", "[deposit]"]] as const) {
    const s = await saved(made, (all) => all.map((l) => (l.includes("The deposit") && !isUnder(l) ? `${l.slice(0, 9)}${text}` : l)), { tracked: true });
    expect(on(s.xml(), "commentRange")).toContain(pending);
    const back = await saved(s.file, turned("reject"));
    for (const kind of ["commentRange", "bookmark"]) expect(on(back.xml(), kind)).toBe("deposit");
  }
});

test("a list of contents that names its styles in another language keeps its headings, and takes a new one in", async () => {
  const made = word(
    toc([[1, "Berths", "2"], [2, "Dues", "2"], [3, "Let for a year.", "3"]], 'TOC \\h \\z \\t "Überschrift 1;1;Überschrift 2;2;Intensives Zitat;3"') +
      styled("Heading1", "Berths") + styled("Heading2", "Dues") + styled("IntenseQuote", "Let for a year."),
    { styles: `${TOC_STYLES}<w:style w:type="paragraph" w:styleId="IntenseQuote"><w:name w:val="Intense Quote"/><w:basedOn w:val="Normal"/></w:style>` },
  );
  const edits: Edit[] = [{ line: await named(made, "## Dues"), text: "## Dues for a year" }, { after: await named(made, "# Berths"), text: "## Skiffs" }];
  const r = await changed(made, edits, { onlyAsked: false });
  expect((await entries(r.file)).map((e) => e.split("⇥")[0])).toEqual(["Berths", "Skiffs", "Dues for a year", "Let for a year."]);
});
