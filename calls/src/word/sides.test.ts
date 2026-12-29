// Words that read from right to left, and tables beside margins that change.
import { expect, it } from "vitest";
import { para, run } from "../testing/word.ts";
import { cell, file, grid, p, saved, under, written } from "../testing/word-folder.ts";

it("new lines of right-to-left words read from right to left: a line, an item, a heading, a table and its cells", async () => {
  const s = await saved(file(p("Words."), p("End.")), under("Words.", "- פריט ראשון", "## כותרת", "שורה חדשה", "| שם | סכום |", "| דנה | 12 |", "", "Left again."));
  const paras = s.xml().match(/<w:p>.*?<\/w:p>/gu) ?? [];
  const rtl = paras.map((x) => x.includes("<w:bidi/>") && x.includes("<w:rtl/>"));
  expect(rtl).toEqual([false, true, true, true, true, true, true, true, false, false]);
  expect(s.xml()).toContain("<w:tblPr><w:bidiVisual/>");
  expect(s.notes).toContain("runs_left");
});

it("a page typed over in the other direction turns, its lines, cells of words and table, tracked too, and turns back when it is typed so again", async () => {
  const from = file(p("The gate closes at six."), p("Bring a coat.", '<w:jc w:val="right"/>'), grid("", cell("Item") + cell("Price"), cell("Rope") + cell("340", { props: '<w:jc w:val="right"/>' })), p("End."));
  const pairs = [["The gate closes at six.", "השער נסגר בשש."], ["Bring a coat.", "נא להביא מעיל."], ["Item", "פריט"], ["Price", "מחיר"], ["Rope", "חבל"]] as const;
  const plain = (xml: string): string => xml.replaceAll(/<w:(pPrChange|tblPrChange)[\s\S]*?<\/w:\1>/gu, "");
  const ways = (xml: string): boolean[] => (plain(xml).match(/<w:p>.*?<\/w:p>/gsu) ?? []).map((x) => x.includes("<w:bidi/>"));
  for (const tracked of [false, true]) {
    const s = await saved(from, written(...pairs), { tracked });
    expect([ways(s.xml()), plain(s.xml()).includes("<w:bidiVisual/>")]).toEqual([[true, true, true, true, true, false, false], true]);
    const back = await s.again(written(...pairs.map(([left, right]) => [right, left] as const)));
    expect([ways(back.xml()), back.xml().includes("<w:bidiVisual/>"), /<w:(?:pPr|tblPr)Change/u.test(back.xml())]).toEqual([Array(7).fill(false), false, false]);
  }
});

it("a line that reads from the right stands at the edge of the page that its [ ] names, and a table of theirs parted in two keeps its side", async () => {
  const LEFT = { props: "<w:bidi/>" };
  const words = (text: string): string => run(text).replace("<w:r>", "<w:r><w:rPr><w:rtl/></w:rPr>");
  const cells = (a: string, b: string): string => `<w:tr>${[a, b].map((x) => cell("").replace(/<w:p>.*<\/w:p>/u, para(words(x), LEFT))).join("")}</w:tr>`;
  const from = file(para(words("השער נסגר בשש."), LEFT), grid("<w:bidiVisual/>").replace("</w:tbl>", `${cells("פריט", "מחיר")}${cells("חבל", "340")}</w:tbl>`), para(words("סוף."), LEFT));
  const s = await saved(from, (all) => all.flatMap((l) => (l.includes("חבל") ? ["", "ועוד:", "", l] : l.includes("סוף") ? [l, "[left-aligned] עמוד", "[right-aligned] חתימה"] : [l])));
  const at = (text: string): string | undefined => /<w:jc w:val="(\w+)"/u.exec((s.xml().match(/<w:p>.*?<\/w:p>/gsu) ?? []).find((x) => x.includes(text)) ?? "")?.[1];
  // Word's own "right" is the left edge of the page for such a paragraph.
  expect([at("עמוד"), at("חתימה")]).toEqual(["right", undefined]);
  expect(s.lines.filter((l) => l.includes("עמוד"))).toEqual(["[left-aligned] עמוד"]);
  expect(s.xml().split("<w:bidiVisual/>")).toHaveLength(3);
});

it("a table as wide as the text widens with it when the margins do, its columns keeping their shares; a narrower one stays", async () => {
  const wide = grid("", cell("Ash") + cell("2")).replaceAll("3000", "4513");
  const s = await saved(file(p("Words."), grid("", cell("Oak") + cell("1")), p("Between."), wide, p("End.")), written([/margins 72 pt/u, "margins 36 pt"]));
  expect(s.lines.filter((l) => l.includes("⟦table"))).toEqual([expect.stringContaining("widths 150 pt, 150 pt"), expect.stringContaining("widths 262 pt, 262 pt")]);
  expect(s.told).toContain("the table widened with the text, 451.3 pt → 523.3 pt");
});
