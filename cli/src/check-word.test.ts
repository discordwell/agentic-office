// ao check on a Word file that something else than ao changed, against the file as it was: what is gone, what the file
// says of itself that is not so any more, and looks lost; and nothing where a change was made as it should be.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { begin, control, fld, PAGE_BREAK, para, run, toc, withTocStyles } from "./testing/toc.ts";
import { link, linkedFile } from "./testing/word-links.ts";
import { editStyles, withComments, withStyles, wordFile, wordFileWithNotes, wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const ao = (...args: string[]): Promise<{ exit: number; text: string }> => runAo(args, NO_RENDERER);
/** What ao check says of `now` against `old`, a line a finding. */
async function findings(now: string, old: string): Promise<string[]> {
  const { exit, text } = await ao("check", now, "--against", old);
  const lines = text.split("\n").filter((l) => l.startsWith("- "));
  expect(exit).toBe(lines.length === 0 ? 0 : 1);
  return lines;
}

const p = (...runs: string[]): string => `<w:p>${runs.join("")}</w:p>`;
const look = (text: string, rPr: string): string => `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const field = (instr: string, shows: string): string => `${begin(instr)}${run(shows)}${fld("end")}`;
const marked = (name: string, text: string): string =>
  `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:bookmarkStart w:id="5" w:name="${name}"/>${run(text)}<w:bookmarkEnd w:id="5"/></w:p>`;
const table = (...rows: readonly (readonly string[])[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows.map((r) => `<w:tr>${r.map((c) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(c)}</w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>`;

const OPENING = para("The orchard is let by the season to one grower.");
const CLOSING = para("The gate is locked at dusk and opened at dawn.");
const RENTS = table(["Plot", "Rent"], ["North", "240"], ["South", "310"]);

describe("ao check on a Word file against the file as it was", () => {
  it("names a table and a header that are gone, and not a table cut with the words round it", async () => {
    const old = wordFile("Lettings.docx", OPENING + RENTS + CLOSING, para("Plots to let"));
    expect(await findings(wordFile("Lettings.docx", OPENING + CLOSING), old)).toEqual([
      '- the text: the table "Plot Rent North 240 South 310" after "The orchard is let by the season to one grower." is gone.',
      '- the file: the header "Plots to let" is gone.',
    ]);
    expect(await findings(wordFile("Lettings.docx", para("Plots"), para("Plots to let")), old)).toEqual([]);
  });

  it("says nothing of a section taken out with its table and the references to it, where each section ends with the same words, and names a table lost from one that stands", async () => {
    const section = (name: string, title: string, ...inner: string[]): string => marked(name, title) + inner.join("") + para("The committee decides where these rules are silent.");
    const lent = section("_Ref801", "Lending the marquee", para("The marquee goes to members for one night.")) + RENTS;
    const refers = p(run("A torn marquee is paid for as "), field("REF _Ref801 \\h", "Lending the marquee"), run(" says."));
    const water = section("_Ref802", "Water", para("The tap by the shed is shut in winter."), table(["Month", "Tap"], ["May", "open"]));
    const [keys, storing] = [section("_Ref803", "Keys", para("Each grower holds one key.")), section("_Ref804", "Storing a boat", para("A rack costs 90 a year."))];
    const old = wordFile("Rules.docx", OPENING + lent + water + refers + keys);
    expect(await findings(wordFile("Rules.docx", OPENING + water + keys + storing), old)).toEqual([]);
    expect(await findings(wordFile("Rules.docx", OPENING + water + para("A torn marquee is paid for.") + keys + storing), old)).toEqual([]);
    expect(await findings(wordFile("Rules.docx", OPENING + lent + section("_Ref802", "Water", para("The tap by the shed is shut in winter.")) + refers + keys), old)).toEqual([
      '- the text: the table "Month Tap May open" after "The tap by the shed is shut in winter." is gone.',
    ]);
  });

  it("names a chart that is gone from between two paragraphs", async () => {
    const chart = '<w:r><w:drawing><wp:inline><wp:extent cx="3600000" cy="1800000"/><wp:docPr id="4" name="Chart 4" descr="Rent by plot"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId90"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
    const old = wordFile("Lettings.docx", OPENING + p(chart) + CLOSING);
    expect(await findings(wordFile("Lettings.docx", OPENING + CLOSING), old)).toEqual([
      '- the text: the chart "Rent by plot" after "The orchard is let by the season to one grower." is gone.',
    ]);
  });

  it("names a footnote lost from a paragraph that was written anew", async () => {
    const note = '<w:r><w:footnoteReference w:id="1"/></w:r>';
    const old = wordFileWithNotes("Lettings.docx", p(run("Rent is due at midwinter"), note, run(" each year.")), ["The day is 29 September."]);
    const now = wordFileWithNotes("Lettings.docx", para("Rent is due at midsummer each year."), ["The day is 29 September."]);
    expect(await findings(now, old)).toEqual([
      expect.stringMatching(/^- the file: the footnote "The day is 29 September\." in "Rent is due at midwinter each year\." is on no page now, and still in the file.* Put it back where it stood, or take it out/u),
    ]);
  });

  it("says nothing of a footnote whose words were written into the text, and names one of which half went there", async () => {
    const old = wordFileWithNotes("Lettings.docx", p(run("Rent is due at midwinter"), '<w:r><w:footnoteReference w:id="1"/></w:r>', run(" each year.")), ["The day is 29 September, or the Monday after."]);
    const now = (words: string): string => wordFile("Lettings.docx", para("Rent is due at midwinter each year.") + para(words));
    expect(await findings(now("Midwinter: The day is 29 September, or the Monday after."), old)).toEqual([]);
    expect(await findings(now("Midwinter: The day is 29 September."), old)).toEqual([expect.stringMatching(/^- the text: the footnote "The day is 29 September, or the Monday after\." in "Rent is due at midwinter each year\." is gone\./u)]);
  });

  it("names a footnote whose words were worked over and whose mark is gone, apart from a tracked change that was taken", async () => {
    const mark = (id: number): string => `<w:r><w:footnoteReference w:id="${id}"/></w:r>`;
    const change = '<w:ins w:id="40" w:author="Ines Tolvard" w:date="2026-11-20T09:00:00Z"><w:r><w:t xml:space="preserve"> The barn stays shut.</w:t></w:r></w:ins>';
    const notes = (who: string): string[] => [`Letter of ${who}, 4 May 2026, held by the agent.`, "The day is 29 September."];
    const old = wordFileWithNotes("Lettings.docx", p(run("Ines Tolvard keeps the orchard."), mark(1)) + p(run("Rent is due at midwinter."), mark(2), change), notes("Ines Tolvard"));
    const left = "Rent is due at midwinter.";
    const now = (...at: string[]): string => wordFileWithNotes("Lettings.docx", p(run("The grower keeps the orchard."), ...at) + p(run(left), mark(2), run(" The barn stays shut.")), notes("the grower"));
    expect((await findings(now(), old)).filter((l) => l.includes("Letter of"))).toEqual([
      expect.stringMatching(/^- the file: the footnote "Letter of the grower, 4 May 2026, held by the a…" in "Ines Tolvard keeps the orchard\." is on no page now, and still in the file.* Put it back where it stood, or take it out/u),
    ]);
    expect((await findings(now(mark(1)), old)).filter((l) => l.includes("Letter of"))).toEqual([]);
  });

  it("names new footnotes in the text's own size where the file has a style for them", async () => {
    const small = '<w:style w:type="paragraph" w:styleId="NoteWords"><w:name w:val="footnote text"/><w:rPr><w:sz w:val="16"/></w:rPr></w:style>';
    const body = p(run("Rent is due at midwinter"), '<w:r><w:footnoteReference w:id="1"/></w:r>');
    const old = wordFile("Lettings.docx", para("Rent is due at midwinter"));
    const now = wordFileWithNotes("Lettings, with notes.docx", body, ["The day is 21 December."]);
    withStyles(old, small);
    withStyles(now, small);
    expect(await findings(now, old)).toEqual([
      '- the footnotes: they stand as large as the text, in 11 pt: their paragraphs have no style, and the file has one for them, "footnote text", in 8 pt. Give each of their paragraphs that style (<w:pStyle w:val="NoteWords"/>).',
    ]);
    editStyles(now, (xml) => xml.replaceAll('<w:p><w:r><w:footnoteRef/>', '<w:p><w:pPr><w:pStyle w:val="NoteWords"/></w:pPr><w:r><w:footnoteRef/>'), "/word/footnotes.xml");
    expect(await findings(now, old)).toEqual([]);
  });

  it("names the marks of notes that stand flat, as their style did not come with them, and two that read as one number", async () => {
    const mark = (id: number, look = ""): string => `<w:r>${look}<w:footnoteReference w:id="${id}"/></w:r>`;
    const [RAISED, STYLED] = ['<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>', '<w:rPr><w:rStyle w:val="NoteMark"/></w:rPr>'];
    const notes = ["The day is 21 December.", "The barn is let apart."];
    const old = wordFile("Lettings.docx", para("Rent is due at midwinter for the orchard"));
    const letter = (body: string): string => {
      const file = wordFileWithNotes("Lettings.docx", body, notes);
      editStyles(file, (xml) => xml.replaceAll("<w:r><w:footnoteRef/>", `<w:r>${STYLED}<w:footnoteRef/>`), "/word/footnotes.xml");
      return file;
    };
    const apart = (look: string): string => letter(p(run("Rent is due at midwinter"), mark(1, look), run(" for the orchard"), mark(2, look)));
    const flat = expect.stringMatching(/^- the footnotes: the number before each prints as a plain figure against its words, "The day is 21 December\.": the style "NoteMark" is not in the file\. Raise it /u);
    expect(await findings(apart(RAISED), old)).toEqual([flat]);
    expect(await findings(apart(STYLED), old)).toEqual([flat, expect.stringMatching(/^- the text's footnote marks: the marks print as a plain figure among the words, "Rent is due at midwinter for the orchard": /u)]);
    const met = letter(p(run("Rent is due at midwinter for the orchard"), mark(1, RAISED), mark(2, RAISED)));
    expect(await findings(met, old)).toEqual([flat, expect.stringMatching(/^- the paragraph "Rent is due at midwinter for the orchard": the marks of two notes stand side by side in it, /u)]);
    const style = '<w:style w:type="character" w:styleId="NoteMark"><w:name w:val="footnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>';
    const whole = apart(STYLED);
    withStyles(whole, style);
    expect(await findings(whole, old)).toEqual([]);
  });

  it("names a reference that lost its DOI, set in another style, where the others kept theirs", async () => {
    const works = ["Torrand P. Reed beds and river locks. Lock Quarterly", "Marrack O. Wattle hurdles through hard winters. Hedge Review", "Fennock A. Toll houses beside chalk streams. Lock Quarterly", "Brinsop S. Osiers planted under old alders. Hedge Review"];
    const doi = (k: number): string => `10.5555/lock.${k}`;
    const old = wordFile("Reeds.docx", OPENING + works.map((w, k) => para(`[${k + 1}] ${w}, 2019. doi:${doi(k)}`)).join(""));
    const anew = (without: number | null): string => wordFile("Reeds, anew.docx", OPENING + works.map((w, k) => para(`${w.replace(". ", ". (2019). ")}.${k === without ? "" : ` https://doi.org/${doi(k)}`}`)).join(""));
    expect(await findings(anew(1), old)).toEqual([
      '- the references: one has lost the DOI it had, where the others kept theirs: "Marrack O. (2019). Wattle hurdles throu…" its 10.5555/lock.1. Put it back at the entry\'s end, in the form the others have.',
    ]);
    expect(await findings(anew(null), old)).toEqual([]);
  });

  it("names works in brackets where the sentence needs their names, as numbers cited as names leave them", async () => {
    const paper = (...cited: readonly string[]): string => wordFile("Reeds.docx", OPENING + [`Locks silt up slowly ${cited[0]}.`, `Beds were cut as in ${cited[1]}.`, `The rate found by ${cited[2]} is higher.`, `The work is due by (June 2027).`].map((t) => para(t)).join(""));
    const old = paper("[1]", "[2,3]", "[4]");
    expect(await findings(paper("(Torrand, 2011)", "(Marrack, 2019; Fennock &amp; Hale, 2017)", "(Brinsop et al., 2020, p. 4)"), old)).toEqual([
      '- the text: "as in (Marrack, 2019; Fennock & Hale, 2017)" and "by (Brinsop et al., 2020, p. 4)": the sentence needs the names there, and they stand in brackets. Write "as in Marrack (2019) and Fennock and Hale (2017)" and "by Brinsop et al. (2020, p. 4)".',
    ]);
    const range = (cited: string): string => wordFile("Reeds.docx", OPENING + [`Rates reported in ${cited} differ.`, `Range in ${cited}: 4 to 9.`, `Many who took part in (Orr, 2015) rowed.`, `Locks silt up slowly (Torrand, 2011).`].map((t) => para(t)).join(""));
    expect(await findings(range("(Marrack, 2019)"), range("[2]"))).toEqual([expect.stringMatching(/"reported in \(Marrack, 2019\)" and "Range in \(Marrack, 2019\)": .*Write "reported in Marrack \(2019\)" and "Range in Marrack \(2019\)"\.$/u)]);
    expect(await findings(paper("(Torrand, 2011; Orr, 2015)", "Marrack (2019) and Fennock and Hale (2017)", "Brinsop et al. (2020)"), old)).toEqual([]);
  });

  it("names a link and a comment that are gone, each with its words and where it stood", async () => {
    const pays = (inner: string): string => p(run("Pay through "), inner, run(" by the first of the month."));
    const old = linkedFile("Lettings.docx", pays(link("rId71", "the estate's page")) + p(run("Dogs stay on the lead."), '<w:r><w:commentReference w:id="3"/></w:r>'), { rId71: "https://plots.example/pay" });
    withComments(old, `<w:comment w:id="3" w:author="Proofreader" w:date="2026-03-02T09:00:00Z" w:initials="R">${para("Even in the car park?")}</w:comment>`);
    const now = wordFile("Lettings.docx", pays(run("the estate's page")) + para("Dogs stay on the lead."));
    expect(await findings(now, old)).toEqual([
      `- the text: the link "the estate's page" in "Pay through the estate's page by the first of t…" and the comment "Even in the car park?" in "Dogs stay on the lead." are gone.`,
    ]);
  });

  it("knows a link of a list of figures that LibreOffice made a field, and each change of a paragraph's look, all of which it numbers 0", async () => {
    const figures = (entry: string): string => p(begin(' TOC \\c "Figure" \\h '), entry, fld("end"));
    const page = "https://plots.example/slip";
    const linked = linkedFile("Lettings.docx", OPENING + figures(link("rId71", "Figure 1: The slip")), { rId71: page });
    expect(await findings(wordFile("Lettings.docx", OPENING + figures(field(`HYPERLINK "${page}"`, "Figure 1: The slip"))), linked)).toEqual([]);
    const set = (text: string, id: number): string =>
      `<w:p><w:pPr><w:jc w:val="both"/><w:pPrChange w:id="${id}" w:author="Proofreader" w:date="2026-03-02T09:00:00Z"><w:pPr/></w:pPrChange></w:pPr>${run(text)}</w:p>`;
    const rules = ["Each grower holds one key.", "Dogs stay on the lead.", "Gates are shut at dusk."];
    const old = wordFile("Rules.docx", OPENING + rules.map((t, k) => set(t, 21 + k)).join(""));
    expect(await findings(wordFile("Rules.docx", OPENING + rules.map((t) => set(t, 0)).join("")), old)).toEqual([]);
    expect(await findings(wordFile("Rules.docx", OPENING + rules.map((t, k) => (k === 1 ? para(t) : set(t, 0))).join("")), old)).toEqual(["- the text: the tracked change by Proofreader is gone."]);
    expect(await findings(wordFile("Rules.docx", OPENING + rules.map((t, k) => (k > 0 ? para(t) : set(t, 0))).join("")), old)).toEqual(["- the text: 2 tracked changes (by Proofreader) are gone."]);
  });

  it("names a contents list that lacks a new heading, and says nothing where it was as wrong before", async () => {
    const body = (listed: readonly string[], ...heads: string[]): string =>
      toc(listed.map((h) => [1, h, "1"] as const)) + heads.map((h) => para(h, "Heading1") + para(`Terms of the ${h.toLowerCase()}.`)).join("");
    const file = (...a: Parameters<typeof body>): string => withTocStyles(wordFile("Lettings.docx", body(...a)));
    const old = file(["Rent", "Fences"], "Rent", "Fences");
    expect(await findings(file(["Rent", "Fences"], "Rent", "Water", "Fences"), old)).toEqual([
      '- the contents list: it lacks "Water". Write its entries again from the headings, each with its page.',
    ]);
    expect(await findings(file(["Rent", "Fences", "Water"], "Rent", "Fences", "Water"), old)).toEqual([]);
    expect(await findings(file(["Rent"], "Rent", "Water", "Fences"), file(["Rent"], "Rent", "Fences"))).toEqual([]);
    // The heading the list stands under is its title.
    const titled = withTocStyles(wordFile("Lettings.docx", para("Contents", "Heading1") + body(["Rent"], "Rent")));
    expect(await findings(titled, wordFile("Lettings.docx", para("Rent", "Heading1") + para("Terms of the rent.")))).toEqual([]);
  });

  it("reads a contents list's numbers without the stop that closes a heading's, and names the entry missing and those one too low", async () => {
    const HEADS = ["Rent", "Fences", "Water", "Dogs", "Gates", "Bees"];
    const file = (listed: readonly string[], heads: readonly string[]): string =>
      withTocStyles(wordFile("Lettings.docx", toc(listed.map((h, k) => [1, `${k + 1}\t${h}`, "1"] as const)) + heads.map((h, k) => para(`${k + 1}. ${h}`, "Heading1") + para(`Terms of the ${h.toLowerCase()}.`)).join("")));
    const old = file(HEADS, HEADS);
    expect(await findings(file(HEADS, HEADS), old)).toEqual([]);
    const more = ["Rent", "Tools", ...HEADS.slice(1)];
    expect(await findings(file(more, more), old)).toEqual([]);
    expect(await findings(file(HEADS, more), old)).toEqual([
      '- the contents list: it lacks "Tools" and numbers "Fences" 2, not 3, "Water" 3, not 4, "Dogs" 4, not 5 and 2 more. Write its entries again from the headings, each with its page.',
    ]);
  });

  it("names a contents list whose page numbers cannot be right, a typed one too, and not one of a single page", async () => {
    const HEADS = ["Rent", "Fences", "Water"];
    const heads = (between: string): string => HEADS.map((h) => para(h, "Heading1") + para(`Terms of the ${h.toLowerCase()}.`)).join(between);
    const listed = (pages: readonly number[]): string => toc(HEADS.map((h, k) => [1, h, String(pages[k])] as const));
    const typed = (pages: readonly number[]): string => HEADS.map((h, k) => `<w:p><w:r><w:t>${h}</w:t><w:tab/><w:t>${pages[k]}</w:t></w:r></w:p>`).join("");
    const old = withTocStyles(wordFile("Lettings.docx", heads("")));
    for (const list of [listed, typed]) {
      const file = (pages: readonly number[], between: string): string => withTocStyles(wordFile("Lettings.docx", list(pages) + heads(between)));
      const SAME = "- the contents list: each of its 3 entries gives page 1, and they stand on several. Write the page each heading stands on, or have Word update the list, as it numbers its pages.";
      expect(await findings(file([1, 1, 1], PAGE_BREAK), old)).toEqual([SAME]);
      expect(await findings(file([1, 2, 3], PAGE_BREAK), old)).toEqual([]);
      expect(await findings(file([1, 1, 1], ""), old)).toEqual([]);
      expect(await findings(file([1, 3, 2], PAGE_BREAK), old)).toEqual([expect.stringContaining('it gives page 2 for "Water", which comes after "Fences" on page 3')]);
      expect(await findings(file([3, 1, 1], PAGE_BREAK), old)).toEqual([expect.stringContaining('it gives page 1 for "Fences" and "Water", which come after "Rent" on page 3')]);
      expect(await findings(file([1, 1, 1], PAGE_BREAK), file([1, 1, 1], PAGE_BREAK))).toEqual([]);
    }
  });

  it("reads a line of dots to write on, which is no entry of a contents list, at once", async () => {
    const signed = wordFile("Lettings.docx", OPENING + para(`Signed ${".".repeat(200)}`) + CLOSING);
    expect(await findings(signed, wordFile("Lettings.docx", OPENING + CLOSING))).toEqual([]);
  });

  it("names a reference that shows its heading's old words, and one whose heading's bookmark is gone", async () => {
    const see = p(run("Repairs are set out under "), field(" REF _Ref501 \\h ", "Fences"), run(" below."));
    const old = wordFile("Lettings.docx", see + marked("_Ref501", "Fences") + CLOSING);
    expect(await findings(wordFile("Lettings.docx", see + marked("_Ref501", "Fences and gates") + CLOSING), old)).toEqual([
      '- the text: a reference shows what its place was before: "Fences" in "Repairs are set out under Fences below." leads to words that are "Fences and gates" now. Write what each leads to into the field\'s shown words.',
    ]);
    expect(await findings(wordFile("Lettings.docx", see + para("Fences", "Heading1") + CLOSING), old)).toEqual([
      '- the text: a reference leads to a place that is gone, in "Repairs are set out under Fences below.": Word writes an error there when it updates its fields. Lead the reference to where those words are now, or take it out.',
    ]);
    // A link with an address of its own leads into another document.
    const link = (of: string): string => p(run("Repairs are set out under "), `<w:hyperlink ${of}>${run("Fences")}</w:hyperlink>`);
    const linked = async (of: string): Promise<string[]> => await findings(wordFile("Lettings.docx", link(of) + CLOSING), wordFile("Lettings.docx", OPENING + CLOSING));
    expect(await linked('w:anchor="_Ref501"')).toEqual([
      '- the text: a link leads to a place that is gone, in "Repairs are set out under Fences". Lead the link to where those words are now, or take it off its words.',
    ]);
    expect(await linked('r:id="rId1" w:anchor="fences"')).toEqual([]);
  });

  it("says nothing of a reference to a place in a header, or in a document that Word takes in as it opens the file", async () => {
    const see = p(run("The yard stands on plot "), field(" REF Plot \\h ", "14"), run("."));
    const old = wordFile("Lettings.docx", OPENING + CLOSING, para("Plot 14"));
    const lost = [expect.stringContaining('a reference leads to a place that is gone, in "The yard stands on plot 14."')];
    expect(await findings(wordFile("Lettings.docx", OPENING + see + CLOSING, para("Plot 14")), old)).toEqual(lost);
    expect(await findings(wordFile("Lettings.docx", OPENING + see + CLOSING, p(run("Plot "), '<w:bookmarkStart w:id="7" w:name="Plot"/>', run("14"), '<w:bookmarkEnd w:id="7"/>')), old)).toEqual([]);
    expect(await findings(wordFile("Lettings.docx", OPENING + see + CLOSING + '<w:altChunk r:id="rIdTaken"/>', para("Plot 14")), old)).not.toEqual(expect.arrayContaining(lost));
  });

  it("names the bold a paragraph written anew lost, and one that is bold from end to end", async () => {
    const old = wordFile("Lettings.docx", OPENING + p(run("Notice is "), look("six weeks", "<w:b/>"), run(" on either side, given in writing.")));
    const now = (paragraph: string): string => wordFile("Lettings.docx", OPENING + paragraph);
    expect(await findings(now(para("Notice is six months on either side, given in writing.")), old)).toEqual([
      '- the text: words that were bold in a paragraph are plain now: "six weeks" in "Notice is six months on either side, gi…". Write the paragraph\'s words into the runs that held them, so each keeps its look.',
    ]);
    expect(await findings(now(p(look("Notice is six months on either side, given in writing.", "<w:b/>"))), old)).toEqual([
      '- the text: a paragraph is bold from end to end now, where only some words were: "six weeks" in "Notice is six months on either side, gi…". Write the paragraph\'s words into the runs that held them, so each keeps its look.',
    ]);
    expect(await findings(now(p(run("Notice is "), look("six months", "<w:b/>"), run(" on either side, given in writing."))), old)).toEqual([]);
  });

  it("names a new paragraph in a typeface and size of its own", async () => {
    const old = wordFile("Lettings.docx", OPENING + CLOSING);
    const odd = p(look("Ladders are kept in the barn.", '<w:rFonts w:ascii="Lucida Console" w:hAnsi="Lucida Console"/><w:sz w:val="28"/>'));
    const [line, ...rest] = await findings(wordFile("Lettings.docx", OPENING + CLOSING + odd), old);
    expect(rest).toEqual([]);
    expect(line).toMatch(/^- the text: a new paragraph shows in Lucida Console 14, where the document's others show in .+: "Ladders are kept in the barn\."\. /u);
    expect(await findings(wordFile("Lettings.docx", OPENING + CLOSING + para("Ladders are kept in the barn.")), old)).toEqual([]);
  });

  it("names a header that went from a file with new words in its text, but of another file written from it none", async () => {
    const [rent, dogs] = [para("The rent falls due on the first of June."), para("Dogs stay on the lead.")];
    const old = wordFile("Lettings.docx", OPENING + rent + CLOSING, para("Orchard Lettings, 4 Pear Lane"));
    expect(await findings(wordFile("Lettings.docx", OPENING + rent + dogs + CLOSING), old)).toEqual(['- the file: the header "Orchard Lettings, 4 Pear Lane" is gone.']);
    const notice = ["Fruit picking begins on the ninth of August.", "Bring a basket and stout shoes.", "Children pick with a grown-up.", "Scales stand by the barn door."].map((t) => para(t)).join("");
    expect((await findings(wordFile("Notice.docx", notice), old)).filter((l) => l.includes("header"))).toEqual([]);
  });

  it("says nothing of a small line over an address, nor of the header its words came from", async () => {
    const old = wordFile("Lettings.docx", OPENING + CLOSING, para("Orchard Lettings, 4 Pear Lane"));
    const small = p(look("Orchard Lettings, 4 Pear Lane", '<w:sz w:val="14"/>'));
    expect(await findings(wordFile("Lettings.docx", small + OPENING + CLOSING), old)).toEqual([]);
    const [gone] = await findings(wordFile("Lettings.docx", OPENING + CLOSING), old);
    expect(gone).toBe('- the file: the header "Orchard Lettings, 4 Pear Lane" is gone.');
  });

  it("tells of a total by the rows above it", async () => {
    const plan = (roof: string): string => wordFile("Roof.docx", table(["Part", "Cost"], ["Scaffold", "9,600"], ["Roof", roof], ["Total", "67,600"]));
    expect(await findings(plan("61,400"), plan("58,000"))).toContain(
      `- a table's row ("Total | 67,600"): "67,600" was the sum of the rows above it and no longer is: they add up to 71,000. Put right the one that is wrong, or, if these figures were given so, leave them and name this in your reply.`,
    );
  });

  it("takes no rate for the sum of rows that all held nought", async () => {
    const plan = (last: string, ...costs: readonly string[]): string =>
      wordFile("Roof.docx", table(["Part", "Cost"], ["Scaffold", costs[0] ?? ""], ["Roof", costs[1] ?? ""], [last, "0.00"]));
    const rate = "Overheads (% of total cost)";
    expect((await findings(plan(rate, "60.00", "40.00"), plan(rate, "0.00", "0.00"))).join()).not.toContain("was the sum");
    expect(await findings(plan("Total", "60.00", "40.00"), plan("Total", "0.00", "0.00"))).toContain(
      `- a table's row ("Total | 0.00"): "0.00" was the sum of the rows above it and no longer is: they add up to 100.00. Put right the one that is wrong, or, if these figures were given so, leave them and name this in your reply.`,
    );
  });

  it("tells where else such a total stands, as it stood there before", async () => {
    const plan = (roof: string, more = ""): string =>
      wordFile("Roof.docx", para("The works come to £67,600 in all, as the table shows.") + table(["Part", "Cost"], ["Scaffold", "£9,600"], ["Roof", roof], ["Total", "£67,600"]) + para(`The barn is worth £167,600${more}.`));
    expect(await findings(plan("£61,400", " and the shed £67,600"), plan("£58,000"))).toContain(
      `- a table's row ("Total | £67,600"): "£67,600" was the sum of the rows above it and no longer is: they add up to £71,000; "£67,600" stands in the text ("The works come to £67,600 in all, as the table shows.") too. Put right the one that is wrong, or, if these figures were given so, leave them and name this in your reply.`,
    );
  });

  it("tells of a sum that no label calls one, once its own rows no longer make it", async () => {
    const rows = [["", "2031", "2030"], ["Entry fees", "1,410.00", "1,655.00"], ["Raffle", "742.40", "548.90"], ["Taken in", "2,152.40", "2,203.90"], ["Hall hire", "1,740.00", "1,320.00"], ["Prizes", "684.20", "611.40"], ["Printing", "75.20", "0.00"]];
    const book = (spent: readonly string[], hall = "1,740.00"): string => wordFile("Fair.docx", table(...rows.map((r) => (r[0] === "Hall hire" ? [r[0], hall, "1,320.00"] : r)), ["Spent", ...spent]));
    const old = book(["2,499.40", "1,931.40"]);
    const said = (row: string, shown: string, makes: string): string =>
      `- a table's row ("${row}"): "${shown}" was the sum of the rows from "Hall hire" to "Printing" and no longer is: they add up to ${makes}. Put right the one that is wrong, or, if these figures were given so, leave them and name this in your reply.`;
    expect(await findings(book(["1,499.40", "1,931.40"]), old)).toContain(said("Spent | 1,499.40 | 1,931.40", "1,499.40", "2,499.40"));
    expect(await findings(book(["2,499.40", "1,931.40"], "1,840.00"), old)).toContain(said("Spent | 2,499.40 | 1,931.40", "2,499.40", "2,599.40"));
    // Two rows that come to a figure in one column alone may do so by chance, as small figures do in two.
    const pair = (n: string): string => wordFile("Fair.docx", table(["Stall", "Paces"], ["Cakes", "12"], ["Books", "18"], ["Plants", n]));
    expect((await findings(pair("40"), pair("30"))).join()).not.toContain("was the sum");
    const small = (n: string): string => wordFile("Fair.docx", table(["Stall", "Tables", "Chairs"], ["Cakes", "2", "4"], ["Books", "3", "5"], ["Plants", n, "9"]));
    expect((await findings(small("6"), small("5"))).join()).not.toContain("was the sum");
  });

  it("tells of a row that was one row above it less another, once a change was not carried into it", async () => {
    const book = (paid: string, left: readonly string[], ...more: readonly string[][]): string =>
      wordFile("Fair.docx", table(["", "2031", "2030"], ["Taken in", "£2,152.40", "£2,203.90"], ["Paid out", paid, "£1,931.40"], ...more, ["Left over", ...left]));
    const old = book("£2,049.40", ["£103.00", "£272.50"]);
    const said = (shown: string, was: string): string =>
      `- a table's row ("Left over | ${shown} | £272.50"): "${shown}" ${was}. Put right the one that is wrong, or, if these figures were given so, leave them and name this in your reply.`;
    expect(await findings(book("£2,349.40", ["£103.00", "£272.50"]), old)).toEqual([
      said("£103.00", 'was "Taken in" less "Paid out" and no longer is: £2,152.40 less £2,349.40 makes -£197.00'),
    ]);
    expect(await findings(book("£2,349.40", ["-£197.00", "£272.50"]), old)).toEqual([]);
    // A row put in between is a part of what is left over.
    expect(await findings(book("£2,049.40", ["£63.00", "£272.50"], ["Loan paid off", "£40.00", "£0.00"]), old)).toEqual([]);
    // And so is one put in above the two, where the figure went along.
    const brought = (left: string): string => wordFile("Fair.docx", table(["", "2031", "2030"], ["Brought forward", "£1,200.00", "£0.00"], ["Taken in", "£2,152.40", "£2,203.90"], ["Paid out", "£2,049.40", "£1,931.40"], ["Left over", left, "£272.50"]));
    expect(await findings(brought("£1,303.00"), old)).toEqual([]);
    expect(await findings(brought("£1,203.00"), old)).toEqual([expect.stringContaining('was "Taken in" less "Paid out" and no longer is')]);
    const halls = (north: string): string => wordFile("Fair.docx", table(["", "2031"], ["North hall", north], ["South hall", "12,041"], ["Seats", "30,654"]));
    expect(await findings(halls("18,163"), halls("18,613"))).toEqual([
      '- a table\'s row ("Seats | 30,654"): "30,654" was "North hall" and "South hall" together and no longer is: 18,163 and 12,041 make 30,204. Put right the one that is wrong, or, if these figures were given so, leave them and name this in your reply.',
    ]);
    // Small figures come to one another by chance.
    const stalls = (books: string): string => wordFile("Fair.docx", table(["Stall", "Tables"], ["Cakes", "30"], ["Books", books], ["Plants", "12"]));
    expect(await findings(stalls("16"), stalls("18"))).toEqual([]);
  });

  it("tells of a long figure that stood in two places and was changed in one", async () => {
    const book = (over: string, words: string): string => wordFile("Fair.docx", para(`We ended the year ${words} up on the year before.`) + table(["", "2031"], ["Taken in", "9,152.40"], ["Up on the year before", over]));
    const [line, ...rest] = await findings(book("£1,575.50", "£2,575.50"), book("£2,575.50", "£2,575.50"));
    expect(rest).toEqual([]);
    expect(line).toBe('- the text ("We ended the year £2,575.50 up on the year before."): it still says "£2,575.50", where a table\'s row now says "£1,575.50". Make them agree, unless it means another figure.');
    expect(await findings(book("£1,575.50", "£1,575.50"), book("£2,575.50", "£2,575.50"))).toEqual([]);
    // One of a plan or of a day stays, and of three digits two places may have the same by chance.
    const plan = (over: string): string => wordFile("Fair.docx", para("The plan was to end the year £2,575.50 up on the year before.") + table(["", "2031"], ["Taken in", "9,152.40"], ["Up on the year before", over]));
    expect(await findings(plan("£1,575.50"), plan("£2,575.50"))).toEqual([]);
    const next = (words: string) => (tar: string): string => wordFile("Fair.docx", para(words) + table(["Item", "Budget"], ["Tar", tar], ["Rope", "£750"]));
    const [spent, wanted] = [next("Tar came to £2,150 this year."), next("Tar takes £2,150, most of it for the gigs.")];
    expect(await findings(spent("£2,400"), spent("£2,150"))).toEqual([]);
    expect(await findings(wanted("£2,400"), wanted("£2,150"))).toEqual([expect.stringContaining('it still says "£2,150"')]);
    expect(await findings(book("£180", "£212"), book("£212", "£212"))).toEqual([]);
  });

  it("names a sum and a stand-in for a name in a file no earlier one is known of", async () => {
    const { text } = await ao("check", wordFile("Orchard.docx", OPENING + para("A 10% margin on the £400 total is £38.") + para("Signed: [Name]") + CLOSING));
    expect(text).toContain('10% margin on the £400 total makes £40, not £38. Put right the one that is wrong, or, if these figures were given so, leave them');
    expect(text).toContain('the text ("Signed: [Name]"): "[Name]" still stands there for the real words.');
    // One to fill in, by its name, is to hold such words.
    const blank = wordFile("Orchard - blank template.docx", OPENING + para("Signed: [Name]") + CLOSING);
    expect((await ao("check", blank)).text).not.toContain("real words");
    expect(await findings(blank, wordFile("Orchard.docx", OPENING + para("Signed: Isbet Rowe") + CLOSING))).not.toContainEqual(expect.stringContaining("real words"));
  });

  it("names the gaps of an address with the others of a letter", async () => {
    const letter = wordFile("Orchard.docx", ["[Address line 1]", "[Town]", "[Postcode]"].map((t) => para(t)).join("") + OPENING + CLOSING);
    expect((await ao("check", letter)).text).toMatch(/"\[Address line 1\]", "\[Town\]" and "\[Postcode\]" still stand there for the real words\./u);
  });

  it("says nothing of a box to tick, which stands in the face that has the sign", async () => {
    const box = look("☐", '<w:rFonts w:ascii="MS Gothic" w:hAnsi="MS Gothic" w:eastAsia="MS Gothic"/><w:sz w:val="28"/>');
    const old = wordFile("Lettings.docx", OPENING + CLOSING);
    expect(await findings(wordFile("Lettings.docx", OPENING + CLOSING + p(box) + p(run("The barn "), box)), old)).toEqual([]);
    const beside = OPENING.replace("</w:p>", `${box}</w:p>`);
    expect(await findings(wordFile("Lettings.docx", beside + CLOSING), old)).toEqual([]);
  });

  it("names Chinese words whose typeface was set for Latin letters only", async () => {
    const words = "果园租约条款";
    const fonts = (latin: string, asian: string): string => `<w:rFonts w:ascii="${latin}" w:hAnsi="${latin}" w:eastAsia="${asian}"/>`;
    const old = wordFile("Lettings.docx", p(look(words, fonts("SimSun", "SimSun"))));
    expect(await findings(wordFile("Lettings.docx", p(look(words, fonts("KaiTi", "SimSun")))), old)).toEqual([
      `- the text: "${words}" is set in KaiTi for Latin letters only, and shows in SimSun. Set the run's East Asian typeface too: w:eastAsia="KaiTi" in its w:rFonts.`,
    ]);
    expect(await findings(wordFile("Lettings.docx", p(look(words, fonts("KaiTi", "KaiTi")))), old)).toEqual([]);
  });

  it("names the words changed without a record where the file holds tracked changes, and not a change that is one", async () => {
    const ins = (id: number, author: string, text: string): string => `<w:ins w:id="${id}" w:author="${author}" w:date="2026-03-02T09:00:00Z">${run(text)}</w:ins>`;
    const reviewed = p(run("Rent rises "), ins(11, "Proofreader", "with prices "), run("each spring."));
    const old = wordFile("Lettings.docx", reviewed + CLOSING);
    expect(await findings(wordFile("Lettings.docx", reviewed + para("The gate is locked at ten and opened at dawn.")), old)).toEqual([
      '- the text: the file holds tracked changes still to be answered, and a paragraph was changed without a record: "The gate is locked at ten and opened at dawn.". Make the change as a tracked change, or say in your reply where the file changed.',
    ]);
    const tracked = p(run("The gate is locked at "), ins(12, "Agent", "ten or "), run("dusk and opened at dawn."));
    expect(await findings(wordFile("Lettings.docx", reviewed + tracked), old)).toEqual([]);
    // LibreOffice puts a space of no width beside a picture that a change moved.
    expect(await findings(wordFile("Lettings.docx", reviewed + CLOSING.replace(/(<w:t[^>]*>)/u, "$1\u200b")), old)).toEqual([]);
    const taken = para("Rent rises with prices each spring.") + para("The gate is locked at ten and opened at dawn.");
    expect(await findings(wordFile("Lettings.docx", taken), old)).toEqual(['- the text: the tracked change "with prices" by Proofreader is gone.']);
  });

  it("says nothing of a tracked change that went with its whole section, and names one lost with a paragraph of a section that stands", async () => {
    const ins = (id: number, text: string): string => p(`<w:ins w:id="${id}" w:author="Proofreader" w:date="2026-03-02T09:00:00Z">${run(text)}</w:ins>`);
    const boats = marked("_Ref811", "Storing a boat") + ["A rack costs 90 a year.", "A boat lies bottom up in its rack.", "Oars lie beneath it.", "Whoever takes one out writes the hour on the slate.", "It is wiped on coming home."].map((t) => para(t)).join("");
    const [late, keys] = [ins(12, "A late payer loses the rack."), marked("_Ref812", "Keys") + para("Each grower holds one key.") + CLOSING];
    const old = wordFile("Rules.docx", OPENING + boats + late + keys);
    expect(await findings(wordFile("Rules.docx", OPENING + keys), old)).toEqual([]);
    expect(await findings(wordFile("Rules.docx", OPENING + boats + keys), old)).toEqual(['- the text: the tracked change "A late payer loses the rack." by Proofreader is gone.']);
  });

  it("lets a blank made from a finished file go without its answers, their tracked changes and its comments", async () => {
    const ins = `<w:ins w:id="11" w:author="Proofreader" w:date="2026-03-02T09:00:00Z">${run("by the north gate")}</w:ins>`;
    const asked = (n: number): string => para(`${n}. Say how plot ${n} is reached, who holds its key and when it was last looked over.`);
    const answer = (n: number): string => para(`Plot ${n} is reached by the long lane past the pump, the tenant holds the key with a second one in the shed, and it was last looked over in the week before the picking began.`);
    const form = (answers: (n: number) => string): string => [1, 2, 3, 4, 5, 6].map((n) => asked(n) + answers(n)).join("");
    const closed = "Send it back by the end of the month.";
    const old = wordFile("Plot review 2026.docx", form(answer) + p(run("Visitors come in "), ins, run(".")) + p(run(closed), '<w:r><w:commentReference w:id="3"/></w:r>'));
    withComments(old, `<w:comment w:id="3" w:author="Proofreader" w:date="2026-03-02T09:00:00Z" w:initials="R">${para("Ask the tenant again.")}</w:comment>`);
    const cleared = form(() => para("")) + para(closed);
    for (const name of ["Plot review - blank template.docx", "Plot review template.docx"]) expect(await findings(wordFile(name, cleared), old)).toEqual([]);
    expect(await findings(wordFile("Plot review 2027.docx", cleared), old)).toEqual([
      '- the text: the comment "Ask the tenant again." in "Send it back by the end of the month." and the tracked change "by the north gate" by Proofreader are gone.',
      expect.stringMatching(/^- the text: it holds 117 words and held 340: /u),
    ]);
  });

  it("takes a pending change turned down or taken for no change without a record", async () => {
    const ins = (id: number, text: string): string => `<w:ins w:id="${id}" w:author="Proofreader" w:date="2026-03-02T09:00:00Z">${run(text)}</w:ins>`;
    const old = wordFile("Lettings.docx", p(run("Rent rises each spring"), ins(11, " with prices"), run(".")) + CLOSING);
    const tracked = p(run("The gate is locked at "), ins(12, "ten or "), run("dusk and opened at dawn."));
    for (const answered of ["Rent rises each spring.", "Rent rises each spring with prices."])
      expect(await findings(wordFile("Lettings.docx", para(answered) + tracked), old)).toEqual([]);
    expect(await findings(wordFile("Lettings.docx", para("Rent rises each autumn.") + tracked), old)).toEqual([
      '- the text: other changes were recorded, and a paragraph was changed without a record: "Rent rises each autumn.". Make the change as a tracked change, or say in your reply where the file changed.',
    ]);
  });

  it("takes a pending insertion typed over in a new one for no change without a record, and the words beside it for one", async () => {
    const by = (day: number): string => `w:author="Agent" w:date="2026-03-0${day}T09:00:00Z"`;
    const fee = (day: number, now: string, unit = "day"): string =>
      p(run("The fee is "), `<w:del w:id="21" ${by(1)}><w:r><w:delText>40.00</w:delText></w:r></w:del><w:ins w:id="22" ${by(day)}>${run(now)}</w:ins>`, run(` a ${unit}.`));
    const old = wordFile("Lettings.docx", fee(1, "42.00") + CLOSING);
    expect(await findings(wordFile("Lettings.docx", fee(2, "43.50") + CLOSING), old)).toEqual([]);
    expect(await findings(wordFile("Lettings.docx", fee(2, "43.50", "week") + CLOSING), old)).toEqual([
      '- the text: other changes were recorded, and a paragraph was changed without a record: "The fee is 40.00 a week.". Make the change as a tracked change, or say in your reply where the file changed.',
    ]);
  });

  it("takes an insertion made again with other words for no change without a record, where another line's insertion holds those words", async () => {
    const by = 'w:author="Agent" w:date="2026-03-02T00:00:00Z"';
    const fee = (day: string, now: string): string => p(`<w:del w:id="21" ${by}><w:r><w:delText>${day}</w:delText></w:r></w:del>`, `<w:ins w:id="22" ${by}>${run(now)}</w:ins>`);
    const old = wordFile("Lettings.docx", fee("15.20", "15.90") + fee("15.40", "16.10") + CLOSING);
    expect(await findings(wordFile("Lettings.docx", fee("15.20", "16.10") + fee("15.40", "16.30") + CLOSING), old)).toEqual([]);
  });

  it("takes a change for recorded where refusing it gives the old text back, a definition moved and changed in a word too", async () => {
    let id = 40;
    const by = 'w:author="Agent" w:date="2026-05-04T10:00:00Z"';
    const put = (...runs: string[]): string => `<w:ins w:id="${id++}" ${by}>${runs.join("")}</w:ins>`;
    const out = (text: string): string => `<w:del w:id="${id++}" ${by}><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`;
    const mark = (kind: "ins" | "del"): string => `<w:pPr><w:rPr><w:${kind} w:id="${id++}" ${by}/></w:rPr></w:pPr>`;
    const TERMS = ["Bed means a plot of up to ten metres.", "Plot means a bed let to one tenant.", "Tenant means who pays the rent.", "Yard means the ground by the gate."];
    const [bed = "", plot = "", tenant = "", yard = ""] = TERMS;
    const old = wordFile("Lettings.docx", TERMS.map((t) => para(t)).join("") + CLOSING);
    const moved = p(mark("ins"), put(run("Allotment means a bed let to one tenant.")));
    // A change of a reviewed file is often in pieces, wherever its runs end.
    const gone = p(mark("del"), out(plot.slice(0, 13)), out(plot.slice(13)));
    const file = (...last: string[]): string => wordFile("Lettings.docx", moved + para(bed) + gone + last.join("") + CLOSING);
    const reworded = p(run("Tenant means who pays the "), out("rent"), put(run("fee")), run("."));
    expect(await findings(file(reworded, para(yard)), old)).toEqual([]);
    const held = (...paras: string[]): string => wordFile("Lettings.docx", control("terms", ...paras) + CLOSING);
    expect(await findings(held(moved, para(bed), gone, reworded, para(yard)), held(...TERMS.map((t) => para(t))))).toEqual([]);
    expect(await findings(file(para(tenant), para("Yard means the ground behind the gate.")), old)).toEqual([
      '- the text: other changes were recorded, and a paragraph was changed without a record: "Yard means the ground behind the gate.". Make the change as a tracked change, or say in your reply where the file changed.',
    ]);
  });

  it("asks for no footer whose place a new header took, and for no small print where all of it was made large", async () => {
    const body = OPENING + CLOSING;
    const foot = { id: "rIdF1", file: "footer-lettings.xml", kind: "footer" as const, blocks: para("Draft 3 of the lettings") };
    const footed = wordFileWithParts("Lettings.docx", `${body}<w:sectPr><w:footerReference w:type="default" r:id="rIdF1"/><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>`, [foot]);
    expect(await findings(wordFile("Lettings.docx", body, para("Lettings, for the orchard committee")), footed)).toEqual([]);
    expect(await findings(wordFile("Lettings.docx", body), footed)).toEqual([expect.stringContaining('the footer "Draft 3 of the lettings" is gone')]);
    const tabbed = { ...foot, blocks: p(run("Orchard Lettings"), "<w:r><w:tab/></w:r>", run("Draft 3")) };
    expect(await findings(wordFile("Lettings.docx", body), wordFileWithParts("Lettings.docx", `${body}<w:sectPr><w:footerReference w:type="default" r:id="rIdF1"/><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>`, [tabbed]))).toEqual([
      expect.stringContaining('the footer "Orchard Lettings Draft 3" is gone'),
    ]);
    const numbered = { ...foot, blocks: p(begin(" PAGE "), fld("end")) };
    expect(await findings(wordFileWithParts("Lettings.docx", `${body}<w:sectPr><w:footerReference w:type="default" r:id="rIdF1"/><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>`, [numbered]), footed)).toEqual([]);
    const sized = (size: number): string => {
      const file = wordFile("Lettings.docx", body);
      editStyles(file, (xml) => xml.replace('<w:sz w:val="22"/>', `<w:sz w:val="${size}"/>`));
      return file;
    };
    expect(await findings(sized(36), sized(22))).toEqual([]);
    expect(await findings(sized(18), sized(22))).toEqual([expect.stringContaining("(Calibri 11 before, Calibri 9 now)")]);
  });

  it("says nothing of the typeface of a new cover, and names the same words with no page of their own", async () => {
    const title = p(look("Lettings of the orchard", '<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:sz w:val="68"/>'));
    const old = wordFile("Lettings.docx", OPENING + CLOSING);
    expect(await findings(wordFile("Lettings.docx", title + PAGE_BREAK + OPENING + CLOSING), old)).toEqual([]);
    expect(await findings(wordFile("Lettings.docx", title + OPENING + CLOSING), old)).toEqual([expect.stringContaining("a new paragraph shows in Georgia 34")]);
  });

  it("sees the page a new cover ends with a section break in a paragraph of its own", async () => {
    const title = p(look("Lettings of the orchard", '<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:sz w:val="68"/>'));
    const ends = '<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr></w:p>';
    expect(await findings(wordFile("Lettings.docx", title + ends + OPENING + CLOSING), wordFile("Lettings.docx", OPENING + CLOSING))).toEqual([]);
  });

  it("says nothing of a line that shows as its style does, which stood empty before, and names it in a look of its own", async () => {
    const styled = (line: string): string => {
      const file = wordFile("Lettings.docx", `<w:p><w:pPr><w:pStyle w:val="Strapline"/></w:pPr>${line}</w:p>${OPENING}${CLOSING}`);
      editStyles(file, (xml) => xml.replace("</w:styles>", '<w:style w:type="paragraph" w:styleId="Strapline"><w:name w:val="Strapline"/><w:rPr><w:sz w:val="28"/></w:rPr></w:style></w:styles>'));
      return file;
    };
    expect(await findings(styled(run("For the orchard committee")), styled(""))).toEqual([]);
    expect(await findings(styled(look("For the orchard committee", '<w:sz w:val="68"/>')), styled(""))).toEqual([expect.stringContaining("a new paragraph shows in Calibri 34")]);
  });

  it("names a style changed under paragraphs nobody wrote anew, but not where larger letters in the whole text are all that changed", async () => {
    const styled = (size: number, more = ""): string => {
      const file = wordFile("Lettings.docx", para("The orchard is let by the season to one grower.", "Terms") + para("The gate is locked at dusk.", "Terms") + more);
      withStyles(file, `<w:style w:type="paragraph" w:styleId="Terms"><w:name w:val="Terms"/><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:sz w:val="${size}"/></w:rPr></w:style>`);
      return file;
    };
    expect(await findings(styled(28), styled(21))).toEqual([]);
    expect(await findings(styled(28, para("The pump is shared.", "Terms")), styled(21))).toEqual([
      '- the style "Terms" (Georgia 10.5 before, Georgia 14 now): 2 paragraphs nobody wrote anew look otherwise than before. Give the new words a look of their own, not one through the style, unless the whole document was to change.',
    ]);
  });

  it("takes a new typeface of most styles in use for a wish, and names the headings it passed over", async () => {
    const styled = (faces: Readonly<Record<string, string>>): string => {
      const body = [["Lettings", "Part"], ["The orchard is let by the season to one grower.", "Terms"], ["Water", "Clause"], ["The pump is shared.", "Terms"], ["Keep the tap shut.", "Aside"], ["Gates", "Clause"], ["The gate is locked at dusk.", "Terms"]] as const;
      const file = wordFile("Lettings.docx", body.map(([text, style]) => para(text, style)).join(""));
      const level: Readonly<Record<string, string>> = { Part: '<w:pPr><w:outlineLvl w:val="0"/></w:pPr>', Clause: '<w:pPr><w:outlineLvl w:val="1"/></w:pPr>' };
      withStyles(file, ["Part", "Clause", "Terms", "Aside"].map((s) => `<w:style w:type="paragraph" w:styleId="${s}"><w:name w:val="${s}"/>${level[s] ?? ""}<w:rPr><w:rFonts w:ascii="${faces[s]}" w:hAnsi="${faces[s]}"/><w:sz w:val="22"/></w:rPr></w:style>`).join(""));
      return file;
    };
    const all = (face: string): Record<string, string> => ({ Part: face, Clause: face, Terms: face, Aside: face });
    const old = styled(all("Calibri"));
    expect(await findings(styled(all("Georgia")), old)).toEqual([]);
    expect(await findings(styled({ ...all("Calibri"), Terms: "Georgia" }), old)).toEqual([expect.stringContaining('the style "Terms" (Calibri 11 before, Georgia 11 now)')]);
    expect(await findings(styled({ ...all("Georgia"), Clause: "Calibri" }), old)).toEqual([
      '- the text: 2 headings keep Calibri, where the rest of the text is in Georgia now: "Water", "Gates". Give them Georgia too, or say in your reply that they stay.',
    ]);
  });

  it("says so in one line where nothing is wrong, and names a file it cannot take", async () => {
    const old = wordFile("Lettings.docx", OPENING + RENTS + CLOSING);
    const now = wordFile("Lettings.docx", OPENING + RENTS + CLOSING + para("Ladders are kept in the barn."));
    expect(await ao("check", now, "--against", old)).toEqual({ exit: 0, text: "Lettings.docx against Lettings.docx: nothing to mend found in what changed; older faults are not named." });
    expect(await ao("check", now)).toEqual({ exit: 0, text: "Lettings.docx: nothing to mend found." });
    expect(await ao("check", now, "--against", `${old}x`)).toEqual({ exit: 2, text: `ao: no file ${old}x` });
  });

  /** A paragraph of these words, signs of markup among them. */
  const asText = (words: string): string => para(words.replaceAll("<", "&lt;").replaceAll(">", "&gt;"));
  it("names the gap for whom the file is about that is left where another was filled in, with the name that stands there", async () => {
    const letter = (first: string, last: string, day = "[date]"): string =>
      wordFile("Letting.docx", [`The orchard is let to ${first} for the season.`, `Dated ${day}`, `Signed for and on behalf of ${last}`, "The gate was opened on [date]"].map(asText).join("") + CLOSING);
    for (const gap of ["[Tenant]", "[Tenant's name]", "{{tenant_name}}", "<Tenant>"])
      expect(await findings(letter("Till Marrow", gap), letter(gap, gap))).toEqual([
        `- the text ("Signed for and on behalf of ${gap}"): "${gap}" still stands there, where another was filled in as "Till Marrow". Write that there too, or name it in your reply where it is to wait.`,
      ]);
    // Each day is one of its own, a witness another person each time, and a line written anew without it says nothing.
    expect(await findings(letter("Till Marrow", "Till Marrow", "4 May 2027"), letter("[Tenant]", "[Tenant]"))).toEqual([]);
    expect(await findings(letter("Till Marrow", "[Witness]"), letter("[Witness]", "[Witness]"))).toEqual([]);
    const cut = wordFile("Letting.docx", para("The orchard is let for the season.") + CLOSING + para("Dated [date]") + para("Signed for and on behalf of [Tenant]") + para("The gate was opened on [date]"));
    expect((await findings(cut, letter("[Tenant]", "[Tenant]"))).filter((l) => l.includes("still stands there"))).toEqual([]);
  });

  it("names a gap of another form left where others that read the same were filled in", async () => {
    for (const gap of ["{{rent}}", "<Rent>", "<<Rent>>", "[●]"]) {
      const rents = (...as: string[]): string => wordFile("Letting.docx", ["The north orchard costs", "The east orchard costs", "The mill yard costs"].map((what, k) => asText(`${what} ${as[k] ?? gap} a year`)).join("") + CLOSING);
      expect(await findings(rents("£240", "£310"), rents())).toEqual([expect.stringContaining(`"${gap}" still stands there, where 2 others were filled in. Fill it in only where the request or the file gives the words`)]);
    }
  });

  it("names a prompt left where others that read the same were filled in, and none where they were cut or are most of them", async () => {
    const dated = (...days: string[]): string => wordFile("Lettings.docx", ["Let from", "Rent due", "Keys back"].map((what, k) => para(`${what}: ${days[k] ?? "[dd/mm/yyyy]"}`)).join("") + CLOSING);
    expect(await findings(dated("04/05/2027", "18/05/2027"), dated())).toEqual([
      '- the text ("Keys back: [dd/mm/yyyy]"): "[dd/mm/yyyy]" still stands there, where 2 others were filled in. Fill it in only where the request or the file gives the words; else leave it and name it in your reply. Never make one up.',
    ]);
    // Two in one line, of which one is filled in: that one counts too.
    const both = (first: string): string => wordFile("Lettings.docx", para("Let from: [dd/mm/yyyy]").replace("[dd/mm/yyyy]", first === "" ? "[dd/mm/yyyy]" : "04/05/2027") + para("Rent due: [dd/mm/yyyy]").replace("[dd/mm/yyyy]", first === "" ? "[dd/mm/yyyy]" : "18/05/2027") + para(`The keys are lent on ${first === "" ? "[dd/mm/yyyy]" : first} and come back to the office on [dd/mm/yyyy]`) + CLOSING);
    expect(await findings(both("20/05/2027"), both(""))).toEqual([expect.stringContaining('"[dd/mm/yyyy]" still stands there, where 3 others were filled in.')]);
    expect(await findings(dated("04/05/2027"), dated())).toEqual([]);
    expect(await findings(wordFile("Lettings.docx", para("Keys back: [dd/mm/yyyy]") + CLOSING), dated())).toEqual([]);
  });

  it("does not ask for a new date of review, nor for an old name that a contract keeps", async () => {
    const text = (rent: string, who: string): string => [`The tenant pays ${rent} a year for the plot.`, `${who} signs for the tenant.`, "Ada Winterbourne kept the plot until 2019.", "Last reviewed: March 2021"].map((t) => para(t)).join("");
    expect(await findings(wordFile("Lettings.docx", text("310", "Joan Sallow")), wordFile("Lettings.docx", text("240", "Ada Winterbourne")))).toEqual([]);
  });
});
