// What somebody changed in a document between two versions of it, and what of that a third has not.
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { expect, it } from "vitest";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { handChanges, handLost } from "./check/by-hand.ts";
import { limitOf } from "./limit.ts";
import { withPart } from "./testing/book-part.ts";
import { bookFile } from "./testing/books.ts";
import { notedPdf, sticky } from "./testing/noted-pdf.ts";
import { pictureBook } from "./testing/printed-pictures.ts";
import { boxOf, contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { para } from "./testing/toc.ts";
import { withComments, wordFile } from "./testing/word.ts";

const env = process.env;
const changed = (a: string, b: string): Promise<string[] | null> => handChanges(a, b, env, limitOf(env));
const lost = async (a: string, b: string, c: string): Promise<string[] | undefined> => (await handLost(a, b, c, env, limitOf(env)))?.map((f) => `${f.at}: ${f.seen}`);
/** A file of these bytes in a folder of its own. */
const saved = (name: string, bytes: Uint8Array): string => {
  const at = join(mkdtempSync(join(tmpdir(), "ao-by-hand-")), name);
  writeFileSync(at, bytes);
  return at;
};
const GONE = "the person changed this after your last turn, and the file has it no more";

it("names a price, a remark and a sentence that a script wrote over, and none that it kept", async () => {
  const quote = (rate: number, days: number, ...more: string[]): string => {
    const s = new XSheet("Quote");
    [["Slip", 3, 176], ["Terrace", 3, rate], ["Rail", days, 190]].forEach(([work = "", n = 0, r = 0], i) => s.line(i + 2, 1, [{ v: work }, { v: n }, { v: r }, { f: `B${i + 2}*C${i + 2}`, v: Number(n) * Number(r) }]));
    s.line(1, 1, ["Work", "Days", "Rate", "Amount"].map((v) => ({ v })));
    more.forEach((v, i) => s.line(7 + i, 1, [{ v }]));
    return bookFile("Quote.xlsx", [s]);
  };
  const [was, now] = [quote(176, 2), quote(149.5, 2, "Without scaffolding.")];
  // The amounts follow by their formulas: they are nobody's change.
  expect(await changed(was, now)).toEqual(['sheet "Quote": C3 ("Terrace", Rate): 176 is now 149.5', 'sheet "Quote": the row "Without scaffolding." is new in row 7']);
  expect(await lost(was, now, quote(176, 4))).toEqual([`sheet "Quote": ${GONE}: C3 ("Terrace", Rate): 149.5 is 176 again; "Without scaffolding." is not there`]);
  expect(await lost(was, now, quote(149.5, 4, "Without scaffolding.", "Valid until May."))).toEqual([]);
});

it("names a cell of a list of words by its own column, also where a second list stands under the first", async () => {
  const wood = (skiff: string, barge: string, sails: string): string => {
    const s = new XSheet("Boats");
    const rows = [["Boat", "Wood", "Berth"], ["Skiff", skiff, "North"], ["Gig", "Ash", "South"], ["Barge", barge, "East"], [], ["Loft", "Holds", "Key"], ["Upper", "Oars", "Wren"], ["Lower", sails, "Teal"]];
    rows.forEach((r, i) => r.length > 0 && s.line(i + 1, 1, r.map((v) => ({ v }))));
    return bookFile("Boats.xlsx", [s]);
  };
  expect(await changed(wood("Larch", "Oak", "Sails"), wood("Pine", "Elm", "Ropes"))).toEqual([
    'sheet "Boats": B2 ("Skiff", Wood): "Larch" is now "Pine"',
    'sheet "Boats": B4 ("Barge", Wood): "Oak" is now "Elm"',
    'sheet "Boats": B8 ("Lower", Holds): "Sails" is now "Ropes"',
  ]);
});

it("names the cells of a column that stands with other figures, and the column only where it is not there", async () => {
  const rents = (due: ((row: number) => string | number) | null): string => {
    const s = new XSheet("Rents");
    s.line(1, 1, ["Plot", "Rent", "Months", ...(due === null ? [] : ["Due"])].map((v) => ({ v })));
    [["North", 240, 6], ["South", 310, 12], ["East", 275, 9]].forEach(([plot = "", rent = 0, months = 0], i) => {
      const is = due?.(i + 2);
      s.line(i + 2, 1, [{ v: plot }, { v: rent }, { v: months }, ...(is === undefined ? [] : [typeof is === "string" ? { f: is, v: Number(rent) * Number(months) } : { v: is }])]);
    });
    return bookFile("Rents.xlsx", [s]);
  };
  const [was, now] = [rents(null), rents((r) => `B${r}*C${r}`)];
  expect(await changed(was, now)).toEqual(['sheet "Rents": the column D ("Due") is new']);
  expect(await lost(was, now, rents((r) => 100 * r))).toEqual([
    `sheet "Rents": ${GONE}: D2 ("North", Due): 1440 (=B2*C2) is 200 now; D3 ("South", Due): 3720 (=B3*C3) is 300 now; D4 ("East", Due): 2475 (=B4*C4) is 400 now`,
  ]);
  expect(await lost(was, now, was)).toEqual([`sheet "Rents": ${GONE}: their column D ("Due") is not there`]);
});

it("names a paragraph taken out of a letter that has come back", async () => {
  const letter = (...lines: string[]): string => wordFile("Letter.docx", lines.map((t) => para(t)).join(""));
  const [open, fee, call] = ["The boats go up on 3 October, before the first storms come.", "The fee for the winter is 240 euros, payable by the end of September.", "Call the harbour office."];
  const [was, now] = [letter(open, fee, call), letter(open, fee.replace("240", "260"))];
  expect(await changed(was, now)).toEqual(['the text: in "The fee for the winter is 240 euros, pa…" "is 240 euros" is now "is 260 euros"', `the text: "${call}" is gone`]);
  expect(await lost(was, now, letter(open.replace("3 October", "5 October"), fee, call))).toEqual([`the text: ${GONE}: "is 260 euros" is "is 240 euros" again; "${call}", which they took out, stands there again`]);
  expect(await lost(was, now, letter(open.replace("3 October", "5 October"), fee.replace("240", "260")))).toEqual([]);
});

it("names a slide that was put in, and slides put back in their old order", async () => {
  const slide = (title: string, words: string) => ({ layout: "Title and Content" as const, pieces: [titleOf(title), contentOf([words])] });
  const [sheds, costs, dates] = [slide("Sheds", "Three sheds and one crane"), slide("What it costs", "240 euros for a winter"), slide("Dates", "Out of the water by 3 October")];
  const deck = (...slides: Parameters<typeof smallDeck>[1]): string => saved("Yard.pptx", smallDeck("Yard", slides));
  const who = { layout: "Title Only" as const, pieces: [titleOf("Who to call"), boxOf("Names", 2, "Aske Wrenby, at the office")] };
  const [was, now] = [deck(sheds, costs, dates), deck(dates, sheds, costs, who)];
  expect(await changed(was, now)).toEqual(['slide 4 "Who to call" is new', "the file: a slide was moved"]);
  expect(await lost(was, now, deck(sheds, costs, dates))).toEqual([`slide 4 "Who to call": ${GONE}: all of it is not there`, `the file: ${GONE}: the slides stand in the old order again, and not in theirs`]);
});

it("names words set in bold and cells filled by hand, that a file made anew has plain", async () => {
  const letter = (fee: string, open: string): string => wordFile("Letter.docx", `<w:p><w:r><w:t xml:space="preserve">The fee is </w:t></w:r>${fee}</w:p>${para(open)}`);
  const [plain, bold] = ["", "<w:rPr><w:b/></w:rPr>"].map((look) => `<w:r>${look}<w:t>240 euros</w:t></w:r>`);
  const [was, now] = [letter(plain ?? "", "The shed opens at eight."), letter(bold ?? "", "The shed opens at eight.")];
  expect(await changed(was, now)).toEqual(['the text: in "The fee is 240 euros" "240 euros" is bold now']);
  expect(await lost(was, now, letter(plain ?? "", "The shed opens at nine."))).toEqual([`the text: ${GONE}: in "The fee is 240 euros" "240 euros" is not bold any more`]);
  expect(await lost(was, now, letter(bold ?? "", "The shed opens at nine."))).toEqual([]);
});

it("names a comment that was put in and is lost, but not one that stands elsewhere, whose words the text says now, or that was there before", async () => {
  const [open, fee, ask] = ["The boats go up on 3 October.", "The fee is 240 euros.", "Ask the crane driver whether he is free that week."];
  const letter = (on: string | null, ...more: string[]): string => {
    const mark = (t: string): string => (t === on ? `<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>${t}</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>` : para(t));
    const file = wordFile("Letter.docx", [open, fee, ...more].map(mark).join(""));
    if (on !== null) withComments(file, `<w:comment w:id="0" w:author="Aske Wrenby" w:initials="AW">${para(ask)}</w:comment>`);
    return file;
  };
  const [was, now] = [letter(null), letter(open)];
  expect(await lost(was, now, letter(null, "Call the harbour office."))).toEqual([`the text: ${GONE}: the comment "Ask the crane driver whether he is free that we…" in "${open}" is not there`]);
  for (const last of [letter(fee), letter(null, ask)]) expect(await lost(was, now, last)).toEqual([]);
  expect(await lost(now, now, was)).toEqual([]);
});

it("names pictures and charts put on slides, and a note on a PDF's page, that are lost, each place by itself", async () => {
  const crane: GPiece = { kind: "picture", name: "Crane", alt: "The crane", box: box(1, 3, 4, 2), media: 0 };
  const boats: GPiece = { kind: "chart", name: "Boats", alt: "Boats by month", box: box(1, 3, 6, 3), chart: 0 };
  const deck = (...more: readonly (readonly GPiece[])[]): string =>
    saved("Yard.pptx", smallDeck(
      "Yard",
      ["Sheds", "Costs", "Dates"].map((title, k) => ({ layout: "Title Only" as const, pieces: [titleOf(title), boxOf("Says", 1.6, `What there is to say of ${title.toLowerCase()}`), ...(more[k] ?? [])] })),
      [{ w: 80, h: 40, bands: ["FFFFFF", "C55A11"], disc: "14304A" }],
      [{ title: "", categories: ["May", "June"], series: [{ name: "Boats", values: [12, 47] }] }],
    ));
  const now = deck([crane], [boats]);
  expect(await lost(deck(), now, deck())).toEqual([`slide 1 "Sheds": ${GONE}: the picture "The crane" is not there`, `slide 2 "Costs": ${GONE}: the chart "Boats by month" is not there`]);
  expect(await lost(deck(), now, deck([], [boats], [crane]))).toEqual([]);
  const paper = (...notes: string[]): string =>
    saved("Tides.pdf", notedPdf([{ lines: ["Tides at the quay"], notes: notes.map((text) => sticky({ y: 604, by: "Aske Wrenby", text })) }]));
  expect(await lost(paper(), paper("Is this summer time?"), paper())).toEqual([`page 1: ${GONE}: the note "Is this summer time?" is not there`]);
  expect(await lost(paper(), paper("Is this summer time?"), paper("Is this summer time? Yes, it is."))).toEqual([]);
});

/** A copy of the file with `was` written as `now` in one of its parts. */
const edited = (file: string, part: string, was: string, now: string): string => saved(file.slice(file.lastIndexOf("/") + 1), withPart(readFileSync(file), part, was, now));

it("names what is set otherwise in a workbook: a sheet or a row hidden, a sheet called otherwise, a note worded anew", async () => {
  const book = (note = "Ask Mara for the ash"): string => {
    const [s, t] = [new XSheet("Kilns"), new XSheet("Glazes")];
    for (const [i, row] of [["Kiln", "Loads"], ["North", 12], ["East", 17]].entries()) s.line(i + 1, 1, row.map((v) => ({ v })));
    s.line(4, 1, [{ v: "Both" }, { f: "SUM(B2:B3)", v: 29 }]);
    s.notes.push({ ref: "B2", author: "Till", text: note });
    t.line(1, 1, [{ v: "Celadon" }]);
    return bookFile("Kilns.xlsx", [s, t]);
  };
  const was = book();
  const [workbook, first] = ["xl/workbook.xml", "xl/worksheets/sheet1.xml"];
  expect(await changed(was, edited(was, workbook, 'name="Glazes"', 'name="Glazes" state="hidden"'))).toEqual(['sheet "Glazes" is hidden now']);
  expect(await changed(was, edited(was, workbook, 'name="Glazes"', 'name="Glazes 2027"'))).toEqual(['sheet "Glazes" is called "Glazes 2027" now']);
  expect(await changed(edited(was, first, '<row r="3"', '<row r="3" hidden="1"'), was)).toEqual(['sheet "Kilns": row 3 is shown now']);
  expect(await changed(was, book("The ash is here"))).toEqual(['the note "Ask Mara for the ash" at B2 on sheet "Kilns" is now "The ash is here"']);
});

it("names what is set otherwise in a deck, a letter and a PDF: a slide hidden, another picture, a link that leads elsewhere, a note worded anew or answered", async () => {
  const mark: GPiece = { kind: "picture", name: "Mark", alt: "The mark", box: box(1, 3, 4, 2), media: 0 };
  const deck = (disc: string): string => saved("Yard.pptx", smallDeck("Yard", [{ layout: "Title Only", pieces: [titleOf("Sheds"), mark] }, { layout: "Title Only", pieces: [titleOf("Dates")] }], [{ w: 80, h: 40, bands: ["FFFFFF", "C55A11"], disc }]));
  const was = deck("14304A");
  expect(await changed(was, deck("70AD47"))).toEqual(['the picture "The mark" on slide 1 "Sheds" is another picture now']);
  expect(await changed(was, edited(was, "ppt/slides/slide2.xml", "<p:sld ", '<p:sld show="0" '))).toEqual(['slide 2 "Dates" is hidden now']);
  const letter = (to: string): string => wordFile("Letter.docx", `<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> HYPERLINK "${to}" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>The tide table</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`);
  expect(await changed(letter("https://example.org/2026"), letter("https://example.org/2027"))).toEqual(['the link "The tide table" in "The tide table" on the text leads to https://example.org/2027 now']);
  const paper = (...notes: string[]): string => saved("Tides.pdf", notedPdf([{ lines: ["Tides at the quay"], notes }]));
  const asked = sticky({ y: 604, by: "Aske Wrenby", text: "Is this summer time?" });
  expect(await changed(paper(asked), paper(sticky({ y: 604, by: "Aske Wrenby", text: "Add an hour." })))).toEqual(['the note "Is this summer time?" on page 1 is now "Add an hour."']);
  expect(await changed(paper(asked), paper(asked, sticky({ y: 604, by: "Till", text: "Yes, it is.", more: "/IRT {a0}" })))).toEqual(['the note "Is this summer time?" on page 1 is answered: "Yes, it is."']);
});

it("knows a workbook's picture by its bytes, whatever the drawing's writer calls its namespaces", async () => {
  const book = (bytes: string): string => pictureBook("Swatches.xlsx", "Swatches", [{ name: "swatch.png", bytes: Buffer.from(bytes) }]);
  const was = book("red ochre");
  const drawing = "xl/drawings/drawing1.xml";
  const anew = edited(edited(was, drawing, "xmlns:r=", `xmlns:rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:r=`), drawing, "r:embed=", "rel:embed=");
  expect(await changed(was, anew)).toEqual([]);
  expect(await changed(anew, book("yellow ochre"))).toEqual(['the picture "A swatch" at B3 on sheet "Swatches" is another picture now']);
});

it("names what a person had set otherwise and the last version has as it was before, and nothing that stands or went on from it", async () => {
  const book = (note = "Ask Mara for the ash", loads = 12): string => {
    const [s, t] = [new XSheet("Kilns"), new XSheet("Glazes")];
    for (const [i, row] of [["Kiln", "Loads"], ["North", loads], ["East", 17], ["West", 21]].entries()) s.line(i + 1, 1, row.map((v) => ({ v })));
    s.notes.push({ ref: "B2", author: "Till", text: note });
    t.line(1, 1, [{ v: "Celadon" }]);
    return bookFile("Kilns.xlsx", [s, t]);
  };
  const [workbook, first] = ["xl/workbook.xml", "xl/worksheets/sheet1.xml"];
  const hidden = (file: string): string => edited(edited(edited(file, workbook, 'name="Glazes"', 'name="Glazes" state="hidden"'), first, '<row r="3"', '<row r="3" hidden="1"'), first, '<row r="4"', '<row r="4" hidden="1"');
  const [was, now] = [book(), hidden(book("The ash is here"))];
  expect(await lost(was, now, book("Ask Mara for the ash", 14))).toEqual([
    `sheet "Kilns": ${GONE}: rows 3, 4 are shown again; the note "The ash is here" at B2 is "Ask Mara for the ash" again`,
    `sheet "Glazes": ${GONE}: it is shown again`,
  ]);
  expect(await lost(was, now, hidden(book("The ash is here", 14)))).toEqual([]);
  expect(await lost(was, now, hidden(book("The ash is here, in the shed", 14)))).toEqual([]);
  const paper = (...notes: string[]): string => saved("Tides.pdf", notedPdf([{ lines: ["Tides at the quay"], notes: notes.map((text) => sticky({ y: 604, by: "Aske Wrenby", text })) }]));
  const asked = paper("Is this summer time?");
  expect(await lost(asked, paper(), asked)).toEqual([`page 1: ${GONE}: the note "Is this summer time?", which they took out, stands there again`]);
  expect(await lost(asked, paper(), paper("Is this winter time?"))).toEqual([]);
  const called = edited(was, workbook, 'name="Glazes"', 'name="Glazes 2027"');
  expect(await lost(was, called, was)).toEqual([`sheet "Glazes 2027": ${GONE}: it is called "Glazes" again`]);
  const mark: GPiece = { kind: "picture", name: "Mark", alt: "The mark", box: box(1, 3, 4, 2), media: 0 };
  const deck = (disc: string): string => saved("Yard.pptx", smallDeck("Yard", [{ layout: "Title Only", pieces: [titleOf("Sheds"), mark] }, { layout: "Title Only", pieces: [titleOf("Dates")] }], [{ w: 80, h: 40, bands: ["FFFFFF", "C55A11"], disc }]));
  const shown = deck("70AD47");
  expect(await lost(deck("14304A"), edited(shown, "ppt/slides/slide2.xml", "<p:sld ", '<p:sld show="0" '), deck("14304A"))).toEqual([
    `slide 2 "Dates": ${GONE}: it is shown again`,
    `slide 1 "Sheds": ${GONE}: the picture "The mark" is the old picture again`,
  ]);
});
