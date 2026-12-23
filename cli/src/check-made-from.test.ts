// ao check on a document that a request's work made from others of the folder, with no command naming them: it is held
// against the one it was made from, or against each it was joined from. What any one of these lost in it is said under
// that one's name, and a fault that stood in one of them is not said.
import { spawnSync } from "node:child_process";
import { copyFileSync, mkdirSync, mkdtempSync, realpathSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { isOfOld, madeFrom, Reader } from "./check/made-from.ts";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { boxOf, contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { para } from "./testing/toc.ts";
import { editStyles, withComments, wordFile } from "./testing/word.ts";

let root = "";
const MAYBE_OTHERS = "Some of this may be somebody else's change: leave that as it is.";
const envOf = (): NodeJS.ProcessEnv => ({ PATH: "", HOME: join(root, "home"), TMPDIR: join(root, "t"), AO_DATA: join(root, "data"), CLAUDE_CODE_SESSION_ID: "orchard" });
const at = (name: string): string => join(root, "work", name);
/** A request comes, and the documents that stand in the folder are copied. */
const request = (): void => {
  const input = JSON.stringify({ session_id: "orchard", cwd: join(root, "work"), hook_event_name: "UserPromptSubmit", prompt: "Join them." });
  spawnSync("sh", [join(import.meta.dirname, "../../plugin/hooks/start.sh")], { input, env: { ...envOf(), PATH: process.env["PATH"] ?? "" }, cwd: join(root, "work") });
};
const checked = async (name: string): Promise<string[]> => (await runAo(["check", at(name)], envOf())).text.split("\n");

beforeEach(() => {
  root = realpathSync(mkdtempSync(join(tmpdir(), "ao-made-from-")));
  for (const d of ["home", "t", "work"]) mkdirSync(join(root, d));
});
afterEach(() => {
  rmSync(root, { recursive: true, force: true });
  removeCopies();
});

it("holds a new workbook and a new deck against the one each was made from", async () => {
  const plots = (last: string): XSheet => {
    const s = new XSheet("Plots");
    ["Mill", "Porch", "Ditch", "Bridge", "Quay", last].forEach((plot, i) => s.line(i + 1, 1, [{ v: plot }, { v: 90 + 7 * i }]));
    return s;
  };
  const deck = (title: string, ...notes: string[]): Uint8Array =>
    smallDeck("Plots", [{ layout: "Title Only", ...(notes.length === 0 ? {} : { notes }), pieces: [titleOf(title), boxOf("Rules", 2, "The gate is locked at dusk, and the key hangs in the porch of the mill.")] }]);
  copyFileSync(bookFile("Plots.xlsx", [plots("Slip")]), at("Plots.xlsx"));
  writeFileSync(at("Plots.pptx"), deck("Plots to let", "Say who holds the key."));
  request();
  copyFileSync(bookFile("Plots.xlsx", [plots("Weir")]), at("Plots for June.xlsx"));
  writeFileSync(at("Plots for June.pptx"), deck("Plots to let in June"));
  expect(await checked("Plots for June.xlsx")).toEqual(["Plots for June.xlsx against Plots.xlsx: nothing to mend found."]);
  expect((await checked("Plots for June.pptx")).slice(0, 2)).toEqual(["Plots for June.pptx against Plots.pptx, the worst first:", expect.stringContaining('the speaker notes "Say who holds the key." are gone')]);
});

it("leaves the places of a new deck empty that a deck given with it leaves so too", async () => {
  const deck = (title: string): Uint8Array => smallDeck("Plots", [{ layout: "Title and Content", pieces: [titleOf(title), contentOf([""])] }]);
  writeFileSync(at("Plots.pptx"), deck("Plot and season"));
  request();
  writeFileSync(at("Boats.pptx"), deck("Boats to let"));
  expect(await checked("Boats.pptx")).toEqual(["Boats.pptx: nothing to mend found."]);
});

/** A PDF of a page a text, an empty one for "", with a bookmark to each page that `titles` names. */
function pdf(texts: readonly string[], titles: readonly string[]): Uint8Array {
  const page = (i: number): number => 5 + 2 * i;
  const mark = (i: number): number => 5 + 2 * texts.length + i;
  return pdfBytes([
    `<< /Type /Catalog /Pages 2 0 R${titles.length > 0 ? " /Outlines 4 0 R" : ""} >>`,
    `<< /Type /Pages /Count ${texts.length} /Kids [${texts.map((_, i) => `${page(i)} 0 R`).join(" ")}] /MediaBox [0 0 612 792] /Resources << /Font << /F1 3 0 R >> >> >>`,
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica >>",
    titles.length === 0 ? "null" : `<< /Type /Outlines /First ${mark(0)} 0 R /Last ${mark(titles.length - 1)} 0 R /Count ${titles.length} >>`,
    ...texts.flatMap((t, i) => [`<< /Type /Page /Parent 2 0 R /Contents ${page(i) + 1} 0 R >>`, stream("", t === "" ? "" : `BT /F1 11 Tf 72 700 Td (${t}) Tj ET`)]),
    ...titles.map((t, i) => `<< /Title (${t}) /Parent 4 0 R /De#73t [${page(i)} 0 R /Fit]${i > 0 ? ` /Pr#65v ${mark(i - 1)} 0 R` : ""}${i < titles.length - 1 ? ` /Next ${mark(i + 1)} 0 R` : ""} >>`),
  ]);
}

const REPORT = ["The ditches of the north plot were cleared in March and drain well since the rains.", "Two gates want new posts before the autumn, and the porch of the mill wants a lamp."];
const LETTER = ["Dear grower, the rent for the season falls due on the first of June and may be paid in two parts.", ""];

it("knows a PDF of a letter as it was from one of the letter as it is", async () => {
  const [ditches = "", gates = ""] = REPORT;
  const newer = gates.replace("Two gates want", "Three gates want");
  copyFileSync(wordFile("Report.docx", para(ditches) + para(gates)), at("Was.docx"));
  copyFileSync(wordFile("Report.docx", para(ditches) + para(newer)), at("Report.docx"));
  writeFileSync(at("Old.pdf"), pdf([ditches, gates], []));
  writeFileSync(at("New.pdf"), pdf([ditches, newer], []));
  const reader = new Reader(envOf());
  expect(await Promise.all(["Old.pdf", "New.pdf"].map((name) => isOfOld(at(name), at("Was.docx"), at("Report.docx"), reader)))).toEqual([true, false]);
  await reader.close();
});

it("names the bookmarks a PDF lost in a pack of several, under its name, but those of a page left out, and no fault that stood in another", async () => {
  writeFileSync(at("Letter.pdf"), pdf(LETTER, []));
  writeFileSync(at("Report.pdf"), pdf(REPORT, ["Ditches", "Gates"]));
  request();
  writeFileSync(at("Pack.pdf"), pdf([...LETTER, ...REPORT], []));
  expect(await checked("Pack.pdf")).toEqual([
    "Pack.pdf against Report.pdf and Letter.pdf, the worst first:",
    '- Report.pdf: 2 bookmarks ("Ditches", "Gates") are gone.',
    MAYBE_OTHERS,
  ]);
  writeFileSync(at("Pack.pdf"), pdf([...LETTER, ...REPORT], ["Ditches", "Gates"]));
  expect(await checked("Pack.pdf")).toEqual(["Pack.pdf against Report.pdf and Letter.pdf: nothing to mend found."]);
  writeFileSync(at("First pages.pdf"), pdf(REPORT.slice(0, 1), ["Ditches"]));
  expect((await checked("First pages.pdf")).at(-1)).toMatch(/nothing to mend found\.$/u);
});

it("holds a new pack against the last one, not against the papers in it", async () => {
  writeFileSync(at("Letter.pdf"), pdf(LETTER, []));
  writeFileSync(at("Report.pdf"), pdf(REPORT, ["Ditches", "Gates"]));
  writeFileSync(at("Pack.pdf"), pdf([...LETTER, ...REPORT], []));
  request();
  writeFileSync(at("Pack for June.pdf"), pdf([...LETTER, ...REPORT, "The next letter follows in June."], []));
  expect(await checked("Pack for June.pdf")).toEqual(["Pack for June.pdf against Pack.pdf: nothing to mend found."]);
});

it("holds a document that another was put into against both", async () => {
  writeFileSync(at("Letter.pdf"), pdf(LETTER, []));
  writeFileSync(at("Report.pdf"), pdf(REPORT, ["Ditches", "Gates"]));
  request();
  writeFileSync(at("Letter.pdf"), pdf([...LETTER, ...REPORT], []));
  expect(await checked("Letter.pdf")).toEqual([
    "Letter.pdf against the file as it was when this request came and Report.pdf, the worst first:",
    '- Report.pdf: 2 bookmarks ("Ditches", "Gates") are gone.',
    MAYBE_OTHERS,
  ]);
});

const RULES = ["The orchard is let by the season to one grower, who keeps the ditches clear and the hedges cut.", "The gate is locked at dusk, and the key hangs in the porch of the mill."].map((t) => para(t)).join("");
const BOATS = ["A boat lies in the rack that bears its number, bottom up, with its oars beneath it.", "Whoever takes one out writes the hour on the slate by the door and wipes it on coming home."].map((t) => para(t)).join("");
const remarked = (body: string, head: string): string => {
  const made = wordFile("Boats.docx", `${body}<w:p><w:r><w:t>Racks are numbered from the river.</w:t></w:r><w:r><w:commentReference w:id="3"/></w:r></w:p>`, para(head));
  withComments(made, `<w:comment w:id="3" w:author="Proofreader" w:date="2026-03-02T09:00:00Z" w:initials="R">${para("Or from the road?")}</w:comment>`);
  return made;
};

it("names a comment one of two Word files lost where they were joined, and neither its header, which the other's took the place of, nor an earlier draft of one", async () => {
  copyFileSync(wordFile("Orchard.docx", RULES, para("Orchard rules")), at("Orchard.docx"));
  copyFileSync(wordFile("Orchard.docx", RULES.replace("at dusk", "at nine"), para("Draft")), at("Orchard, draft.docx"));
  copyFileSync(remarked(BOATS, "Boat rules"), at("Boats.docx"));
  request();
  copyFileSync(wordFile("Rules.docx", `${RULES}${BOATS}${para("Racks are numbered from the river.")}`, para("Orchard rules")), at("Rules.docx"));
  const lines = await checked("Rules.docx");
  expect(lines[0]).toMatch(/^Rules\.docx against (?:Orchard\.docx and Boats\.docx|Boats\.docx and Orchard\.docx), the worst first:$/u);
  expect(lines.slice(1)).toEqual(['- Boats.docx: the comment "Or from the road?" in "Racks are numbered from the river." is gone.', MAYBE_OTHERS]);
});

it("says nothing of a workbook whose sheets were gathered from two, each under a new name", async () => {
  const sheet = (name: string, rows: readonly (readonly [string, number])[]): XSheet => {
    const s = new XSheet(name);
    s.line(1, 1, [{ v: "Plot" }, { v: "Rent" }]);
    rows.forEach(([plot, rent], i) => s.line(i + 2, 1, [{ v: plot }, { v: rent }]));
    return s;
  };
  const north = [["Mill", 240], ["Porch", 310], ["Ditch", 95], ["Bridge", 180]] as const;
  const south = [["Quay", 410], ["Slip", 330], ["Ferry", 275], ["Weir", 160]] as const;
  copyFileSync(bookFile("North.xlsx", [sheet("Sheet1", north)]), at("North.xlsx"));
  copyFileSync(bookFile("South.xlsx", [sheet("Sheet1", south)]), at("South.xlsx"));
  request();
  copyFileSync(bookFile("Rents.xlsx", [sheet("North", north), sheet("South", south)]), at("Rents.xlsx"));
  const lines = await checked("Rents.xlsx");
  expect(lines).toEqual([expect.stringMatching(/^Rents\.xlsx against (?:North\.xlsx and South\.xlsx|South\.xlsx and North\.xlsx): nothing to mend found\.$/u)]);
});

it("holds a new workbook that only takes figures from another against none, and one that keeps a sheet of it against it", async () => {
  const rents = [["Mill", 240], ["Porch", 310], ["Ditch", 95], ["Bridge", 180], ["Quay", 410], ["Slip", 330]] as const;
  const sheet = (name: string, top: number, head: readonly string[]): XSheet => {
    const s = new XSheet(name);
    s.line(top, 1, head.map((v) => ({ v })));
    rents.forEach(([plot, rent], i) => s.line(top + 1 + i, 1, [{ v: plot }, { v: rent }, ...head.slice(2).map(() => ({ v: rent * 12 }))]));
    return s;
  };
  const rules = new XSheet("Rules");
  rules.line(1, 1, [{ v: "Rent is due on the first of June" }]);
  copyFileSync(bookFile("Rents.xlsx", [sheet("Plots", 1, ["Plot", "Rent"]), rules]), at("Rents.xlsx"));
  request();
  copyFileSync(bookFile("Glance.xlsx", [sheet("At a glance", 5, ["Where", "A month", "A year"])]), at("Glance.xlsx"));
  copyFileSync(bookFile("Kept.xlsx", [sheet("Plots", 3, ["Plot", "Rent"])]), at("Kept.xlsx"));
  expect((await checked("Glance.xlsx"))[0]).toBe("Glance.xlsx: nothing to mend found.");
  expect((await checked("Kept.xlsx"))[1]).toMatch(/"Rules" is gone/u);
  const named = (await runAo(["check", at("Glance.xlsx"), "--against", at("Rents.xlsx")], envOf())).text;
  expect(named).not.toMatch(/gone/u);
});

it("leaves words in their cell's own colour where a workbook that was given has some in the same cell", async () => {
  const sheet = (name: string, rows: readonly string[], note: readonly [row: number, col: number, words: string]): XSheet => {
    const s = new XSheet(name);
    s.put(note[0], note[1], { v: note[2], s: "white" });
    rows.forEach((r, i) => s.line(3 + i, 1, [{ v: r }, { v: 40 + rows.length * i }]));
    return s;
  };
  copyFileSync(bookFile("Spring.xlsx", [sheet("Hives", ["Lime", "Heath", "Clover"], [1, 1, "The table has two columns, the hive and its yield"])]), at("Spring.xlsx"));
  request();
  copyFileSync(bookFile("Autumn.xlsx", [sheet("Jars", ["Sold", "Kept", "Given", "Broken"], [1, 1, "Two columns: what became of the jars, and how many"])]), at("Autumn.xlsx"));
  copyFileSync(bookFile("Winter.xlsx", [sheet("Frames", ["Mended", "Burnt"], [2, 2, "Counted in the shed"])]), at("Winter.xlsx"));
  expect(await checked("Autumn.xlsx")).toEqual(["Autumn.xlsx: nothing to mend found."]);
  expect((await checked("Winter.xlsx"))[1]).toContain('"Counted in the shed" is there and nobody sees it');
});

it("says nothing of a total that is no sum of its rows where a file that was given has these figures", async () => {
  const rents = (porch: number, total: number): string => {
    const s = new XSheet("Rents");
    s.line(1, 1, [{ v: "Plot" }, { v: "Rent" }]);
    Object.entries({ Mill: 240, Porch: porch, Quay: 410, Total: total }).forEach(([plot, rent], i) => s.line(2 + i, 1, [{ v: plot }, { v: rent }]));
    return bookFile("Rents.xlsx", [s]);
  };
  copyFileSync(rents(310, 960), at("Rents.xlsx"));
  copyFileSync(wordFile("Letter.docx", para("Porch pays £1,325 from June, and all three together £2,980.")), at("Letter.docx"));
  request();
  copyFileSync(rents(1325, 2980), at("Rents.xlsx"));
  expect(await checked("Rents.xlsx")).toEqual(["Rents.xlsx against the file as it was when this request came: nothing to mend found."]);
  copyFileSync(rents(1325, 2985), at("Rents.xlsx"));
  expect((await checked("Rents.xlsx"))[1]).toContain('"2985"');
});

it("reads no more of the folder's documents once the time a turn's end has for it is over", async () => {
  const [rules, made] = [at("Orchard.docx"), at("Orchard to send.docx")];
  copyFileSync(wordFile("Orchard.docx", RULES, para("Orchard rules")), rules);
  copyFileSync(wordFile("Orchard.docx", RULES + BOATS, para("Orchard rules")), made);
  expect(await madeFrom(made, [rules], new Reader(envOf()))).toEqual([rules]);
  expect(await madeFrom(made, [rules], new Reader(envOf(), 0))).toEqual([]);
});

const YEAR = {
  Hedges: "The hedges along the lane are cut in the second week of February, before the first birds build in them.",
  Ditches: "Each grower clears the ditch beside the plot by the end of March and lays the mud on the higher bank.",
  Gates: "Both gates want new posts of oak this autumn, and the lower one hangs so low that it drags in the wet.",
  Bees: "The hives stand behind the porch from April to August, and nobody walks in front of them at noon.",
  Picking: "Pickers begin at six on dry days, carry one ladder between two, and leave the top of each tree for the birds.",
  Store: "Apples lie on slatted shelves in the mill, no two touching, and are turned over on the first of the month.",
};
const parts = Object.entries(YEAR);

it("holds a new deck, PDF and Word file that is a small part of a longer one against that one, and says nothing of what was left out", async () => {
  const deck = (kept: typeof parts, notes: string): Uint8Array =>
    smallDeck("Orchard", [
      { layout: "Title and Content", pieces: [titleOf("What this covers"), contentOf(Object.keys(YEAR))] },
      ...kept.map(([title, said]) => ({ layout: "Title Only" as const, pieces: [titleOf(title), boxOf("Text", 2, said)], ...(notes === "" ? {} : { notes: [`${notes} ${title}.`] }) })),
    ]);
  const pages = (kept: typeof parts): string[] => kept.map(([, said]) => `${said} ${said.replace("the", "every")}`);
  const text = (kept: typeof parts): string => pages(kept).map((said, i) => para(`${i + 1}. ${kept[i]?.[0]}`, "Heading1") + para(`${said}${i === 0 ? " The birds are the subject of section 5." : ""}`)).join("");
  writeFileSync(at("Year.pptx"), deck(parts, "Ask who sees to"));
  writeFileSync(at("Year.pdf"), pdf(pages(parts), Object.keys(YEAR)));
  const rules = (name: string, kept: typeof parts): void => {
    const made = wordFile(name, text(kept), para("Orchard"));
    editStyles(made, (xml) => xml.replace("<w:defaultTabStop", "<w:trackRevisions/><w:defaultTabStop"), "/word/settings.xml");
    copyFileSync(made, at(name));
  };
  rules("Year.docx", parts);
  request();
  writeFileSync(at("Spring.pptx"), deck(parts.slice(0, 2), ""));
  writeFileSync(at("Spring.pdf"), pdf(pages(parts.slice(0, 2)), []));
  rules("Spring.docx", parts.slice(0, 2));
  expect(await checked("Spring.pptx")).toEqual([
    "Spring.pptx against Year.pptx, the worst first:",
    '- slide 2 "Hedges": the speaker notes "Ask who sees to Hedges." are gone. 1 more like it: slide 3.',
    '- slide 1 ("Gates"): the agenda names a slide there that is gone. Take the line out, or name the slide that says it now. 3 more like it: slide 1.',
    MAYBE_OTHERS,
  ]);
  expect(await checked("Spring.pdf")).toEqual(["Spring.pdf against Year.pdf, the worst first:", '- the file: 2 bookmarks ("Hedges", "Ditches") are gone.', MAYBE_OTHERS]);
  expect(await checked("Spring.docx")).toEqual([
    "Spring.docx against Year.docx, the worst first:",
    '- the text ("…birds are the subject of section 5."): "section 5" names "Picking", which this work took out. Name what holds now, or take the words out.',
    MAYBE_OTHERS,
  ]);
});

it("holds a new deck in another language, with the old one's names, against the one whose slides it has", async () => {
  const deck = (say: (text: string) => string, notes: boolean): Uint8Array =>
    smallDeck("Orchard", parts.map(([title, said], i) => ({ layout: "Title Only", ...(notes ? { notes: [say(`Ask who sees to ${title}.`)] } : {}), pieces: [titleOf(say(title)), boxOf("Text", 2 + i / 10, say(said)), boxOf("Month", 4 + i / 10, say(`Month ${i + 3}`))] })));
  writeFileSync(at("Year.pptx"), deck((t) => t, true));
  writeFileSync(at("Letter.pptx"), smallDeck("Letter", [{ layout: "Title Only", pieces: [titleOf("Dear grower"), boxOf("Text", 2, "The rent falls due in June.")] }]));
  request();
  writeFileSync(at("Year, translated.pptx"), deck((t) => t.replace(/(?<!\p{L})\p{Ll}+/gu, (w) => [...w].toReversed().join("")), false));
  expect((await checked("Year, translated.pptx")).slice(0, 2)).toEqual(["Year, translated.pptx against Year.pptx, the worst first:", expect.stringContaining("6 slides' speaker notes")]);
});

it("holds a marked-up copy against the file it leaves with no change made, and not against the other side's draft that its changes come to", async () => {
  const LET = ["The orchard is let by the season to one grower.", "The gate is locked at dusk and the key hangs in the porch.", "The grower pays on the first day of each month."];
  const DRAFT = ["The orchard is let by the year to one grower.", "The gate is locked at dusk and the key hangs in the porch.", "The grower pays on the last day of each month, and one month before."];
  const by = 'w:author="Ines Falk" w:date="2031-03-02T09:00:00Z"';
  const run = (t: string, tag = "t"): string => `<w:r><w:${tag} xml:space="preserve">${t}</w:${tag}></w:r>`;
  const marked = [
    `<w:p>${run("The orchard is let by the ")}<w:del w:id="1" ${by}>${run("season", "delText")}</w:del><w:ins w:id="2" ${by}>${run("year")}</w:ins>${run(" to one grower.")}</w:p>`,
    para(LET[1] ?? ""),
    `<w:p>${run("The grower pays on the ")}<w:del w:id="3" ${by}>${run("first", "delText")}</w:del><w:ins w:id="4" ${by}>${run("last")}</w:ins>${run(" day of each month")}<w:ins w:id="5" ${by}>${run(", and one month before")}</w:ins>${run(".")}</w:p>`,
  ];
  copyFileSync(wordFile("Lease.docx", LET.map((l) => para(l)).join("")), at("Lease.docx"));
  copyFileSync(wordFile("Draft.docx", DRAFT.map((l) => para(l)).join("")), at("Draft.docx"));
  request();
  copyFileSync(wordFile("Markup.docx", marked.join("")), at("Markup of the draft.docx"));
  expect((await checked("Markup of the draft.docx"))[0]).toMatch(/^Markup of the draft\.docx against Lease\.docx[:,]/u);
});
