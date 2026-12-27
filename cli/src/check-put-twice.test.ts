// ao check on what a change put into a file twice, as a script leaves it that ran once more on its own output: rows of a
// list and a whole sheet, lines of a text, a table's row and a comment, and a slide. What may be meant is not named.
import { afterEach, expect, it } from "vitest";
import type { GSlide } from "@agentic-office/bench/generator/pptx";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { begin, fld, para, run } from "./testing/toc.ts";
import { withComments, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => /twice|two places|once more|in every cell|in all it holds/u.test(l));
}

type Row = readonly [ticket: string, day: number, what: string, cost: number];
const TICKETS: readonly Row[] = [["T-401", 46101, "Rope", 14.5], ["T-402", 46103, "Paint", 32], ["T-403", 46103, "Rope", 14.5], ["T-404", 46110, "Cleats", 21.75], ["T-405", 46112, "Paint", 32]];
const NEW: readonly Row[] = [["T-406", 46115, "Fenders", 48], ["T-407", 46117, "Rope", 14.5]];

function ledger(rows: readonly Row[], more: readonly XSheet[] = []): string {
  const s = new XSheet("Tickets");
  s.line(1, 1, ["Ticket", "Day", "What", "Cost", "With tax"].map((v) => ({ v })));
  rows.forEach(([ticket, day, what, cost], k) => s.line(k + 2, 1, [ticket === "" ? null : { v: ticket }, { v: day, s: { numFmt: "dd/mm/yyyy" } }, { v: what }, { v: cost }, { f: `D${k + 2}*1.2`, v: cost * 1.2 }]));
  return bookFile("Tickets.xlsx", [s, ...more], []);
}

it("names the new rows of a list that say in every cell what others of it say, where a column told its rows apart", async () => {
  expect(await said(ledger([...TICKETS, ...NEW, ...NEW]), ledger(TICKETS))).toEqual([
    '- sheet "Tickets", rows 9 and 10: they say in every cell what rows 7 and 8 say, in a list no two rows of which were the same. Take rows 9 and 10 out.',
  ]);
  expect(await said(ledger([...TICKETS, ...NEW, ...TICKETS.slice(3, 4)]), ledger(TICKETS))).toEqual([
    '- sheet "Tickets", row 9: it says in every cell what row 5 says, in a list no two rows of which were the same. Take row 9 out.',
  ]);
  expect(await said(ledger([...TICKETS, ...NEW]), ledger(TICKETS))).toEqual([]);
});

it("does not name like rows in a list that had such, in one whose rows nothing told apart, or where what tells them apart is still to come", async () => {
  const had = [...TICKETS, ...TICKETS.slice(4)];
  expect(await said(ledger([...had, ...NEW, ...NEW]), ledger(had))).toEqual([]);
  const pumps = (ticket: string): Row[] => [[ticket, 46120, "Bilge pump", 80], [ticket, 46120, "Bilge pump", 80]];
  for (const ticket of ["", "TBC", "New ticket"]) expect(await said(ledger([...TICKETS, ...pumps(ticket)]), ledger(TICKETS))).toEqual([]);
  // In a list whose rows go by names, "Vacant" is none.
  const named = (names: readonly string[]): string => ledger(names.map((name) => [name, 46120, "Warden", 80]));
  const wardens = ["Tern", "Alder", "Heron", "Kelpie", "Osprey"];
  expect(await said(named([...wardens, "Vacant", "Vacant"]), named(wardens))).toEqual([]);
  expect(await said(named([...wardens, "Curlew", "Curlew"]), named(wardens))).toHaveLength(1);
  const unnumbered = (rows: readonly Row[]): Row[] => rows.map(([, , what, cost]) => ["Yard", 46101, what, cost]);
  expect(await said(ledger(unnumbered([...TICKETS, ...NEW, ...NEW])), ledger(unnumbered(TICKETS)))).toEqual([]);
});

it("leaves the choice where one new row comes again by itself, as two fares of one day do", async () => {
  const days = (rows: readonly Row[]): Row[] => rows.map(([, day, what, cost], k) => [`${3 + k} May`, day, what, cost]);
  const fare: Row = ["16 May", 46120, "Bus", 2.8];
  expect(await said(ledger([...days(TICKETS), fare, fare]), ledger(days(TICKETS)))).toEqual([
    '- sheet "Tickets", row 8: it says in every cell what row 7 says, in a list no two rows of which were the same. Take row 8 out, unless both are meant.',
  ]);
  expect(await said(ledger([...days(TICKETS), fare, fare, fare]), ledger(days(TICKETS)))).toEqual([expect.stringContaining("Take rows 8 and 9 out, unless all of them are meant.")]);
});

function summary(name: string, last = 8): XSheet {
  const s = new XSheet(name);
  s.line(1, 1, [{ v: "What" }, { v: "Cost" }]);
  ["Rope", "Paint", "Cleats", "Fenders"].forEach((v, k) => s.line(k + 2, 1, [{ v }, { v: k === 3 ? last : 10 + k }]));
  return s;
}

it("names a new sheet that holds what another new one of its name holds", async () => {
  expect(await said(ledger(TICKETS, [summary("By kind"), summary("By kind1")]), ledger(TICKETS))).toEqual([
    '- sheet "By kind1": it holds in every cell what the sheet "By kind" holds, and is new like it. Take it out.',
  ]);
  expect(await said(ledger(TICKETS, [summary("By kind"), summary("By kind1", 9)]), ledger(TICKETS))).toEqual([]);
  // Blank sheets for one week after another are meant to be alike.
  expect(await said(ledger(TICKETS, ["Week", "Week 1", "Week 2"].map((n) => summary(n))), ledger(TICKETS))).toEqual([]);
});

const FUEL = "Fuel is kept in the red shed alone, and nobody smokes within ten metres of it.";
const JACKETS = "Everybody in a boat wears a life jacket, which the warden looks over each spring.";
const head = (text: string): string => `<w:p><w:pPr><w:outlineLvl w:val="1"/></w:pPr>${run(text)}</w:p>`;
const table = (...rows: string[][]): string => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid>${rows.map((r) => `<w:tr>${r.map((c) => `<w:tc><w:p>${run(c)}</w:p></w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>`;
const DAYS = [["Day", "Who opens"], ["Monday", "Wenna"], ["Wednesday", "Uriah"], ["Friday", "Wenna"]];
const rules = (inner: string, days = DAYS): string => wordFile("Rules.docx", `${head("Rules")}${inner}${head("Fuel")}${para(FUEL)}${table(...days)}${para("Keys go back to the office.")}`);
const LIFE = `${head("Life jackets")}${para(JACKETS)}`;

it("names lines of a Word file that stand there again right after themselves", async () => {
  expect(await said(rules(`${LIFE}${LIFE}`), rules(""))).toEqual([
    '- the text ("Life jackets"): this line and the next stand there once more right after themselves. Take the second ones out.',
  ]);
  expect(await said(rules(`${para(JACKETS)}<w:p/>${para(JACKETS)}`), rules(""))).toEqual([
    '- the text ("Everybody in a boat wears a life jacket, which…"): this line stands there once more right after itself. Take the second one out.',
  ]);
  expect(await said(rules(LIFE), rules(""))).toEqual([]);
  expect(await said(rules(`${LIFE}${LIFE}`), rules(`${LIFE}${LIFE}`))).toEqual([]);
});

it("names a sentence that stands in a second place now, by itself, and no part that was copied", async () => {
  const far = `the text ("Everybody in a boat wears a life jacket, which…"): this line stands in two places now, once more after`;
  const CLUB = `${para(JACKETS)}${head("Keys")}${para("The keys hang in the office, behind the door.")}`;
  expect(await said(rules(`${CLUB}${head("Guests")}${para(JACKETS)}`), rules(CLUB))).toEqual([`- ${far} "Guests". Take one of the two out, or, if both are meant, leave them and name it in your reply.`]);
  const part = `${head("In a boat")}${para(JACKETS)}${para("Nobody stands up in one.")}`;
  expect(await said(rules(`${part}${head("Keys")}${part}`), rules(part))).toEqual([]);
  // Of two boats, each in a part of its own, the same may hold; in one part it is said once.
  const boat = `${para("Boat 1: skiff, 5 m")}${para(JACKETS)}${para("It lies at the quay.")}`;
  expect(await said(rules(`${boat}${para("Boat 2: gig, 8 m")}${para(JACKETS)}`), rules(boat))).toEqual([]);
  expect(await said(rules(`${boat}${para("It has two oars.")}${para(JACKETS)}`), rules(boat))).toEqual([expect.stringContaining(`${far} "It has two oars."`)]);
  // Another line of the text came twice before.
  expect(await said(rules(`${CLUB}${head("Guests")}${para(JACKETS)}${para(FUEL)}`), rules(`${CLUB}${para(FUEL)}`))).toEqual([]);
});

it("does not name lines with blanks for one person after another, a sheet of like tickets, or words struck and written anew", async () => {
  const signed = `${head("Signed for the club")}${para("Name: ______________")}${para("Day: ______________")}`;
  expect(await said(rules(`${signed}${signed}`), rules(""))).toEqual([]);
  expect(await said(rules(LIFE.repeat(6)), rules(""))).toEqual([]);
  const HERS = 'w:author="Ines Tolvard" w:date="2026-11-20T09:00:00Z"';
  const tracked = `<w:p><w:pPr><w:rPr><w:del w:id="31" ${HERS}/></w:rPr></w:pPr><w:del w:id="32" ${HERS}><w:r><w:delText>${JACKETS}</w:delText></w:r></w:del></w:p><w:p><w:pPr><w:rPr><w:ins w:id="33" ${HERS}/></w:rPr></w:pPr><w:ins w:id="34" ${HERS}>${run(JACKETS)}</w:ins></w:p>`;
  expect(await said(rules(tracked), rules(para(JACKETS)))).toEqual([]);
});

it("names a table's row that stands in it twice, where no two were the same", async () => {
  expect(await said(rules("", [...DAYS, ["Saturday", "Wilf"], ["Saturday", "Wilf"]]), rules(""))).toEqual([
    '- the table "Day | Who opens": a row stands in it twice, where no two of its rows were the same: "Saturday | Wilf". Take one of the two out.',
  ]);
  expect(await said(rules("", [...DAYS, ["Saturday", "Wilf"], ["Sunday", "Wilf"]]), rules(""))).toEqual([]);
  // Two days more that nobody has named yet are two.
  for (const day of ["TBC", ""]) expect(await said(rules("", [...DAYS, [day, "Wilf"], [day, "Wilf"]]), rules(""))).toEqual([]);
});

it("does not name two like rows of one date, where nothing but the dates told the rows apart", async () => {
  const FARES = [["Day", "What for"], ["3 June 2031", "Bus to the quay"], ["10 June 2031", "Rope"], ["17 June 2031", "Paint"], ["Total", ""]];
  const [bus, code] = [["24 June 2031", "Bus to the quay"], ["F-24", "Bus to the quay"]];
  expect(await said(rules("", [...FARES.slice(0, -1), bus, bus, ["Total", ""]]), rules("", FARES))).toEqual([]);
  const numbered = FARES.slice(0, -1).map(([, what = ""], k) => [k === 0 ? "No" : `F-${k}`, what]);
  expect(await said(rules("", [...numbered, code, code]), rules("", numbered))).toEqual([
    '- the table "No | What for": a row stands in it twice, where no two of its rows were the same: "F-24 | Bus to the quay". Take one of the two out.',
  ]);
});

const HERS = 'w:author="Ines Tolvard" w:date="2026-11-20T09:00:00Z"';
function noted(...ids: number[]): string {
  const marks = ids.map((id) => `<w:commentRangeStart w:id="${id}"/>`).join("");
  const ends = ids.map((id) => `<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`).join("");
  const file = wordFile("Rules.docx", `<w:p>${marks}${run(FUEL)}${ends}</w:p>`);
  if (ids.length > 0) withComments(file, ids.map((id) => `<w:comment w:id="${id}" ${HERS} w:initials="IT"><w:p>${run("Is ten metres enough here?")}</w:p></w:comment>`).join(""));
  return file;
}

it("names a comment that stands twice on one paragraph", async () => {
  expect(await said(noted(4, 5), noted())).toEqual([
    '- the comment "Is ten metres enough here?": it stands twice on the same paragraph, by the same author. Take the second one out, with its range and its mark in the text (w:id 5).',
  ]);
  expect(await said(noted(4, 5), noted(4, 5))).toEqual([]);
  expect(await said(noted(4), noted())).toEqual([]);
});

type Fee = readonly [boat: string, fee: string, marks?: string];
const MARKED = `<w:commentRangeStart w:id="4"/>|<w:commentRangeEnd w:id="4"/><w:r><w:commentReference w:id="4"/></w:r>`;
/** A list of boats and fees, of which one is commented and marked for the reference in the line under it. */
function fees(...rows: readonly Fee[]): string {
  const cell = (text: string, marks = "|"): string => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p>${marks.split("|")[0]}${run(text)}${marks.split("|")[1]}</w:p></w:tc>`;
  const list = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows.map(([boat, fee, marks]) => `<w:tr>${cell(boat)}${cell(fee, marks)}</w:tr>`).join("")}</w:tbl>`;
  const file = wordFile("Rules.docx", `${list}<w:p>${run("The highest fee is ")}${begin(" REF TopFee \\h ")}${run("140")}${fld("end")}${run(".")}</w:p>`);
  withComments(file, `<w:comment w:id="4" ${HERS} w:initials="IT"><w:p>${run("Is this the fee of this year?")}</w:p></w:comment>`);
  return file;
}

it("names a comment whose marks came along with the copy of a row", async () => {
  const old = (): string => fees(["Curlew", "95"], ["Teal", "140", MARKED]);
  expect(await said(fees(["Curlew", "95"], ["Teal", "140", MARKED], ["Eider", "60", MARKED]), old())).toEqual([
    '- the comment "Is this the fee of this year?": it is marked in two places now, on "140" and on "60". Take its range and its mark out of "60" (w:id 4).',
  ]);
  expect(await said(fees(["Eider", "60", MARKED], ["Curlew", "95"], ["Teal", "140", MARKED]), old())).toEqual([
    '- the comment "Is this the fee of this year?": it is marked in two places now, on "60" and on "140". Take its range and its mark out of "60" (w:id 4).',
  ]);
  expect(await said(fees(["Curlew", "95"], ["Teal", "140", MARKED], ["Eider", "60"]), old())).toEqual([]);
});

it("takes the first of two bookmarks of one name, which a copied row brings along, for the place a reference leads to", async () => {
  const mark = '<w:bookmarkStart w:id="7" w:name="TopFee"/>|<w:bookmarkEnd w:id="7"/>';
  const all = async (now: string, old: string): Promise<string[]> => (await runAo(["check", now, "--against", old], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- "));
  const old = (): string => fees(["Curlew", "95"], ["Teal", "140", mark]);
  expect(await all(fees(["Curlew", "95"], ["Teal", "140", mark], ["Eider", "60", mark]), old())).toEqual([]);
  expect(await all(fees(["Eider", "60", mark], ["Curlew", "95"], ["Teal", "140", mark]), old())).toEqual([
    '- the text: a reference shows what its place was before: "140" in "The highest fee is 140." leads to words that are "60" now. Write what each leads to into the field\'s shown words.',
  ]);
});

const slide = (title: string, note: string, left = 3): GSlide => ({ layout: "Title and Content", pieces: [titleOf(title), boxOf("Note", left, note)] });
const deck = (...slides: GSlide[]): string => written("Boats.pptx", smallDeck("Boats", slides));
const OLD = [slide("The slip", "Eleven boats lie on it in winter."), slide("The crane", "It lifts four tonnes at most.")];
const PLAN = ["What comes next", "The slip is mended in March, and the crane is looked over in April."] as const;
const NEXT = slide(...PLAN);

it("names a new slide that stands in the deck twice", async () => {
  expect(await said(deck(...OLD, NEXT, NEXT), deck(...OLD))).toEqual(['- slide 4 "What comes next": it is in all it holds the same as slide 3, and new like it. Take it out.']);
  expect(await said(deck(...OLD, NEXT), deck(...OLD))).toEqual([]);
  // The same words set otherwise are the next step of a slide that is built up.
  expect(await said(deck(...OLD, NEXT, slide(...PLAN, 4)), deck(...OLD))).toEqual([]);
});

it("names two new slides that both stand there twice, and none that was put after each part of the deck", async () => {
  const more = slide("Who sees to it", "Tove Berg keeps the list of the two jobs.");
  expect(await said(deck(...OLD, NEXT, more, NEXT, more), deck(...OLD))).toEqual([
    '- slide 5 "What comes next": it is in all it holds the same as slide 3, and new like it. Take it out. 1 more like it: slide 6.',
  ]);
  const [slip = NEXT, crane = NEXT] = OLD;
  expect(await said(deck(slip, NEXT, crane, NEXT), deck(...OLD))).toEqual([]);
});
