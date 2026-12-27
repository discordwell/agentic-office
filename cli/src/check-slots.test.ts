// ao check on the times of a programme that do not fit each other any more: a part's length, a part that begins before
// the one above it ends, and time that is no part's.
import { afterEach, expect, it } from "vitest";
import { isSure } from "./check/turn-end.ts";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para, run } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

type Row = readonly string[];
const table = (rows: readonly Row[]): string => `<w:tbl><w:tblPr/><w:tblGrid>${"<w:gridCol/>".repeat(rows[0]?.length ?? 0)}</w:tblGrid>${rows.map((r) => `<w:tr>${r.map((c) => `<w:tc><w:p>${run(c)}</w:p></w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>`;
const day = (body: string): string => wordFile("Quay day.docx", `${para("What happens on the quay, and who speaks.")}${body}${para("Tea is on the slipway.")}`);
async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const SPEAKERS: readonly Row[] = [["Speaker", "Slot", "Length"], ["Ines Ode", "09.40–10.25", "45 minutes, with 10 for questions"], ["Tove Berg", "10.25–10.55", "30 minutes"], ["Marta Lind", "11.15–12.15", "1 hour"]];
/** The speakers with these times and lengths, by row. */
const speakers = (cells: Readonly<Record<number, readonly [slot: string, length: string]>>): string => day(table(SPEAKERS.map((r, k) => [r[0] ?? "", ...(cells[k] ?? r.slice(1))])));

it("names a part whose times do not make the length it is said to have", async () => {
  const was = speakers({});
  expect(await said(speakers({ 2: ["10.25–10.45", "30 minutes"] }), was)).toEqual([
    `- a table's row ("Tove Berg | 10.25–10.45 | 30 minutes"): "Tove Berg" runs from 10.25 to 10.45 and is said to take 30 minutes, where the times of each part made its length before. Put right the times or the length, whichever is wrong.`,
  ]);
  const both = await said(speakers({ 1: ["09.40–10.10", "45 minutes"], 2: ["10.10–10.55", "30 minutes"] }), was);
  expect(both).toEqual([expect.stringContaining(`"Ines Ode" runs from 09.40 to 10.10 and is said to take 45 minutes; "Tove Berg" runs from 10.10 to 10.55 and is said to take 30 minutes, where`)]);
  expect(await said(speakers({ 1: ["09.40–10.10", "30 minutes"], 2: ["10.10–10.55", "45 min"], 3: ["12.30–1.45 pm", "1 h 15"] }), was)).toEqual([]);
  // Two parts at once may be meant; a length that is not the one its times have is not.
  expect(["untrue slots a", "untrue clash a", "untrue gap a"].map((key) => isSure({ key, rank: 1 }))).toEqual([true, false, false]);
});

const PARTS: readonly Row[] = [["Time", "What"], ["09.30–09.40", "Welcome"], ["09.40–10.25", "The new crane"], ["10.25–10.55", "Knots"], ["10.55–11.15", "Break"], ["11.15–12.00", "The boats"]];
const parts = (times: Readonly<Record<number, string>>): string => day(table(PARTS.map((r, k) => [times[k] ?? r[0] ?? "", r[1] ?? ""])));

it("names two parts at once, and time that is no part's", async () => {
  const was = parts({});
  expect(await said(parts({ 2: "09.40–10.40" }), was)).toEqual([
    `- a table's row ("10.25–10.55 | Knots"): "Knots" begins at 10.25, before "The new crane" above it ends at 10.40, where each part began as the one above it ended. Move one of them and what follows it, or, if two are to run at once, say so in your reply.`,
  ]);
  expect(await said(parts({ 2: "09.40–10.10" }), was)).toEqual([
    `- a table's row ("10.25–10.55 | Knots"): "Knots" begins at 10.25, and "The new crane" above it ends at 10.10, where each part began as the one above it ended: the time between is nobody's now. Give it to one of them or move what follows, or, if it is to stay free, say so in your reply.`,
  ]);
  expect(await said(parts({ 2: "09.40–10.40", 3: "10.40–10.55" }), was)).toEqual([]);
  // The day had a gap before.
  expect(await said(parts({ 2: "09.40–10.10", 5: "11.30–12.00" }), parts({ 5: "11.30–12.00" }))).toEqual([]);
});

it("does not name two parts of one time in two places, and names them in one", async () => {
  const places = (...more: readonly Row[]): string => day(table([["Time", "What", "Where"], ["10.00–11.00", "Knots", "Loft"], ["11.00–12.00", "Row a gig", "Quay"], ...more, ["12.00–13.00", "Lunch", "Loft"], ["13.00–14.00", "The boats", "Quay"]]));
  expect(await said(places(["11.00–12.00", "Paint a paddle", "Yard"]), places())).toEqual([]);
  for (const row of [["11.00–12.00", "Paint a paddle", "Quay"], ["11.30–12.00", "Paint a paddle", "Yard"]]) expect(await said(places(row), places())).toEqual([expect.stringContaining(`"Paint a paddle" begins at ${row[0]?.slice(0, 5)}, before "Row a gig" above it ends at 12.00`)]);
});

it("reckons an end that no cell gives from the length, in lines as in tables", async () => {
  const lines = (...all: readonly string[]): string => day(all.map((l) => para(l)).join(""));
  const was = lines("9.30 Welcome (10 minutes)", "9.40 The new crane (45 minutes)", "10.25 Knots (30 minutes)", "10.55 Break");
  expect(await said(lines("9.30 Welcome (10 minutes)", "9.40 The new crane (1 hour)", "10.25 Knots (30 minutes)", "10.55 Break"), was)).toEqual([
    expect.stringContaining(`"Knots (30 minutes)" begins at 10.25, before "The new crane (1 hour)" above it ends at 10.40, where`),
  ]);
  const rows = (minutes: string): string => day(table([["Start", "Minutes", "What"], ["09:30", "10", "Welcome"], ["09:40", minutes, "The new crane"], ["10:25", "30", "Knots"], ["10:55", "20", "Break"]]));
  expect(await said(rows("30"), rows("45"))).toEqual([expect.stringContaining(`"Knots" begins at 10:25, and "The new crane" above it ends at 10:10, where`)]);
});

it("reads lengths in plain hours, and a table that goes over two days", async () => {
  const steps = (...rows: readonly Row[]): string => day(table([["Step", "From", "To", "Hours"], ...rows]));
  const lift: Row = ["Lift", "8:00 am", "10:00 am", "2"];
  const was = steps(lift, ["Paint", "10:00 am", "1:00 pm", "3"], ["Dry", "1:00 pm", "5:00 pm", "4"]);
  expect(await said(steps(lift, ["Paint", "10:00 am", "2:00 pm", "3"], ["Dry", "2:00 pm", "6:00 pm", "4"]), was)).toEqual([expect.stringContaining(`"Paint" runs from 10:00 am to 2:00 pm and is said to take 3 hours, where`)]);
  const days = (...of: readonly number[]): string => day(table([["Day", "Time", "What"], ...[["Monday", "09.00–10.00", "Cranes"], ["", "10.00–11.00", "Knots"], ["", "11.00–12.00", "Boats"], ["Tuesday", "08.30–09.00", "Tea"], ["", "09.00–10.00", "Ropes"], ["", "10.00–11.00", "Sails"]].filter((_, k) => of.includes(k))]));
  expect(await said(days(0, 2, 3, 4, 5), days(0, 1, 2, 3, 4, 5))).toEqual([expect.stringContaining(`"Boats" begins at 11.00, and "Cranes" above it ends at 10.00, where`)]);
  expect(await said(days(0, 1, 3, 4, 5), days(0, 1, 2, 3, 4, 5))).toEqual([]);
});

it("names a stage of a plan that begins before the one above it ends", async () => {
  const plan = (cells: Readonly<Record<number, readonly [from: string, to: string]>>): string =>
    day(table([["Stage", "From", "To"], ...[["Dredging", "1 March 2027", "12 March 2027"], ["Piles", "15 March 2027", "9 April 2027"], ["Deck", "12 April 2027", "30 April 2027"], ["Paint", "3 May 2027", "7 May 2027"]].map((r, k) => [r[0] ?? "", ...(cells[k] ?? r.slice(1))])]));
  const was = plan({});
  expect(await said(plan({ 1: ["15 March 2027", "16 April 2027"] }), was)).toEqual([
    `- a table's row ("Deck | 12 April 2027 | 30 April 2027"): "Deck" begins on 12 April 2027, before "Piles" above it ends on 16 April 2027, where each stage began as the one above it ended. Move one of them and what follows it, or, if two are to run at once, say so in your reply.`,
  ]);
  expect(await said(plan({ 1: ["15 March 2027", "2 April 2027"] }), was)).toEqual([expect.stringContaining(`"Deck" begins on 12 April 2027, and "Piles" above it ends on 2 April 2027, where`)]);
  expect(await said(plan({ 1: ["15 March 2027", "16 April 2027"], 2: ["19 April 2027", "7 May 2027"], 3: ["10 May 2027", "14 May 2027"] }), was)).toEqual([]);
  // Two stages ran at once before.
  const both = plan({ 3: ["19 April 2027", "7 May 2027"] });
  expect(await said(plan({ 1: ["15 March 2027", "16 April 2027"], 3: ["19 April 2027", "7 May 2027"] }), both)).toEqual([]);
});

it("names a stage whose days are not as many as it says, in days written in digits", async () => {
  const plan = (end: string, days = "20"): string =>
    day(table([["Stage", "From", "To", "Working days"], ["Dredging", "01/03/2027", "12/03/2027", "10"], ["Piles", "15/03/2027", end, days], ["Deck", "19/04/2027", "07/05/2027", "15"], ["Paint", "10/05/2027", "14/05/2027", "5"]]));
  expect(await said(plan("16/04/2027"), plan("09/04/2027"))).toEqual([
    expect.stringContaining(`"Piles" runs from 15/03/2027 to 16/04/2027 and is said to take 20 working days, where the days of each stage made its length before. Put right the days or the length, whichever is wrong.`),
  ]);
  expect(await said(plan("16/04/2027", "25"), plan("09/04/2027"))).toEqual([]);
});

it("takes no dates for times, and no table that was turned into another", async () => {
  const dates = (end: string): string => day(table([["When", "What"], ["01.03–05.03", "Dredge"], [`05.03–${end}`, "Piles"], ["10.03–12.03", "Deck"], ["12.03–12.04", "Paint"]]));
  expect(await said(dates("08.03"), dates("10.03"))).toEqual([]);
  expect(await said(parts({ 1: "09.30–10.00", 2: "09.30–10.00", 3: "09.30–10.00", 4: "10.00–10.30", 5: "10.00–10.30" }), parts({}))).toEqual([]);
});

it("says nothing of the stages of a plan put in another order with their days, and names one whose days were changed there", async () => {
  const stages = [["Slates", "Tove Berg", "1 March 2027", "12 March 2027"], ["Boards", "Per Strand", "15 March 2027", "9 April 2027"], ["Doors", "Tove Berg", "12 April 2027", "30 April 2027"], ["Paint", "Per Strand", "3 May 2027", "7 May 2027"]] as const;
  const plan = (order: readonly number[], last = "7 May 2027"): string => day(table([["Stage", "Who", "From", "To"], ...order.map((k) => [...(stages[k] ?? []).slice(0, 3), k === 3 ? last : (stages[k]?.[3] ?? "")])]));
  expect(await said(plan([0, 1, 3, 2]), plan([0, 1, 2, 3]))).toEqual([]);
  expect(await said(plan([0, 1, 3, 2], "14 May 2027"), plan([0, 1, 2, 3]))).toEqual([expect.stringContaining(`"Doors" begins on 12 April 2027, before "Paint" above it ends on 14 May 2027, where`), expect.stringContaining(`"Paint" begins on 3 May 2027, and "Boards" above it ends on 9 April 2027, where`)]);
});
