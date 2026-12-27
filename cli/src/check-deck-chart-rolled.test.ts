// ao check on a chart that draws a table's columns, once the deck moves on a quarter: the column a series drew stands a
// place further to the left, and the chart is held against that one.
import { afterEach, expect, it } from "vitest";
import { box, type GSlide } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

interface Quarter {
  readonly name: string;
  /** What each yard took in, as the table gives it and as the chart draws it. */
  readonly told: readonly string[];
  readonly drawn: readonly number[];
}
const YARDS = ["North", "Middle", "South"];
const SPRING: Quarter = { name: "Spring", told: ["£12.4m", "£14.1m", "£9.6m"], drawn: [12.4, 14.1, 9.6] };
const SUMMER: Quarter = { name: "Summer", told: ["£13.2m", "£14.6m", "£10.1m"], drawn: [13.2, 14.6, 10.1] };
const AUTUMN: Quarter = { name: "Autumn", told: ["£13.9m", "£13.8m", "£10.3m"], drawn: [13.9, 13.8, 10.3] };

function deck(told: readonly Quarter[], drawn: readonly Quarter[] = told): Uint8Array {
  const rows = [["Yard", ...told.map((q) => q.name)], ...YARDS.map((yard, k) => [yard, ...told.map((q) => q.told[k] ?? "")])];
  const slide: GSlide = {
    layout: "Title Only",
    pieces: [
      titleOf("What the yards took in"),
      { kind: "table", name: "Takings", box: box(1, 1.6, 5, 2), rows },
      { kind: "chart", name: "Drawn", box: box(1, 4, 7, 3), chart: 0, alt: "Takings by yard" },
    ],
  };
  return smallDeck("Yards", [slide], [], [{ title: "", categories: [...YARDS], series: drawn.map((q) => ({ name: q.name, values: [...q.drawn] })) }]);
}
const plain = (q: Quarter): Quarter => ({ ...q, told: q.told.map((t) => t.replace(/[£m]/gu, "")) });
async function said(now: Uint8Array, was: readonly Quarter[] = [SPRING, SUMMER]): Promise<string[]> {
  const old = written("Yards, as it was.pptx", deck(was));
  const { text } = await runAo(["check", written("Yards.pptx", now), "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("it drew the table's figures"));
}

it("names none where the table and the chart both moved on", async () => {
  expect(await said(deck([SUMMER, AUTUMN]))).toEqual([]);
  expect(await said(deck([SUMMER, AUTUMN].map(plain)), [SPRING, SUMMER].map(plain))).toEqual([]);
});

it("names the chart that draws another figure than its own column now", async () => {
  const other = { ...SUMMER, drawn: [13.2, 16.4, 10.1] };
  expect(await said(deck([SUMMER, AUTUMN], [other, AUTUMN]))).toEqual([expect.stringMatching(/series "Summer".*Middle is 16\.4 in the chart and £14\.6m in /u)]);
});

it("names the chart that stayed where the table moved on", async () => {
  expect(await said(deck([SUMMER, AUTUMN], [SPRING, SUMMER]))).toEqual([expect.stringMatching(/North is 12\.4 in the chart and £13\.2m in /u)]);
});

it("holds neither the chart nor a sentence against a column that gives another thing now", async () => {
  const yards = (head: string, told: readonly string[]): Uint8Array =>
    smallDeck("Yards", [
      { layout: "Title Only", pieces: [titleOf("What the yards took in"), boxOf("Says", 1.6, "North took in £2,100 on 90 days"), { kind: "chart", name: "Drawn", box: box(1, 3, 7, 3), chart: 0, alt: "Takings by yard" }] },
      { layout: "Title Only", pieces: [titleOf("Yard by yard"), { kind: "table", name: "Takings", box: box(1, 1.6, 7, 2), rows: [["Yard", "Days", head], ...YARDS.map((yard, k) => [yard, ["90", "64", "48"][k] ?? "", told[k] ?? ""])] }] },
    ], [], [{ title: "", categories: [...YARDS], series: [{ name: "Taken 2030", values: [2100, 1120, 980] }] }]);
  const old = written("Yards, as it was.pptx", yards("Taken 2030", ["£2,100", "£1,120", "£980"]));
  const lines = async (now: Uint8Array): Promise<string[]> =>
    (await runAo(["check", written("Yards.pptx", now), "--against", old], { PATH: "" })).text.split("\n").filter((l) => /it drew the table's figures|it still says/u.test(l));
  expect(await lines(yards("Taken a day", ["£23", "£18", "£20"]))).toEqual([]);
  expect(await lines(yards("Taken 2031", ["£2,300", "£1,180", "£990"]))).toEqual([
    expect.stringContaining("North is 2100 in the chart and £2,300 in slide 2, and so for 2 more values."),
    expect.stringContaining('it still says "£2,100", where slide 2 now says "£2,300".'),
  ]);
});
