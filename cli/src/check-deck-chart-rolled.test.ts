// ao check on a chart that draws a table's columns, once the deck moves on a quarter: the column a series drew stands a
// place further to the left, and the chart is held against that one.
import { afterEach, expect, it } from "vitest";
import { box, type GSlide } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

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
