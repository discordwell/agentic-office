// A note's fact against the version the turn opened: its numbers may move, its blocks and its page's text may not.
import type { LayoutNote, PageLegend } from "@agentic-office/contracts/render";
import { describe, expect, test } from "vitest";
import { markTurn } from "./render-turn.ts";

const page = (n: number, first: string, starts: readonly string[] = []): PageLegend => ({
  page: n,
  first,
  last: first,
  starts,
  slide: null,
});
const short = (n: number, lines: number): LayoutNote => ({
  kind: "short_last_page",
  page: n,
  text: `page ${n}, the last, holds ${lines} lines: its content ends 5% of the way down its text area`,
});
const wide = (n: number, cm: string): LayoutNote => ({
  kind: "past_text_area",
  page: n,
  text: `page ${n}: the table {8p97ed} runs ${cm} cm past the right margin`,
});

describe("a note against the version the turn opened", () => {
  test("a short last page of other text is new, though the opened version's last page was short too", () => {
    const opened = { notes: [short(3, 4)], legend: [page(3, "9. Signatures")] };
    const now = { notes: [short(6, 3)], legend: [page(6, "27. The landlord's counsel")] };
    expect(markTurn(now, opened).map((n) => n.turn)).toEqual(["new"]);
  });

  test("the same short last page, moved by pages before it, was there before", () => {
    const opened = { notes: [short(3, 4)], legend: [page(3, "9. Signatures", ["a1b2c3"])] };
    const now = { notes: [short(5, 4)], legend: [page(5, "9. Signatures", ["a1b2c3"])] };
    expect(markTurn(now, opened).map((n) => n.turn)).toEqual(["before"]);
  });

  test("a table named by its anchor keeps its fact when its overflow and its page change", () => {
    const opened = { notes: [wide(4, "1.7")], legend: [] };
    const now = { notes: [wide(5, "2.0"), short(6, 2)], legend: [page(6, "x")] };
    expect(markTurn(now, opened).map((n) => n.turn)).toEqual(["before", "new"]);
  });

  test("a deck slide's empty space was there before when only its title's words changed", () => {
    const empty: LayoutNote = {
      kind: "empty_lower_part",
      page: 2,
      text: "its own content ends 46% of the way down, so its lower 54% is empty",
    };
    const slide = (first: string): PageLegend => ({
      page: 2,
      first,
      last: "count the spawn",
      starts: ["s1ide2", "t1t1e2", "b0dy22"],
      slide: { number: 2, hidden: false },
    });
    const opened = { notes: [empty], legend: [slide("Tench Ospery Vintrel")] };
    const now = { notes: [empty], legend: [slide("Tench ospery vintrel")] };
    expect(markTurn(now, opened).map((n) => n.turn)).toEqual(["before"]);
  });

  test("no mark where the opened version was not read, and none on the count", () => {
    const count: LayoutNote = { kind: "page_count", page: null, text: "6 pages" };
    expect(markTurn({ notes: [short(6, 3)], legend: [] }, null)[0]?.turn).toBeUndefined();
    expect(
      markTurn({ notes: [count], legend: [] }, { notes: [], legend: [] })[0]?.turn,
    ).toBeUndefined();
  });
});
