// A note's fact against the version the turn opened: its numbers may move, its blocks and its page's text may not.
import type { LayoutNote, PageLegend } from "@agentic-office/contracts/render";
import { expect, test } from "vitest";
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

const empty: LayoutNote = { kind: "empty_lower_part", page: 2, text: "its own content ends 46% of the way down, so its lower 54% is empty" };
const slide = (first: string): PageLegend => ({ page: 2, first, last: "count the spawn", starts: ["s1ide2", "t1t1e2", "b0dy22"], slide: { number: 2, hidden: false } });
const count: LayoutNote = { kind: "page_count", page: null, text: "6 pages" };
type Seen = Parameters<typeof markTurn>[0];
const CASES: Readonly<Record<string, readonly [opened: Seen | null, now: Seen, turns: readonly (string | undefined)[]]>> = {
  "a short last page of other text is new": [{ notes: [short(3, 4)], legend: [page(3, "9. Signatures")] }, { notes: [short(6, 3)], legend: [page(6, "27. The landlord's counsel")] }, ["new"]],
  "the same short last page, moved by pages before it, is not": [{ notes: [short(3, 4)], legend: [page(3, "9. Signatures", ["a1b2c3"])] }, { notes: [short(5, 4)], legend: [page(5, "9. Signatures", ["a1b2c3"])] }, ["before"]],
  "a table named by its anchor stays the one it was at another width and page": [{ notes: [wide(4, "1.7")], legend: [] }, { notes: [wide(5, "2.0"), short(6, 2)], legend: [page(6, "x")] }, ["before", "new"]],
  "a slide whose title alone reads otherwise is as empty as it was": [{ notes: [empty], legend: [slide("Tench Ospery Vintrel")] }, { notes: [empty], legend: [slide("Tench ospery vintrel")] }, ["before"]],
  "nothing is said where the opened version was not read": [null, { notes: [short(6, 3)], legend: [] }, [undefined]],
  "nothing is said of the count of pages": [{ notes: [], legend: [] }, { notes: [count], legend: [] }, [undefined]],
};

test("a note on the pages is new, or was there before the turn, by its place and its text and not by its numbers", () => {
  for (const [what, [opened, now, turns]] of Object.entries(CASES)) expect([what, markTurn(now, opened).map((n) => n.turn)]).toEqual([what, turns]);
});
