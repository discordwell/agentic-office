import { callRenderer } from "@agentic-office/tools";
import { describe, expect, test } from "vitest";
import type { LayoutNote, RenderOutput } from "../render/output.ts";
import { DOC_TOOLS } from "../tools/index.ts";
import { noteLines, renderDocRender } from "./render.ts";

const TIGHT = "{a1b2c3} sits right under the table, with no space between them";
const output = (notes: readonly LayoutNote[]): RenderOutput => ({
  doc: "minutes.docx",
  draft: 2,
  unit: "page",
  pageCount: 2,
  before: 2,
  legend: [],
  unlisted: 0,
  notes,
  images: [],
  noImages: null,
  failed: null,
});
const fix = (): string => "space before on its line, as [8 pt before]";

describe("a layout note's fix", () => {
  test("a note the turn made names its fix; one there before the turn is left unless the request is about the look", () => {
    const lines = noteLines(
      output([
        { kind: "tight_after_table", page: 1, text: TIGHT, turn: "new" },
        { kind: "tight_after_table", page: 2, text: TIGHT, turn: "before" },
      ]),
      fix,
    );
    expect(lines.slice(0, 2)).toEqual([
      `note: ${TIGHT} · new this turn · fix: space before on its line, as [8 pt before]`,
      `note: ${TIGHT} · there before this turn · leave it unless the request is about the look`,
    ]);
  });

  test("a row split the turn made names doc.format's fix at that row; one there before it is left alone", () => {
    const split = "page 1: the row {r0w123} of the table {t4b567} is split, running on to page 2";
    const text = renderDocRender(
      output([
        { kind: "row_split", page: 1, text: split, turn: "new" },
        { kind: "row_split", page: 1, text: split, turn: "before" },
      ]),
      20_000,
      callRenderer("mcp", DOC_TOOLS),
    );
    const lines = text.split("\n").filter((l) => l.includes(split));
    expect(lines).toEqual([
      `note: ${split} · new this turn · fix: doc.format {"action": "table", "anchor": "r0w123", "breakAcrossPages": false}`,
      `note: ${split} · there before this turn · leave it unless the request is about the look`,
    ]);
  });
});
