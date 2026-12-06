// A paragraph written as one tag, `<w:p/>`, that ends its container: a new file's only paragraph, an empty cell's.
// Words written into it and a paragraph added after it in one batch both rewrote the whole tag, and the write failed
// as a core fault on every line of a new file's first save. Each in both modes: the guard and the hard checks are
// silent, and rejecting gives the base back.
import type { DocState } from "@agentic-office/contracts";
import type { AnchorId, DocOp } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { verifyEffect } from "../guard/index.ts";
import { revisionsOf } from "../revisions/registry/index.ts";
import { rejectRevisions } from "../revisions/write/index.ts";
import { p, r } from "../wml/docx.fixture.ts";
import { open, texts } from "./ops.fixture.ts";
import { failures, grid, tbl, tc, tr, write } from "./tables.fixture.ts";

const onlyEmpty = (): DocState => open({ body: "<w:p/>" });
const emptyCell = (): DocState =>
  open({
    body: [
      p(r("Before.")),
      tbl([tr([tc("Name"), "<w:tc><w:p/></w:tc>"])], [2000, 2000]),
      p(r("After.")),
    ].join(""),
  });

/** The empty paragraph's anchor: the only text block that holds nothing. */
const empty = (s: DocState): AnchorId => {
  const hit = texts(s).find((b) => b.text === "");
  if (hit === undefined) throw new Error("no empty paragraph");
  return hit.anchor;
};

const fill = (a: AnchorId, words: string): DocOp => ({
  op: "replace_text",
  anchor: a,
  expect: "",
  replace: words,
});
const after = (a: AnchorId, text: string): DocOp => ({
  op: "insert_blocks",
  where: "after",
  anchor: a,
  blocks: [{ text }],
});

const words = (s: DocState): string[] => texts(s).map((b) => b.text);

function written(base: DocState, ops: readonly DocOp[], mode: "tracked" | "direct"): DocState {
  const out = write(base, ops, mode);
  expect(verifyEffect(base, out.next, out.effect)).toEqual([]);
  expect(failures(base, out, mode)).toEqual([]);
  const keys = revisionsOf(out.next.doc).entries.map((e) => e.key);
  expect(words(rejectRevisions(out.next, keys))).toEqual(
    mode === "tracked" ? words(base) : words(out.next),
  );
  return out.next;
}

describe("an empty paragraph written as one tag that ends its container", () => {
  test.each(["tracked", "direct"] as const)(
    "a new file's only paragraph takes words and a paragraph after it in one batch, %s",
    (mode) => {
      const base = onlyEmpty();
      const a = empty(base);
      const next = written(
        base,
        [fill(a, "What we need to do"), after(a, "Testing is in March.")],
        mode,
      );
      expect(words(next)).toEqual(["What we need to do", "Testing is in March."]);
    },
  );

  test.each(["tracked", "direct"] as const)(
    "an empty cell's paragraph takes words and a paragraph after it in the cell, %s",
    (mode) => {
      const base = emptyCell();
      const a = empty(base);
      const next = written(base, [fill(a, "Ada Byrne"), after(a, "Room 4")], mode);
      expect(grid(next)).toEqual([["Name", "Ada Byrne Room 4"]]);
    },
  );
});
