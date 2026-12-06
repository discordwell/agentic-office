// Table ops in a proposal's history: the same batch on the same draft gives the same bytes and anchors; replaying a
// proposal with a table op reverted gives the bytes of never applying it; a rebase displaces a table op when the
// person changed any block of its table (stricter than an op on one block); and the card counts the rows and
// columns a turn added and deleted.
import type { DocState, ProposalEntry } from "@agentic-office/contracts";
import type { CallId, DocOp, OpId } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { buildChangeCard } from "../card/index.ts";
import { savePackage } from "../opc/index.ts";
import { rebase } from "../rebase/index.ts";
import { replay } from "../replay/index.ts";
import { p, r } from "../wml/docx.fixture.ts";
import { ACTOR, applied, context, open } from "./ops.fixture.ts";
import { blocksOf, rowsOf, tbl, tc, tr } from "./tables.fixture.ts";

const base = (): DocState =>
  open({
    body: [
      p(r("Intro.")),
      tbl([tr([tc("A1"), tc("A2")]), tr([tc("B1"), tc("B2")])], [2000, 2000]),
      p(r("Between.")),
      tbl([tr([tc("C1"), tc("C2")])], [2000, 2000]),
      p(r("End.")),
    ].join(""),
  });

const bytes = (s: DocState): string => Buffer.from(savePackage(s.doc)).toString("base64");
const entry = (
  op: number,
  source: DocOp,
  state: ProposalEntry["state"] = "live",
): ProposalEntry => ({
  op: op as OpId,
  call: `call-${op}` as CallId,
  source,
  state,
  revisions: [],
});

describe("table ops in history", () => {
  test("the same table batch on the same draft gives the same bytes and anchors", () => {
    const s = base();
    const ops: DocOp[] = [
      {
        op: "insert_blocks",
        where: "after",
        anchor: rowsOf(s)[0]?.anchor ?? ("" as never),
        blocks: [{ cells: ["x", "y"] }],
      },
      {
        op: "insert_blocks",
        where: "after",
        anchor: rowsOf(s)[2]?.grid[1]?.anchor ?? ("" as never),
        blocks: [{ cells: ["z"] }],
      },
    ];
    const a = applied(s, ops);
    const b = applied(s, ops);
    expect(bytes(a.next)).toBe(bytes(b.next));
    expect(a.next.anchors).toEqual(b.next.anchors);
  });

  test("a proposal replayed with its row insertion reverted gives the bytes of never applying it", () => {
    const s = base();
    const row: DocOp = {
      op: "insert_blocks",
      where: "after",
      anchor: rowsOf(s)[0]?.anchor ?? ("" as never),
      blocks: [{ cells: ["x", "y"] }],
    };
    const col: DocOp = {
      op: "insert_blocks",
      where: "after",
      anchor: rowsOf(s)[2]?.grid[0]?.anchor ?? ("" as never),
      blocks: [{ cells: ["z"] }],
    };
    const both = replay(s, [entry(1, row, "reverted"), entry(2, col)], context("tracked"));
    const only = replay(s, [entry(2, col)], context("tracked"));
    if (!both.ok || !only.ok) throw new Error("the replay was refused");
    expect(bytes(both.state)).toBe(bytes(only.state));
  });

  test("a rebase displaces a table op when the person changed any block of its table, and keeps one elsewhere", () => {
    const s = base();
    const first = rowsOf(s)[0]?.anchor ?? ("" as never);
    const last = rowsOf(s)[2]?.anchor ?? ("" as never);
    const ops = [
      entry(1, {
        op: "insert_blocks",
        where: "after",
        anchor: first,
        blocks: [{ cells: ["x", "y"] }],
      }),
      entry(2, {
        op: "insert_blocks",
        where: "after",
        anchor: last,
        blocks: [{ cells: ["z", "w"] }],
      }),
    ];
    const b2 = blocksOf(s).find((b) => "text" in b && b.text === "B2")?.anchor ?? ("" as never);
    const theirs = applied(
      s,
      [{ op: "replace_text", anchor: b2, expect: "B2", replace: "B2 checked" }],
      "direct",
    ).next;
    const out = rebase(theirs, s, ops, ACTOR, context("tracked", 3));
    expect(out.displaced.map((d) => d.op)).toEqual([1]);
    expect(out.entries.map((e) => e.state)).toEqual(["displaced", "live"]);
  });

  test("the card counts the rows and the columns a turn added and deleted", () => {
    const s = base();
    const out = applied(s, [
      {
        op: "insert_blocks",
        where: "after",
        anchor: rowsOf(s)[0]?.anchor ?? ("" as never),
        blocks: [{ cells: ["x", "y"] }, { cells: ["v", "w"] }],
      },
      {
        op: "delete_blocks",
        targets: [{ anchor: rowsOf(s)[2]?.grid[1]?.anchor ?? ("" as never), expect: "C2" }],
      },
    ]);
    const card = buildChangeCard(
      s,
      out.next,
      "t.docx",
      {
        draft: 1 as never,
        landed: 2,
        reverted: 0,
        displaced: [],
        openRefusals: [],
        unknownCalls: [],
      },
      0,
      "tracked",
    );
    expect(card.rows).toEqual({ added: 2, deleted: 0 });
    expect(card.columns).toEqual({ added: 0, deleted: 1 });
    const direct = applied(
      s,
      [
        {
          op: "delete_blocks",
          targets: [{ anchor: rowsOf(s)[2]?.grid[1]?.anchor ?? ("" as never), expect: "C2" }],
        },
      ],
      "direct",
    );
    const ledger = {
      draft: 1 as never,
      landed: 1,
      reverted: 0,
      displaced: [],
      openRefusals: [],
      unknownCalls: [],
    };
    expect(buildChangeCard(s, direct.next, "t.docx", ledger, 0, "direct").columns).toEqual({
      added: 0,
      deleted: 1,
    });
  });
});
