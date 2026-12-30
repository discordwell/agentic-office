// What the card of a proposal says of table ops: the rows and columns the turn added and deleted.
import type { DocState } from "@agentic-office/contracts";
import { describe, expect, test } from "vitest";
import { buildChangeCard } from "../card/index.ts";
import { p, r } from "../wml/docx.fixture.ts";
import { applied, open } from "./ops.fixture.ts";
import { rowsOf, tbl, tc, tr } from "./tables.fixture.ts";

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

describe("table ops in history", () => {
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
