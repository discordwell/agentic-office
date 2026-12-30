// Seeded mints never collide and pass their check, a replay mints the same anchors, and untouched blocks keep
// their anchors across any batch. The check character's own tests are in @agentic-office/types.
import type { OpEffect } from "@agentic-office/contracts";
import type { AnchorId, DraftRev, OpId } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { entropy, random } from "../wml/seeded.fixture.ts";
import { AnchorMapMismatch, anchorFate, inheritAnchors } from "./index.ts";
import { drawProblems, inheritProblems, opMintProblems, randomMap } from "./p13.fixture.ts";

describe("anchor mints and inheritance", () => {
  test("mints never collide, each passes its check, and those of an operation come out the same again", () => {
    expect([...drawProblems(10_000), ...opMintProblems(10_000)]).toEqual([]);
  });

  test("untouched blocks keep their anchors across any batch, inserted ones land in order, and paths stay a tree", () => {
    expect(inheritProblems(100)).toEqual([]);
  });

  test("an insert after a block the map does not hold is a core fault, not a silent move", () => {
    const map = randomMap(random(5), entropy(5));
    const effect: OpEffect = {
      changed: [],
      inserted: [
        {
          op: 2 as OpId,
          anchor: "nnnnn0" as AnchorId,
          afterAnchor: "zzzzz0" as AnchorId,
          text: "",
        },
      ],
      deleted: [],
      revisions: [],
      comments: [],
      formatted: [],
      constructs: [],
      parts: [],
    };
    expect(() => inheritAnchors(map, effect, 1 as DraftRev)).toThrow(AnchorMapMismatch);
  });

  test("an anchor's fate says live, another document's, or the nearest ones issued", () => {
    const map = randomMap(random(3), entropy(3));
    const other = randomMap(random(4), entropy(4));
    const a = map.entries[0]?.anchor ?? ("" as AnchorId);
    const b = other.entries[0]?.anchor ?? ("" as AnchorId);
    const typo = `${a.slice(0, 5)}${a[5] === "0" ? "1" : "0"}`;
    const fate = anchorFate(typo, map, new Map());
    expect([
      anchorFate(`{${a}}`, map, new Map()),
      anchorFate(b, map, new Map([["Other.docx", other]])),
      fate.fate === "never_issued" && fate.nearest.includes(a),
    ]).toEqual([{ fate: "live" }, { fate: "other_document", doc: "Other.docx" }, true]);
  });
});
