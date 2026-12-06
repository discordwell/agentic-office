// Seeded mints never collide and pass their check, a replay mints the same anchors, and untouched blocks keep
// their anchors across any batch. The check character's own tests are in @agentic-office/types.
import type { OpEffect } from "@agentic-office/contracts";
import type { AnchorId, DraftRev, Entropy, OpId } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { entropy, random } from "../wml/seeded.fixture.ts";
import { AnchorMapMismatch, anchorFate, drawAnchor, inheritAnchors } from "./index.ts";
import { drawProblems, inheritProblems, opMintProblems, randomMap } from "./p13.fixture.ts";

describe("anchor mints and inheritance", () => {
  test("seeded mints never collide and each passes its check", () => {
    expect(drawProblems(10_000)).toEqual([]);
  });

  test("operation mints never collide, pass their check, and a replay mints the same", () => {
    expect(opMintProblems(10_000)).toEqual([]);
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

  test("blocks inserted at the start of the body all get anchors, in order", () => {
    const map = randomMap(random(6), entropy(6));
    const at = (anchor: string, afterAnchor: AnchorId | null) => ({
      op: 2 as OpId,
      anchor: anchor as AnchorId,
      afterAnchor,
      text: "",
    });
    const effect: OpEffect = {
      changed: [],
      inserted: [at("nnnnn0", null), at("nnnnn1", null)],
      deleted: [],
      revisions: [],
      comments: [],
      formatted: [],
      constructs: [],
      parts: [],
    };
    const out = inheritAnchors(map, effect, 1 as DraftRev);
    const path = (a: string) => out.entries.find((e) => e.anchor === a)?.path;
    expect([path("nnnnn0"), path("nnnnn1")]).toEqual([[0], [1]]);
  });

  test("a source that repeats is a fault, not an endless loop", () => {
    const stuck: Entropy = { bytes: (n) => new Uint8Array(n) };
    const issued = new Set([drawAnchor(stuck, new Set())]);
    expect(() => drawAnchor(stuck, issued)).toThrow(/repeats/);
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
