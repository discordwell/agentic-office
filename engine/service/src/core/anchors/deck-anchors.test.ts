// A deck's anchors: inheritance over seeded batches, and the rules a drawn batch rarely reaches.
import type {
  AnchorId,
  AnchorMap,
  DeckAnchorEntry,
  DraftRev,
  OpId,
  SlideKey,
} from "@agentic-office/types";
import { describe, expect, it } from "vitest";
import { AnchorMapMismatch } from "./bind.ts";
import { deckInheritCases, deckInheritProblems } from "./deck-inherit.fixture.ts";
import { inheritDeckAnchors } from "./deck-inherit.ts";

const S = 256 as SlideKey;
const e = (
  anchor: string,
  kind: DeckAnchorEntry["kind"],
  path: readonly number[],
): DeckAnchorEntry => ({
  format: "pptx",
  anchor: anchor as AnchorId,
  kind,
  slide: S,
  path,
});
const MAP: AnchorMap<DeckAnchorEntry> = {
  entries: [
    e("s", "slide", []),
    e("b", "piece", [0]),
    e("g", "bullet_group", [0, 0]),
    e("p0", "paragraph", [0, 0]),
    e("p1", "paragraph", [0, 1]),
    e("n", "notes", [-1]),
  ],
  retired: [],
};
const op = 1 as OpId;
const none = { moved: [], made: [], slides: [], removed: [] };

describe("deck anchors", () => {
  it.for(deckInheritCases(300, 41))("drawn batch %i inherits as the model does", ([, c]) => {
    expect(deckInheritProblems(c)).toEqual([]);
  });

  it("a group whose paragraph is deleted rides on the next one", () => {
    const out = inheritDeckAnchors(
      MAP,
      { ...none, removed: [{ op, anchor: "p0" as AnchorId }] },
      1 as DraftRev,
    );
    expect(
      out.entries
        .filter((x) => x.kind !== "slide" && x.kind !== "notes")
        .map((x) => `${x.anchor} ${x.path.join(".")}`),
    ).toEqual(["b 0", "p1 0.0", "g 0.0"]);
  });

  it("a group after a lead-in line, its paragraph deleted, rides on the next one", () => {
    const map: AnchorMap<DeckAnchorEntry> = {
      entries: [
        e("s", "slide", []),
        e("b", "piece", [0]),
        e("lead", "paragraph", [0, 0]),
        e("g", "bullet_group", [0, 1]),
        e("p1", "paragraph", [0, 1]),
        e("p2", "paragraph", [0, 2]),
        e("n", "notes", [-1]),
      ],
      retired: [],
    };
    const out = inheritDeckAnchors(
      map,
      { ...none, removed: [{ op, anchor: "p1" as AnchorId }] },
      1 as DraftRev,
    );
    expect(
      out.entries
        .filter((x) => x.kind !== "slide" && x.kind !== "notes")
        .map((x) => `${x.anchor} ${x.path.join(".")}`)
        .sort(),
    ).toEqual(["b 0", "g 0.1", "lead 0.0", "p2 0.1"]);
  });

  it("a batch that names an anchor the map lacks is a core fault", () => {
    const edits = {
      ...none,
      moved: [{ op, anchor: "zz" as AnchorId, to: { after: "p0" as AnchorId } }],
    };
    expect(() => inheritDeckAnchors(MAP, edits, 1 as DraftRev)).toThrow(AnchorMapMismatch);
  });
});
