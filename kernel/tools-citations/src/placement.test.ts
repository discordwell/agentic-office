// The handle placement mark: a tool's own text marks where each anchor's citable id goes, and a host writes its
// handle there. A mark that names no anchor of the result never reaches the model.
import { describe, expect, test } from "vitest";
import { placeHandles, placementMark } from "./index.ts";

describe("placeHandles", () => {
  test("writes each anchor's handle at its mark and says which anchors it placed", () => {
    const text = [`${placementMark(1)} (a) Standard.`, `${placementMark(0)} § 164.502`].join("\n");
    expect(placeHandles(text, ["S7", "S8"])).toEqual({
      text: "[S8] (a) Standard.\n[S7] § 164.502",
      placed: new Set([0, 1]),
    });
  });

  test("removes a mark whose index names no anchor of the result", () => {
    const placed = placeHandles(`see ${placementMark(4)}here`, ["S1"]);
    expect(placed).toEqual({ text: "see here", placed: new Set() });
  });

  test("leaves text that only looks like a mark", () => {
    const text = "[[anchor:01]] [[anchor:x]] [anchor:0] [[Anchor:0]]";
    expect(placeHandles(text, ["S1"]).text).toBe(text);
  });
});
