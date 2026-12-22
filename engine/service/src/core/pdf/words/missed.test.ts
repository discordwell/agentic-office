import { describe, expect, it } from "vitest";
import { missesNone, newlyMissed } from "./missed.ts";

const page = (first: string, text = first, blank = "") => ({ first, second: { text, blank } });

describe("a page two readers read", () => {
  it("is alike where they differ in order, blanks, one sign for two letters, and a line's hyphen", () => {
    expect(missesNone(page("fine day-\u0002 18", "18 -- \uFB01neday"))).toBe(true);
    expect(missesNone(page("18 pounds", "18 pounds18 pounds"))).toBe(true);
    expect(missesNone(page("18 pounds", "18 pounds", " \u200B"))).toBe(true);
  });

  it("names a letter left blank more often than before the change, and one no longer read", () => {
    expect(newlyMissed(page("18"), page("19", "19", "9"))).toEqual({ blank: "9", other: "" });
    expect(newlyMissed(page("18"), page("199", "1zz"))).toEqual({ blank: "", other: "9" });
    expect(newlyMissed(page("18"), page("19", "1", "1"))).toEqual({ blank: "1", other: "9" });
  });

  it("says nothing of what was so before", () => {
    expect(newlyMissed(page("a18", "a18", "a"), page("a19", "a19", "a"))).toBeNull();
    expect(newlyMissed(page("18", "1z"), page("19", "1y"))).toBeNull();
  });
});
