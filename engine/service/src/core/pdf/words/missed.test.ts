import { expect, test } from "vitest";
import { missesNone, newlyMissed } from "./missed.ts";

const page = (first: string, text = first, blank = "") => ({ first, second: { text, blank } });

test("two readers of a page read alike but for order, blanks and one sign for two letters", () => {
  for (const same of [page("fine day 18", "18 \uFB01neday"), page("18 pounds", "18 pounds18 pounds"), page("18 pounds", "18 pounds", " \u200B")]) expect(missesNone(same)).toBe(true);
});

test("a letter that a change left blank or that is no longer read is named, and one that was so before is not", () => {
  expect(newlyMissed(page("18"), page("19", "19", "9"))).toEqual({ blank: "9", other: "" });
  expect(newlyMissed(page("18"), page("199", "1zz"))).toEqual({ blank: "", other: "9" });
  expect(newlyMissed(page("a18", "a18", "a"), page("a19", "a19", "a"))).toBeNull();
  expect(newlyMissed(page("18", "1z"), page("19", "1y"))).toBeNull();
});
