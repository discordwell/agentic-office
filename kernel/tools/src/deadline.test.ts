// Every Deadline exceeds the sum of the deadlines beneath it.
import { describe, expect, it } from "vitest";
import { TIMEOUTS } from "./deadline.ts";

describe("deadlines nest", () => {
  it("each outlasts everything it waits on", () => {
    for (const d of Object.values(TIMEOUTS)) {
      expect(d.ms, d.name).toBeGreaterThan(d.over.reduce((sum, child) => sum + child.ms, 0));
      for (const child of d.over) expect(Object.values(TIMEOUTS), d.name).toContain(child);
    }
  });
});
