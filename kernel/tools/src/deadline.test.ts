// Every Deadline exceeds the sum of the deadlines beneath it.
import { describe, expect, it } from "vitest";
import { TIMEOUTS } from "./deadline.ts";

describe("deadlines nest", () => {
  it.each(Object.values(TIMEOUTS))("$name outlasts everything it waits on", (d) => {
    const beneath = d.over.reduce((sum, child) => sum + child.ms, 0);
    expect(d.ms).toBeGreaterThan(beneath);
    for (const child of d.over) expect(Object.values(TIMEOUTS)).toContain(child);
  });
});
