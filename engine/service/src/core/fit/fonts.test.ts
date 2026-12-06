// Pack 1's metrics source: which face draws a name and what the answer says about it.
import { describe, expect, test } from "vitest";
import { packMetrics } from "./index.ts";

const fonts = packMetrics();

describe("the metrics source", () => {
  test("a Microsoft face of pack 1 is drawn with its clone, same widths and same heights", () => {
    for (const [name, clone] of [
      ["Calibri", "Carlito"],
      ["Cambria", "Caladea"],
      ["Arial", "Liberation Sans"],
      ["Arial Narrow", "Liberation Sans Narrow"],
      ["Times New Roman", "Liberation Serif"],
      ["Courier New", "Liberation Mono"],
    ] as const) {
      const a = fonts.face(name, true, true, null);
      expect([name, a.status, a.drawnWith.replace(/\s+[\d.]+$/u, "")]).toEqual([
        name,
        "same_widths",
        clone,
      ]);
      expect([a.widthsEqual, a.heightsEqual]).toEqual([true, true]);
    }
  });

  test("a clone named by its own name is drawn exactly", () => {
    expect(fonts.face("Carlito", false, false, null).status).toBe("exact");
  });

  test("Calibri Light is drawn with Carlito, whose widths are not Calibri Light's", () => {
    const a = fonts.face("Calibri Light", false, false, null);
    expect(a.status).toBe("substitute");
    expect(a.drawnWith.startsWith("Carlito")).toBe(true);
    expect(a.widthsEqual).toBe(false);
  });

  test("a face pack 1 lacks takes the fallback of its class, a substitute", () => {
    const drawn = (name: string, family: "sans" | "serif" | "mono" | null = null): string =>
      fonts.face(name, false, false, family).drawnWith.replace(/\s+[\d.]+$/u, "");
    expect(drawn("Verdana")).toBe("Liberation Sans");
    expect(drawn("Constantia")).toBe("Liberation Serif");
    expect(drawn("Consolas")).toBe("Liberation Mono");
    expect(drawn("Made Up Grotesk", "serif")).toBe("Liberation Serif");
    expect(fonts.face("Verdana", false, false, null)).toMatchObject({
      status: "substitute",
      widthsEqual: false,
      heightsEqual: false,
    });
  });

  test("Courier New's clone draws every character it has at one width", () => {
    const m = fonts.face("Courier New", false, false, null).metrics;
    const widths = new Set<number>();
    for (let cp = 0x21; cp < 0x7f; cp++) widths.add(m.advance(cp) ?? -1);
    expect([...widths]).toHaveLength(1);
  });

  test("a character outside the measured blocks has no advance", () => {
    expect(fonts.face("Arial", false, false, null).metrics.advance(0x4e2d)).toBeNull();
  });

  test("the table names its hash", () => {
    expect(fonts.table).toMatch(/^[0-9a-f]{64}$/u);
  });
});
