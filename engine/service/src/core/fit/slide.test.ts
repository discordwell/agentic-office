// A slide's fit: the autofit settings, overlap on text extents with its exclusions, and pieces off the slide.
import { describe, expect, test } from "vitest";
import { box, emu, latin, NO_INSETS, oneSlide, para } from "./fit.fixture.ts";
import { fitSlide, packMetrics } from "./index.ts";

const fonts = packMetrics();
const words = (t: string, size = 1800): string => para([[t, `sz="${size}"`, latin("Arial")]]);
const LONG = "a line of words that runs on and on across the box and down";

function fit(shapes: string) {
  const { deck, slide } = oneSlide(shapes);
  return fitSlide(deck, slide, fonts);
}

describe("autofit", () => {
  for (const anchor of ["t", "ctr", "b"] as const) {
    test(`a box set to follow its text keeps the edge anchored ${anchor}`, () => {
      const [x, y, w, h] = [emu(1), emu(2), emu(2), emu(0.3)];
      const f = fit(
        box({
          id: 2,
          at: [x, y, w, h],
          bodyPr: `anchor="${anchor}"`,
          bodyKids: "<a:spAutoFit/>",
          paras: words(LONG),
        }),
      );
      const body = f.bodies[0];
      if (body === undefined) throw new Error("no body");
      expect(body.autofit).toMatchObject({ grew: expect.any(Number) });
      expect(body.box.h).toBeGreaterThan(h);
      const edge = {
        t: body.box.y - y,
        b: body.box.y + body.box.h - (y + h),
        ctr: body.box.y + body.box.h / 2 - (y + h / 2),
      };
      expect(Math.abs(edge[anchor])).toBeLessThanOrEqual(1);
      expect(body.layout.status).toBe("fits");
    });
  }

  test("a shrink body keeps its stored scale and names the scale it needs", () => {
    const f = fit(
      box({
        id: 2,
        at: [0, 0, emu(2), emu(0.4)],
        bodyKids: '<a:normAutofit fontScale="90000"/>',
        paras: words(LONG),
      }),
    );
    const autofit = f.bodies[0]?.autofit;
    const needs =
      typeof autofit === "object" && "shrinkNeeds" in autofit ? autofit.shrinkNeeds : 100;
    expect(needs).toBeLessThan(90);
  });

  test("a box set to follow text it measures with a substitute is left as it is", () => {
    const text = para([[LONG, 'sz="1800"', latin("Verdana")]]);
    const f = fit(
      box({ id: 2, at: [0, 0, emu(2), emu(0.3)], bodyKids: "<a:spAutoFit/>", paras: text }),
    );
    expect(f.bodies[0]?.autofit).toBe("approximate_left");
    expect(f.bodies[0]?.box.h).toBe(emu(0.3));
  });
});

describe("overlap", () => {
  test("two text boxes whose lines cross are flagged, the front one named", () => {
    const f = fit(
      box({ id: 2, at: [0, 0, emu(4), emu(1)], paras: words("first box words") }) +
        box({ id: 3, at: [emu(0.5), 0, emu(4), emu(1)], paras: words("second box words") }),
    );
    expect(f.overlaps).toEqual([{ front: [1], back: [0], covers: false, approximate: false }]);
  });

  test("a box over another's empty lower half is not flagged", () => {
    const f = fit(
      box({
        id: 2,
        at: [0, 0, emu(6), emu(4)],
        bodyPr: NO_INSETS,
        paras: words("one line at the top"),
      }) + box({ id: 3, at: [emu(1), emu(2.5), emu(2), emu(1)], paras: words("callout") }),
    );
    expect(f.overlaps).toEqual([]);
  });

  test("a filled shape over text covers it", () => {
    const fill = '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>';
    const f = fit(
      box({ id: 2, at: [0, 0, emu(4), emu(1)], paras: words("words under a red box") }) +
        box({ id: 3, at: [0, 0, emu(2), emu(1)], spPr: fill, paras: "<a:p/>" }),
    );
    expect(f.overlaps).toEqual([{ front: [1], back: [0], covers: true, approximate: false }]);
  });

  test("an empty placeholder and a background are never flagged", () => {
    const fill = '<a:solidFill><a:srgbClr val="EEEEEE"/></a:solidFill>';
    const f = fit(
      box({ id: 2, at: [0, 0, emu(13.33), emu(7.5)], spPr: fill, shape: true, paras: "<a:p/>" }) +
        box({ id: 3, at: [emu(1), emu(1), emu(4), emu(1)], ph: 'type="title"', paras: "<a:p/>" }) +
        box({ id: 4, at: [emu(1), emu(1), emu(4), emu(1)], paras: words("text over both") }),
    );
    expect(f.overlaps).toEqual([]);
  });
});

describe("off-slide", () => {
  test("a box past an edge by more than 0.01 in names the side and the amount", () => {
    const f = fit(
      box({ id: 2, at: [emu(12), emu(1), emu(2), emu(1)], paras: words("past the right") }),
    );
    expect(f.offSlide).toEqual([
      { path: [0], sides: [{ side: "right", by: emu(12) + emu(2) - 12_192_000 }], wholly: false },
    ]);
    expect(
      fit(box({ id: 2, at: [emu(11.32), 0, emu(2), emu(1)], paras: words("x") })).offSlide,
    ).toEqual([]);
  });
});

test("a slide number takes the room of the number, whatever words a program stored in its field", () => {
  const field = (stored: string): string => `<a:p><a:fld id="{02DFE686-1B44-4F52-AF25-41F70B597F4C}" type="slidenum"><a:rPr lang="en-CA" sz="1800"/><a:t>${stored}</a:t></a:fld></a:p>`;
  const lines = (stored: string) => fit(box({ id: 2, at: [emu(1), emu(2), emu(0.6), emu(0.4)], paras: field(stored) })).bodies[0]?.layout.counts;
  expect(lines("&lt;number&gt;")).toEqual(lines("1"));
});
