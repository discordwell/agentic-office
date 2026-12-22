// What a shape fills of its box: presets by their definitions, freeforms by their own paths, turned as their boxes are,
// and where two of them meet.
import { describe, expect, test } from "vitest";
import type { Box } from "@agentic-office/types";
import { box, emu, latin, NO_INSETS, oneSlide, para } from "./fit.fixture.ts";
import { boundsIn, drawnTogether } from "./outline.ts";
import { drawsAt, fitSlide, packMetrics, type Drawn } from "./index.ts";

const FILL = '<a:solidFill><a:srgbClr val="14304A"/></a:solidFill>';
const preset = (prst: string, av = ""): string => `<a:prstGeom prst="${prst}"><a:avLst>${av}</a:avLst></a:prstGeom>`;
const at = (x: number, y: number, w: number, h: number): Box => ({ x: emu(x), y: emu(y), w: emu(w), h: emu(h) }) as Box;

/** What a filled shape 4 in wide and 2 in high at 1, 1 draws. */
function drawn(geom: string, xfrmAttrs = ""): Drawn | null {
  const { deck, slide } = oneSlide(box({ id: 2, at: [emu(1), emu(1), emu(4), emu(2)], geom, xfrmAttrs, spPr: FILL, shape: true, paras: "<a:p/>" }));
  return fitSlide(deck, slide, packMetrics()).pieces[0]?.drawn() ?? null;
}
/** Whether it draws at each point, in inches from its box's top left. */
const has = (d: Drawn | null, ...points: readonly (readonly [number, number])[]): boolean[] =>
  points.map(([x, y]) => d !== null && drawsAt(d, emu(1 + x), emu(1 + y)));

const freeform = (path: string, guides = ""): string =>
  `<a:custGeom><a:avLst/><a:gdLst>${guides}</a:gdLst><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst>${path}</a:pathLst></a:custGeom>`;
const pt = (x: number | string, y: number | string): string => `<a:pt x="${x}" y="${y}"/>`;

describe("what a shape fills", () => {
  test("a rectangle fills its box, and a turned one its sides", () => {
    expect(drawn(preset("rect"))).toBeNull();
    expect(has(drawn(preset("rect"), ' rot="2700000"'), [2, 1], [-0.1, -1.1], [0.9, -0.1])).toEqual([true, false, true]);
  });

  test.each([
    ["ellipse", "", [true, false, false, false]],
    ["triangle", "", [true, false, true, false]],
    ["donut", "", [false, false, false, false]],
    ["rtTriangle", "", [true, true, true, false]],
    ["pie", '<a:gd name="adj1" fmla="val 0"/><a:gd name="adj2" fmla="val 10800000"/>', [true, false, false, false]],
  ])("a preset %s by its definition", (name, av, holds) => {
    // Just under the middle, then near the corners: top left, bottom left, top right.
    expect(has(drawn(preset(name, av)), [2, 1.05], [0.1, 0.1], [0.12, 1.95], [3.9, 0.1])).toEqual(holds);
  });

  test("a preset's adjusts move its outline", () => {
    const [blunt, sharp] = [10_000, 90_000].map((v) => drawn(preset("homePlate", `<a:gd name="adj" fmla="val ${v}"/>`)));
    expect([has(blunt ?? null, [3.6, 0.1]), has(sharp ?? null, [3.6, 0.1])]).toEqual([[true], [false]]);
  });

  test("a freeform by its own paths, scaled to its box, less one that fills nothing", () => {
    const steps = `<a:moveTo>${pt(0, 0)}</a:moveTo><a:lnTo>${pt("half", 0)}</a:lnTo><a:cubicBezTo>${pt(50, 50)}${pt(50, 50)}${pt(0, 100)}</a:cubicBezTo><a:close/>`;
    const d = drawn(
      freeform(
        `<a:path w="100" h="100">${steps}</a:path><a:path w="100" h="100" fill="none"><a:moveTo>${pt(0, 0)}</a:moveTo><a:lnTo>${pt(100, 0)}</a:lnTo><a:lnTo>${pt(100, 100)}</a:lnTo><a:close/></a:path>`,
        '<a:gd name="half" fmla="val 50"/>',
      ),
    );
    expect(has(d, [1, 0.5], [1.9, 1.5], [3.5, 0.2])).toEqual([true, false, false]);
  });

  test("a freeform's arc goes round from where the path stands", () => {
    // A quarter of a disc: from the middle up, round to the right, and back.
    const d = drawn(
      freeform(`<a:path w="400" h="200"><a:moveTo>${pt(0, 200)}</a:moveTo><a:lnTo>${pt(0, 0)}</a:lnTo><a:arcTo wR="400" hR="200" stAng="16200000" swAng="5400000"/><a:close/></a:path>`),
    );
    expect(has(d, [2.7, 0.7], [3.2, 0.3], [0.1, 0.1])).toEqual([true, false, true]);
  });
});

describe("where two shapes meet", () => {
  const triangle = (corner: string): Drawn | null => drawn(preset("rtTriangle"), corner);
  const whole = at(1, 1, 4, 2);

  test("two halves of a box do not, and one laid over the other does", () => {
    expect(drawnTogether(triangle(""), triangle(' rot="10800000"'), whole, 45_720)).toEqual([]);
    expect(drawnTogether(triangle(""), triangle(' flipH="1"'), whole, 45_720).length).toBeGreaterThan(0);
  });

  test("a shape meets words in a corner it does not fill by none, and in its middle by the part it covers", () => {
    const disc = drawn(preset("ellipse"));
    expect(disc === null ? null : boundsIn(disc, at(1, 1, 0.5, 0.2))).toBeNull();
    const part = disc === null ? null : boundsIn(disc, at(0, 1.8, 2, 0.4));
    expect({ x: (part?.x ?? 0) / emu(1), h: (part?.h ?? 0) / emu(1) }).toEqual({ x: expect.closeTo(1, 1), h: expect.closeTo(0.4, 2) });
  });

  test("words that run past a shape's outline are met there too", () => {
    // They start where the triangle's text area does, at x 2 y 2, and run 3 in on one line, past its side at x 4.1.
    const over = (words: string): number => {
      const { deck, slide } = oneSlide(
        box({ id: 2, at: [emu(1), emu(1), emu(4), emu(2)], geom: preset("triangle"), spPr: FILL, shape: true, bodyPr: `${NO_INSETS} wrap="none"`, paras: para([[words, 'sz="2000"', latin("Arial")]]) }) +
          box({ id: 3, at: [emu(4.4), emu(2), emu(1), emu(0.3)], spPr: FILL, shape: true, paras: "<a:p/>" }),
      );
      return fitSlide(deck, slide, packMetrics()).overlaps.length;
    };
    expect([over("Shoals of the outer bank"), over("")]).toEqual([1, 0]);
  });
});
