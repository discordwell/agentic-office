// The picture of a new deck's title and section slides stands clear of their words: whatever picture deck.md's `look:`
// line names, no shape of it reaches into the boxes the title, the line over it and the line under it are written in.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { layoutNamed, newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

type Point = readonly [number, number];
interface Box {
  readonly name: string;
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
  readonly xml: string;
}

/** The shapes of a layout with their boxes, in inches. */
const boxes = (xml: string): Box[] =>
  [...xml.matchAll(/<p:sp>.*?<\/p:sp>/gsu)].flatMap(([sp]) => {
    const at = /<a:off x="(-?\d+)" y="(-?\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"/u.exec(sp);
    const [x = 0, y = 0, w = 0, h = 0] = (at ?? []).slice(1).map((v) => Number(v) / 914_400);
    return at === null ? [] : [{ name: / name="([^"]*)"/u.exec(sp)?.[1] ?? "", x, y, w, h, xml: sp }];
  });

/** Points along a shape's outline: its own path where it has one, else its box, which holds it. */
function outline(s: Box): Point[] {
  const size = /<a:path w="(\d+)" h="(\d+)"/u.exec(s.xml);
  const [pw, ph] = size === null ? [1, 1] : [Number(size[1]), Number(size[2])];
  const drawn: Point[][] = [...s.xml.matchAll(/<a:(?:moveTo|lnTo|cubicBezTo)>(.*?)<\/a:/gsu)].map(([, inner = ""]) =>
    [...inner.matchAll(/<a:pt x="(\d+)" y="(\d+)"/gu)].map((m): Point => [Number(m[1]) / pw, Number(m[2]) / ph]),
  );
  const steps: Point[][] = size === null ? [[[0, 0]], [[1, 0]], [[1, 1]], [[0, 1]], [[0, 0]]] : drawn;
  const out: Point[] = [];
  let from: Point = steps[0]?.[0] ?? [0, 0];
  for (const step of steps) {
    const to = step.at(-1) ?? from;
    const [a, b] = step.length === 3 ? [step[0] ?? from, step[1] ?? to] : [from, to];
    for (let i = 0; i <= 200; i++) {
      const t = i / 200;
      const on = (k: 0 | 1): number =>
        step.length === 3
          ? (1 - t) ** 3 * from[k] + 3 * (1 - t) ** 2 * t * a[k] + 3 * (1 - t) * t ** 2 * b[k] + t ** 3 * to[k]
          : from[k] + (to[k] - from[k]) * t;
      out.push([s.x + on(0) * s.w, s.y + on(1) * s.h]);
    }
    from = to;
  }
  return out;
}

const SLIDE = '# slide · layout "Title and Content"\ntitle: Seed list\ncontent:\n  • Beans under the south wall\n';

it.each(["tiles", "rings", "hills", "leaves", "columns", "dots", "peaks", "panel"])("draws %s clear of the words", async (picture) => {
  const { file } = await newDeck(SLIDE);
  const path = join(`${file}.ao`, "deck.md");
  writeFileSync(path, readFileSync(path, "utf8").replace(/^look: .*$/mu, `look: teal and coral · ${picture}`));
  const { exit } = await ao("save", file);
  expect(exit).toBe(0);
  for (const layout of ["Title Slide", "Section Header"]) {
    const all = boxes(layoutNamed(file, layout));
    const art = all.filter((s) => s.name.startsWith(`Cover ${picture}`));
    const words = all.filter((s) => /<p:ph type="(?:ctrTitle|title|subTitle|body)"/u.test(s.xml));
    expect([art.length > 0, words.length > 1]).toEqual([true, true]);
    const over = art.filter((s) =>
      outline(s).some(([x, y]) => words.some((b) => x > b.x && x < b.x + b.w && y > b.y && y < b.y + b.h)),
    );
    expect({ layout, over: over.map((s) => s.name) }).toEqual({ layout, over: [] });
  }
});
