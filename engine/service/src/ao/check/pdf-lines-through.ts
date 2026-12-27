// Lines a change drew on a PDF's page straight through words: the leaders of notes set apart from what they speak of, one
// through the words of another, or through the page's own. A line through old words that leads from no note may strike them
// out.
import type { ObjRef } from "@agentic-office/types";
import { point, walkContent } from "../../core/pdf/content/walk.ts";
import { contentStreams } from "../../core/pdf/read/pages.ts";
import { pageTree, toDisplayPoint, type PageModel, type PageNode, type TextLine } from "../../core/pdf/read/index.ts";
import type { ObjectDoc } from "../../core/pdf/objects/index.ts";
import { pagesNow, shownOf, type PdfRead } from "./pdf-things.ts";

interface Point {
  readonly x: number;
  readonly y: number;
}
interface Drawn {
  /** The segments of a line of at most two, in display space. */
  readonly line: readonly (readonly [Point, Point])[];
  /** The box a filled rectangle takes, which hides what was drawn before it. */
  readonly fill: { readonly x0: number; readonly top: number; readonly x1: number; readonly bottom: number } | null;
}

/** A letter's height over its baseline, as a share of its size. */
const CAPITAL = 0.7;
const FILLS = /(?:^|\s)(?:f|F|f\*|B|B\*|b|b\*)\s*$/u;

/** The lines and the filled boxes a page's content draws, in their order. */
function drawnOn(doc: ObjectDoc, page: PageNode): Drawn[] {
  const data = contentStreams(doc, page).map((s) => doc.decoded(s));
  // A form may draw thousands of shapes: unpacked once and not for each.
  const forms = new Map<ObjRef, ReturnType<ObjectDoc["decoded"]>>();
  const bytesOf = (ref: ObjRef): ReturnType<ObjectDoc["decoded"]> => {
    const known = forms.get(ref) ?? doc.decoded(ref);
    forms.set(ref, known);
    return known;
  };
  const out: Drawn[] = [];
  walkContent(doc, data, page.resources, {
    show: () => undefined,
    mark: () => undefined,
    paint: () => undefined,
    enters: () => true,
    path: (p) => {
      const bytes = "stream" in p.in ? data[p.in.stream] : bytesOf(p.in.form.ref);
      if (!p.painted || !(bytes instanceof Uint8Array)) return;
      const ops = Buffer.from(bytes.subarray(p.at, p.end)).toString("latin1").trim();
      const shown = (x: number, y: number): Point => {
        const at = point(p.ctm, x, y);
        return toDisplayPoint(page, at.x, at.y);
      };
      if (FILLS.test(ops)) {
        const [a, b] = [toDisplayPoint(page, p.box[0], p.box[1]), toDisplayPoint(page, p.box[2], p.box[3])];
        out.push({ line: [], fill: { x0: Math.min(a.x, b.x), top: Math.min(a.y, b.y), x1: Math.max(a.x, b.x), bottom: Math.max(a.y, b.y) } });
        return;
      }
      const steps = [...ops.matchAll(/(-?[\d.]+)\s+(-?[\d.]+)\s+([ml])(?=\s|$)|(?:^|\s)(?:re|c|v|y)(?=\s|$)/gu)];
      if (steps.some((s) => s[3] === undefined) || steps.filter((s) => s[3] === "l").length > 2) return;
      let from: Point | null = null;
      const line: [Point, Point][] = [];
      for (const [, x, y, op] of steps) {
        const to = shown(Number(x), Number(y));
        if (op === "l" && from !== null) line.push([from, to]);
        from = to;
      }
      if (line.length > 0) out.push({ line, fill: null });
    },
  });
  return out;
}

/** The widest space between two words, as a share of their size: a wider one parts the cells of a table, and a rule may stand in it. */
const SPACE = 0.6;
/** The widest one that an upright line may stand in and run through words: in a wider one it is the rule between two narrow columns. */
const UPRIGHT = 0.4;
/** Whether a place along a line of words lies on a letter or between two near each other, no further apart than `space` of their size. */
function isAmid(x: number, { spans }: TextLine, space: number): boolean {
  const letters = spans.flatMap((s) => [...s.text].flatMap((c, k) => (c.trim() === "" ? [] : [{ x0: s.xs[2 * k] ?? 0, x1: s.xs[2 * k + 1] ?? 0, size: s.size }])));
  const before = letters.filter((c) => c.x0 < x).toSorted((a, b) => b.x1 - a.x1)[0];
  const after = letters.filter((c) => c.x1 > x).toSorted((a, b) => a.x0 - b.x0)[0];
  return before !== undefined && after !== undefined && after.x0 - before.x1 < space * before.size;
}

/** Where a segment crosses a line of words from over its letters to under them; null where it does not. */
function through([a, b]: readonly [Point, Point], l: TextLine): Point | null {
  const [top, base] = [l.base - CAPITAL * Math.max(...l.spans.map((s) => s.size)), l.base];
  if (Math.min(a.y, b.y) > top || Math.max(a.y, b.y) < base || a.y === b.y) return null;
  const xAt = (y: number): number => a.x + ((b.x - a.x) * (y - a.y)) / (b.y - a.y);
  return [top, base].every((y) => isAmid(xAt(y), l, a.x === b.x ? UPRIGHT : SPACE)) ? { x: xAt((top + base) / 2), y: (top + base) / 2 } : null;
}

const told = ([a, b]: readonly [Point, Point]): string => [a.x, a.y, b.x, b.y].map((n) => Math.round(n)).join(" ");

export interface Crossed {
  readonly page: PageModel;
  /** The new words a new line runs through. */
  readonly words: readonly string[];
  /** The words that stood there before which a new note's leader runs through. */
  readonly stood: readonly string[];
}

/** A leader begins this near the edge of its note's box, in points. */
const AT_EDGE = 2;

type Box = NonNullable<Drawn["fill"]>;
const inside = (p: Point, b: Box, by = 0): boolean => p.x > b.x0 - by && p.x < b.x1 + by && p.y > b.top - by && p.y < b.bottom + by;
const middle = ({ rect: r }: TextLine): Point => ({ x: (r.x0 + r.x1) / 2, y: (r.top + r.bottom) / 2 });

/** The pages of `now` with new lines through new words, or with a new note's leader through old ones, each with those words. */
export function linesThrough(was: PdfRead, now: PdfRead): Crossed[] {
  const olds = new Map([...pagesNow(was.model, now.model).to].map(([o, n]) => [n, o] as const));
  const [before, after] = [pageTree(was.doc), pageTree(now.doc)];
  return now.model.pages.flatMap((page, i): Crossed[] => {
    const old = olds.get(page);
    const had = new Set(old?.lines.map((l) => l.text));
    const fresh = page.lines.filter((l) => !l.invisible && !had.has(l.text));
    const [node, first] = [after[i], old === undefined ? undefined : before[was.model.pages.indexOf(old)]];
    if (node === undefined || first === undefined || fresh.length === 0) return [];
    const drawn = drawnOn(now.doc, node);
    const theirs = new Set(drawnOn(was.doc, first).flatMap((d) => d.line.map(told)));
    const news = drawn.flatMap(({ line }, k) => {
      const of = line.filter((s) => !theirs.has(told(s)));
      return of.length === 0 ? [] : [{ of, k }];
    });
    const notes = drawn.flatMap(({ fill }) => (fill !== null && fresh.some((l) => inside(middle(l), fill)) ? [fill] : []));
    /** From the edge of a new note's box to somewhere outside it. */
    const leads = (of: Drawn["line"]): boolean => {
      const ends = [of[0]?.[0], of.at(-1)?.[1]].filter((p) => p !== undefined);
      return notes.some((b) => ends.some((p) => inside(p, b, AT_EDGE)) && ends.some((p) => !inside(p, b, AT_EDGE)));
    };
    const hidden = (at: Point, k: number): boolean => drawn.slice(k + 1).some(({ fill }) => fill !== null && inside(at, fill));
    const crossed = (lines: readonly TextLine[], by: typeof news): string[] => {
      // A chart's dots, set as letters of a font of signs, are no words.
      const level = lines.filter((l) => l.dir === 0 && l.aslant !== true && /[\p{L}\p{N}]/u.test(shownOf(l)));
      const meets = (l: TextLine): boolean => by.some(({ of, k }) => of.some((s) => {
        const at = through(s, l);
        return at !== null && !hidden(at, k);
      }));
      return level.filter(meets).map((l) => l.text);
    };
    const words = crossed(fresh, news);
    const stood = crossed(page.lines.filter((l) => had.has(l.text)), news.filter(({ of }) => leads(of)));
    return words.length + stood.length === 0 ? [] : [{ page, words, stood }];
  });
}
