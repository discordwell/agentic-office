// The words of a page that some readers draw and others leave blank, or none draws: letters of an embedded font whose
// numbers the font's own list gives other glyphs, or none (core/pdf/face/agree.ts). The page's drawing shows them all
// the same, as the engine that draws it is one of the readers that find them. A typeface for code joins its signs, as
// != to one: the first are empty glyphs and the last draws the whole, back over their places.
import type { ObjRef } from "@agentic-office/types";
import { point, walkContent, type Show } from "../content/walk.ts";
import { agreedOn, type Agreed, type Fault } from "../face/index.ts";
import type { DrawFont } from "../fill/fonts.ts";
import { refOf, type ObjectDoc } from "../objects/index.ts";
import type { PageNode } from "../read/index.ts";
import { contentStreams } from "../read/pages.ts";
import { unseen } from "./page.ts";

/** Words of one font on a page with one fault. */
export interface Unshown {
  readonly font: string;
  readonly fault: Fault;
  /** Each piece of text drawn with such a letter in it, as it reads, once. */
  readonly words: readonly string[];
}

/** A stretch along a line of the page, from one place to another. */
interface Stretch {
  readonly from: ReturnType<typeof point>;
  readonly to: ReturnType<typeof point>;
}
/** A piece of text with letters that are not drawn as they read, and the places of those without a shape. */
interface Piece {
  readonly font: string;
  readonly fault: Fault;
  readonly text: string;
  readonly empty: readonly Stretch[];
}

/** No sign of its own, as the place where a long word may break. */
const NO_SIGN = /^[\s\p{Default_Ignorable_Code_Point}]*$/u;
/** A sign that only its own typeface knows, as a bullet is: a box may be what it shows by design. */
const OWN_SIGN = /^[\uE000-\uF8FF]$/u;
/** Ink that reaches further than this over the letters beside its own, in thousandths of its size, is a joined sign's. */
const JOINED = 200;
/** The share of a letter's place that a joined sign's ink takes at least: ≥ drawn for >= stands in the middle of the two. */
const PART = 0.25;

/** The stretch from `a` to `b` along a show operator's line, in text space. */
const stretch = (s: Show, a: number, b: number): Stretch => ({ from: point(s.start, a, s.state.rise), to: point(s.start, b, s.state.rise) });

/** Whether ink reaches over a good part of a letter's place, on the same line. */
function over({ from, to }: Stretch, place: Stretch): boolean {
  const [dx, dy] = [to.x - from.x, to.y - from.y];
  const length = Math.hypot(dx, dy);
  const along = (p: Stretch["from"]): number => ((p.x - from.x) * dx + (p.y - from.y) * dy) / length;
  const off = Math.abs((place.from.x - from.x) * dy - (place.from.y - from.y) * dx) / length;
  const ends = [along(place.from), along(place.to)];
  const [a, b] = [Math.min(...ends), Math.max(...ends)];
  return off < 1 && Math.min(b, length) - Math.max(a, 0) > PART * (b - a);
}

/** What finds such words on the pages of one file, each font's glyphs read once. */
export function unshownIn(doc: ObjectDoc): (page: PageNode) => Unshown[] {
  const fonts = new Map<ObjRef, Agreed>();
  const agreedFor = (font: DrawFont): Agreed => {
    const ref = refOf(font.entry);
    const had = ref === null ? undefined : fonts.get(ref);
    const now = had ?? agreedOn(doc, font);
    if (ref !== null) fonts.set(ref, now);
    return now;
  };
  return (page) => {
    const pieces: Piece[] = [];
    const joined: Stretch[] = [];
    const show = (s: Show): void => {
      const { font, size, scale } = s.state;
      if (font === null || !font.twoByte || unseen(s)) return;
      const agreed = agreedFor(font);
      const letters = s.glyphs.map((g) => {
        const ink = agreed.ink(g.code);
        const thousandth = (size * scale) / 1000;
        if (ink !== null && (ink[0] < -JOINED || ink[1] * thousandth > g.w + JOINED * thousandth))
          joined.push(stretch(s, g.x + ink[0] * thousandth, g.x + ink[1] * thousandth));
        return { g, ch: font.char(g.code) ?? "", fault: agreed.fault(g.code) };
      });
      const odd = letters.filter((l) => l.fault !== null && !NO_SIGN.test(l.ch) && !(l.fault === "boxed" && OWN_SIGN.test(l.ch)));
      const name = font.baseFont.replace(/^[A-Z]{6}\+/u, "");
      const text = letters.map((l) => l.ch).join("").trim();
      const empty = odd.flatMap(({ g, fault }) => (fault === "empty" ? [stretch(s, g.x, g.x + g.w)] : []));
      const fault = odd.find((l) => l.fault !== "empty")?.fault ?? odd[0]?.fault;
      if (fault != null) pieces.push({ font: name, fault, text, empty });
    };
    walkContent(doc, contentStreams(doc, page).map((s) => doc.decoded(s)), page.resources, {
      paint: () => undefined,
      enters: () => true,
      mark: () => undefined,
      show,
    });
    const told = pieces.filter((p) => p.fault !== "empty" || p.empty.some((e) => !joined.some((j) => over(j, e))));
    return [...Map.groupBy(told, (p) => `${p.font} ${p.fault}`).values()].flatMap((of) =>
      of.slice(0, 1).map(({ font, fault }) => ({ font, fault, words: [...new Set(of.map((p) => p.text))] })),
    );
  };
}
