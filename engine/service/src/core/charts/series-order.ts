// A chart's series written in another order: each c:ser goes whole, with what the change writes inside it, so its
// look, its labels and its points' own colours go with it. The first series' place takes them all, in the new order.
import { elementRange } from "../xml/access.ts";
import { spliceXml, type XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";

/** Whether kept series (their old places) and new ones (null) stand as a chart writes them unasked: new ones last. */
export function asKept(from: readonly (number | null)[]): boolean {
  const places = from.map((f) => f ?? Number.MAX_SAFE_INTEGER);
  return places.every((p, i) => p >= (places[i - 1] ?? 0));
}

/**
 * `splices` with the series `was` written again as `now`: a kept series by its element, which takes the splices that
 * fall inside it, and a new one as its text. Splices outside the series stay as they are.
 */
export function inNewOrder(
  t: XmlTokens,
  was: readonly number[],
  now: readonly (number | string)[],
  splices: readonly XmlSplice[],
): XmlSplice[] {
  const places = was.map((el) => elementRange(t, el));
  // An insert at a series' very edge is the plot's own.
  const within = (s: XmlSplice, r: { from: number; to: number }): boolean => s.from > r.from && s.to < r.to;
  const whole = (el: number): string => {
    const r = elementRange(t, el);
    const inside = splices.filter((s) => within(s, r));
    return spliceXml(
      t.source.slice(r.from, r.to),
      inside.map((s) => ({ ...s, from: s.from - r.from, to: s.to - r.from })),
    );
  };
  const text = now.map((x) => (typeof x === "string" ? x : whole(x))).join("");
  return [
    ...splices.filter((s) => !places.some((r) => within(s, r))),
    ...places.map((r, i) => ({ ...r, text: i === 0 ? text : "" })),
  ];
}
