// The letters that what is drawn after them hides, whole or in part. The list of a page's drawing gives the box each
// object takes, and neither its shape nor where a picture is see-through: a frame painted round a page's words takes the
// box of the whole page, and a signature with no ground of its own that of the line it is signed on. So the list names
// the letters that may be hidden, and the page is asked how much of each it still shows.
import type { EngineDoc, LetterUnder } from "@agentic-office/contracts";
import type { Rect } from "@agentic-office/types";
import { coversOn, cutsOn, dark, holds, invisible, type PageHiddenInput } from "./hidden.ts";
import { isAcross } from "./lines.ts";

/** The share of a letter from which a person makes it out, and the share from which nothing is missing of it. */
const SEEN = { some: 0.2, whole: 0.8 } as const;
/** The share of a letter's box that something drawn later takes from which the box no longer tells of the letter. */
const OVER = 0.02;
/** The share from which a text drawn on it is the letter printed again. */
const AGAIN = 0.7;

/** The share of a black box that a picture under it takes from which what the page shows there without the box is the picture. */
const PICTURED = 0.9;

/** The share of a letter's box that `by` takes. */
const share = (r: Rect, by: Rect): number =>
  (Math.max(0, Math.min(r.x1, by.x1) - Math.max(r.x0, by.x0)) * Math.max(0, Math.min(r.bottom, by.bottom) - Math.max(r.top, by.top))) /
  Math.max(1e-6, (r.x1 - r.x0) * (r.bottom - r.top));

/** Text the page draws whose letters the engine leaves out, as it does those that stand on like ones drawn before. */
function unlisted(p: PageHiddenInput): PageHiddenInput["objects"] {
  const listed = new Set(p.chars.map((c) => c.obj));
  return p.objects.filter((o) => o.kind === "text" && !listed.has(o.index));
}

interface Asked extends LetterUnder {
  readonly i: number;
  /** The object that hides it, or hides a part of it. */
  readonly by: number;
  readonly whole: boolean;
}

/** The letters of a page that no person sees for what is drawn over them, and those of which a part is hidden, by index. */
export async function lettersUnder(
  p: PageHiddenInput,
  engine: Pick<EngineDoc, "stillShown">,
): Promise<{ readonly covered: ReadonlySet<number>; readonly cut: ReadonlySet<number> }> {
  const [covers, cuts, twins] = [coversOn(p), cutsOn(p), unlisted(p)];
  const under = p.chars.flatMap((c, i): Asked[] => {
    const all = covers(c);
    const over = all.length > 0 ? all : cuts(c);
    const last = over.at(-1);
    return last === undefined ? [] : [{ i, rect: c.rect, obj: invisible(c) ? null : c.obj, over: over.map((o) => o.index), by: last.index, whole: all.length > 0, ...(isAcross(c) ? { pale: true as const } : {}) }];
  });
  // The same letter printed again on the box, which the engine lists once.
  const again = (a: Asked): boolean => a.whole && twins.some((o) => o.index > a.by && share(a.rect, o.rect) >= AGAIN);
  // A scan's letter with something drawn on the box after it: what the page shows there may be that.
  const drawnOn = (a: Asked): boolean =>
    a.obj === null &&
    (p.objects.some((o) => o.kind !== "text" && o.index > a.by && share(a.rect, o.rect) >= OVER) || p.chars.some((d) => d.obj > a.by && share(a.rect, d.rect) >= OVER));
  const hidden = under.filter((a) => !again(a));
  const asked = hidden.filter((a) => !drawnOn(a));
  // A page too slow to draw is told by its list alone.
  const shares = asked.length === 0 ? [] : ((await engine.stillShown?.(p.page - 1, asked.map(({ rect, obj, over, pale }) => ({ rect, obj, over, ...(pale === true ? { pale } : {}) }))).catch(() => null)) ?? []);
  const shown = new Map(asked.map((a, k) => [a, shares[k] ?? null] as const));
  // A blank or a small mark has no ink of its own to tell by: it goes with most of the letters under the same box. Where
  // none of them has any, as in a typeface that is not in the file, a picture may be see-through there: it is not said to hide them.
  const pictures = new Set(p.objects.flatMap((o) => (o.kind === "image" ? [o.index] : [])));
  const open = new Set(
    [...Map.groupBy(asked, (a) => a.by)].flatMap(([by, group]) => {
      const told = group.flatMap((a) => shown.get(a) ?? []);
      return told.length === 0 ? (pictures.has(by) ? [by] : []) : told.filter((s) => s >= SEEN.some).length * 2 >= told.length ? [by] : [];
    }),
  );
  const seen = (a: Asked): boolean => {
    const s = shown.get(a) ?? null;
    return s === null ? open.has(a.by) && !drawnOn(a) : s >= SEEN.some;
  };
  return {
    covered: new Set(hidden.flatMap((a) => (a.whole && !seen(a) ? [a.i] : []))),
    cut: new Set(hidden.flatMap((a) => (!a.whole && (shown.get(a) ?? 1) < SEEN.whole ? [a.i] : []))),
  };
}

/** Of each black box of a page, whether a picture under it still holds something there: the page without the box shows more than one even ground, and no typed letter is there. */
export async function pictureUnder(p: PageHiddenInput, boxes: readonly Rect[], engine: Pick<EngineDoc, "stillShown">): Promise<boolean[]> {
  const pictures = p.objects.filter((o) => o.kind === "image");
  const asked = boxes.map((rect) => {
    const over = p.objects.filter((o) => o.kind === "path" && o.opaque && dark(o.fill) && holds(rect, o.rect)).map((o) => o.index);
    const first = Math.min(...over);
    const typed = p.chars.some((c) => c.obj < first && !invisible(c) && c.ch.trim() !== "" && share(c.rect, rect) > OVER);
    return { rect, obj: null, over: !typed && pictures.some((o) => o.index < first && share(rect, o.rect) >= PICTURED) ? over : [] };
  });
  if (asked.every((a) => a.over.length === 0)) return boxes.map(() => false);
  const shares = (await engine.stillShown?.(p.page - 1, asked).catch(() => null)) ?? [];
  return asked.map((a, k) => a.over.length > 0 && (shares[k] ?? null) !== null);
}
