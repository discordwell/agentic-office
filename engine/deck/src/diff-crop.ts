// What is cut off a picture's image, `crop left 10% bottom 12.5%` in parts of a hundred of it: set on its line where it
// is shown or typed on one that shows none. `crop to fill` cuts what overhangs its box, and `no crop` draws the image
// whole, fitted in the box. A line typed again without the fact keeps it.
import type { PieceNode } from "@agentic-office/service/ao/deck";
import { cropRead, cropWords } from "@agentic-office/service/core/pml";
import { change, q, type At, type Change, type Problem } from "./change.ts";

export const CROP: RegExp = /^(?:crop(?:ped)?\b|no crop$|uncropped$)/iu;
const FILL = /^crop(?:ped)?:? (?:to )?(?:fill|cover|the (?:frame|box))\b/iu;
const NONE = /^(?:no crop|uncropped|crop(?:ped)?:? (?:none|off))$/iu;

type Crop = NonNullable<ReturnType<typeof cropRead>>;

/** What a crop's fact asks; null where it is in no form a save writes. */
function cropAsked(fact: string): Crop | "fill" | "none" | null {
  if (NONE.test(fact)) return "none";
  return FILL.test(fact) ? "fill" : cropRead(fact.replace(/^crop(?:ped)?:? ?/iu, ""));
}

const cropOn = (p: PieceNode): string | undefined => p.facts.find((f) => CROP.test(f));

/** A crop as deck.picture takes it, in parts of a hundred. */
const sent = (c: Crop): Record<string, number> => ({ left: c.l / 1000, top: c.t / 1000, right: c.r / 1000, bottom: c.b / 1000 });

const badCrop = (fact: string): string =>
  `${q(fact)} is no crop a save writes: write how much of the image is cut off at each side, as \`crop left 10% right 5%\`, less than all of it, or \`crop to fill\`, which cuts what overhangs the picture's box`;

/** Whether a picture's line has another crop than it had, so that its box is taken as the line has it. */
export const cropGiven = (base: PieceNode, now: PieceNode): boolean => {
  const is = cropOn(now);
  return is !== undefined && is !== cropOn(base);
};

/** How a new image is drawn in its picture's box, as the line's own crop asks; null where the line gives no other crop. */
export function cropOfNew(base: PieceNode, now: PieceNode): Record<string, unknown> | null {
  const asked = cropGiven(base, now) ? cropAsked(cropOn(now) ?? "") : null;
  if (asked === null) return null;
  return typeof asked === "string" ? { fit: asked === "none" ? "fit" : asked } : { crop: sent(asked) };
}

/** The change of a crop on a picture's line; none beside a new image, which takes it (`anew`). */
export function cropChanges(
  at: At,
  t: { readonly anchor: string; readonly expect: string; readonly slide: string },
  base: PieceNode,
  now: PieceNode,
  problems: Problem[],
  anew: boolean,
): Change[] {
  const is = cropOn(now);
  if (is === undefined || !cropGiven(base, now)) return [];
  const asked = cropAsked(is);
  if (asked === null) {
    problems.push({ at, why: badCrop(is) });
    return [];
  }
  if (anew) return [];
  const target = { anchor: t.anchor, expect: t.expect };
  const made = (what: string, set: Record<string, unknown>): Change[] => [
    change(at, `{${t.anchor}} ${what}`, "deck.picture", { ...target, ...set }, [t.anchor], t.slide),
  ];
  if (asked === "fill") return made("cropped to fill its box", { aspect: "fill" });
  if (asked === "none") return made("drawn whole, with no crop", { aspect: "fit" });
  return made(`cropped: ${cropWords(asked)?.replace(/^crop /u, "") ?? "nothing cut off"}`, { crop: sent(asked) });
}

/** The crop a new picture's line asks, as deck.picture's `add` takes it; `why` where it is in no form a save writes. */
export function newCrop(p: PieceNode): { readonly crop?: Record<string, number> | "fill" } | { readonly why: string } {
  const is = cropOn(p);
  const asked = is === undefined ? "none" : cropAsked(is);
  if (asked === null) return { why: badCrop(is ?? "") };
  return asked === "none" ? {} : { crop: asked === "fill" ? asked : sent(asked) };
}

/** The crop a change sets, as the picture's line then shows it; null for any other change and for one that cuts nothing. */
export function cropSet(c: Change): string | null {
  const { crop } = c.op;
  if (c.tool !== "deck.picture" || typeof crop !== "object" || crop === null || "image" in c.op) return null;
  const of = (side: string): number => Math.round(Number(Object.entries(crop).find(([k]) => k === side)?.[1] ?? 0) * 1000);
  return cropWords({ l: of("left"), t: of("top"), r: of("right"), b: of("bottom") });
}
