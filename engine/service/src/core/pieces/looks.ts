// The look a class compares: face, size, bold, italic and colour from the runs, and alignment and bullet from the
// paragraph. A member's value for a run property is the one most of its characters show; a value its table style
// left not computed is absent. A declared look is core/pml's declaredRun and declaredPara of a member, from its
// layout placeholder or from its master; nothing here walks the chain again.
import type { ColorRef, FontRef } from "@agentic-office/contracts";
import {
  declaredPara,
  declaredRun,
  effectivePara,
  effectiveRun,
  onceForSlide,
  type DeclaredFrom,
  type DeckModel,
  type EffectiveRun,
  type ParaProps,
  type ParagraphModel,
  type SlideModel,
  type TextAt,
} from "../pml/index.ts";

export interface Look {
  /** The face as drawn: a theme font resolved through the theme. */
  readonly face?: string;
  readonly sizePt?: number;
  readonly bold?: boolean;
  readonly italic?: boolean;
  /** ref as written, modifiers left out of the comparison; rgb as drawn. */
  readonly color?: { readonly ref: ColorRef | null; readonly rgb: string };
  /** "l", "ctr", "r", "just", "dist". */
  readonly align?: string;
  /** "char:•", "auto:arabicPeriod", "picture" or "none". */
  readonly bullet?: string;
}
export type LookProp = keyof Look;
export const LOOK_PROPS: readonly LookProp[] = [
  "face",
  "sizePt",
  "bold",
  "italic",
  "color",
  "align",
  "bullet",
];

export function bulletKey(b: NonNullable<ParaProps["bullet"]>): string {
  if (b.kind === "char") return `char:${b.char}`;
  if (b.kind === "auto") return `auto:${b.scheme}`;
  return b.kind;
}

/** The value a property compares by: a colour by its reference, else its hex. */
export function valueKey(prop: LookProp, look: Look): string | null {
  if (prop === "color") return look.color === undefined ? null : (look.color.ref ?? look.color.rgb);
  if (prop === "face") return look.face?.toLowerCase() ?? null;
  const v = look[prop];
  return v === undefined ? null : String(v);
}

/** The value most characters of the paragraph show, or undefined when none carries one. */
function byCharacters<T>(
  runs: readonly { readonly weight: number; readonly look: EffectiveRun }[],
  pick: (r: EffectiveRun) => T | undefined,
  key: (v: T) => string,
): T | undefined {
  const tally = new Map<string, { value: T; weight: number }>();
  for (const r of runs) {
    const v = pick(r.look);
    if (v === undefined) continue;
    const k = key(v);
    const t = tally.get(k) ?? { value: v, weight: 0 };
    tally.set(k, { value: t.value, weight: t.weight + r.weight });
  }
  let best: { value: T; weight: number } | undefined;
  for (const t of tally.values()) if (best === undefined || t.weight > best.weight) best = t;
  return best?.value;
}

/** What paragraph `p` of the body at `at` shows, as the class compares it. */
export function memberLook(
  deck: DeckModel,
  slide: SlideModel,
  at: TextAt,
  p: number,
  para: ParagraphModel,
): Look {
  return onceForSlide(deck, slide, `look ${JSON.stringify([at, p])}`, () => lookOf(deck, slide, at, p, para));
}

function lookOf(deck: DeckModel, slide: SlideModel, at: TextAt, p: number, para: ParagraphModel): Look {
  const runs = para.runs.flatMap((r, i) =>
    (r.kind === "text" || r.kind === "field") && r.text.length > 0
      ? [{ weight: r.text.length, look: effectiveRun(deck, slide, at, p, i) }]
      : [],
  );
  const shown = (k: "face" | "bold" | "italic" | "color") => (r: EffectiveRun) =>
    r.notComputed.includes(k) ? undefined : r;
  const face = byCharacters(
    runs,
    (r) => shown("face")(r)?.face,
    (v) => v.toLowerCase(),
  );
  const color = byCharacters(
    runs,
    (r) => shown("color")(r)?.color,
    (v) => v.ref ?? v.rgb,
  );
  const bold = byCharacters(runs, (r) => shown("bold")(r)?.bold, String);
  const italic = byCharacters(runs, (r) => shown("italic")(r)?.italic, String);
  const sizePt = byCharacters(runs, (r) => r.sizePt, String);
  const ep = effectivePara(deck, slide, at, p);
  return {
    ...(face === undefined ? {} : { face }),
    ...(sizePt === undefined ? {} : { sizePt }),
    ...(bold === undefined ? {} : { bold }),
    ...(italic === undefined ? {} : { italic }),
    ...(color === undefined ? {} : { color: { ref: color.ref, rgb: color.rgb } }),
    align: ep.align,
    bullet: bulletKey(ep.bullet),
  };
}

/** What the chain from the layout or the master states for paragraph `p`, as the class compares it. */
export function declaredLook(
  deck: DeckModel,
  slide: SlideModel,
  at: TextAt,
  p: number,
  from: DeclaredFrom,
): Look & { readonly faceRef: FontRef } {
  const run = declaredRun(deck, slide, at, p, from);
  const para = declaredPara(deck, slide, at, p, from);
  return {
    faceRef: run.fontRef,
    face: run.face,
    sizePt: run.sizePt,
    bold: run.bold,
    italic: run.italic,
    color: run.color,
    align: para.align,
    bullet: bulletKey(para.bullet),
  };
}

/** Whether two looks differ in any property both state, compared as the class compares them. */
export function looksDiffer(a: Look, b: Look): boolean {
  return LOOK_PROPS.some((p) => valueKey(p, a) !== valueKey(p, b));
}
