// A paragraph's effective facts: alignment, margins, spacing and bullet, each from the first place in its body's chain
// that states it; a:pPr first. The application's defaults are left aligned, no margin, no indent, single spacing, no
// space around and no bullet, as Impress draws a paragraph nothing styles (inferred).
import type { Bullet, DeckRead, ParaProps, SlideRead, Spacing } from "../reader/index.ts";
import { chainOf, type LookSource, type TextAt } from "./chain.ts";

export interface EffectivePara {
  readonly align: "l" | "ctr" | "r" | "just" | "dist";
  readonly marL: number;
  readonly indent: number;
  readonly lineSpacing: Spacing;
  readonly before: Spacing;
  readonly after: Spacing;
  readonly bullet: Bullet;
  readonly from: Readonly<Record<"align" | "marL" | "bullet", LookSource>>;
}

const APPLICATION: Required<Omit<ParaProps, "defRun">> = {
  align: "l",
  marL: 0,
  indent: 0,
  lineSpacing: { pct: 100 },
  before: { pts: 0 },
  after: { pts: 0 },
  bullet: { kind: "none" },
};

type Key = keyof typeof APPLICATION;

export function effectivePara(
  deck: DeckRead,
  slide: SlideRead,
  at: TextAt,
  paragraph: number,
): EffectivePara | null {
  const chain = chainOf(deck, slide, at);
  const p = chain?.body.paragraphs[paragraph];
  if (chain === null || p === undefined) return null;
  const list: { source: LookSource; props: ParaProps }[] = [{ source: "run", props: p.props }];
  for (const step of chain.steps) {
    const props = step.props(p.level);
    if (props !== undefined) list.push({ source: step.source, props });
  }
  const pick = <K extends Key>(key: K): { value: (typeof APPLICATION)[K]; source: LookSource } => {
    for (const c of list) {
      const v = c.props[key];
      if (v !== undefined) return { value: v as (typeof APPLICATION)[K], source: c.source };
    }
    return { value: APPLICATION[key], source: "application" };
  };
  const align = pick("align");
  const marL = pick("marL");
  const bullet = pick("bullet");
  return {
    align: align.value,
    marL: marL.value,
    indent: pick("indent").value,
    lineSpacing: pick("lineSpacing").value,
    before: pick("before").value,
    after: pick("after").value,
    bullet: bullet.value,
    from: { align: align.source, marL: marL.source, bullet: bullet.source },
  };
}
