// A composed op planned: its pieces resolved, their default tone the deck's own boxes' (pieces/house.ts), then one type
// scale for the whole op, the largest of looks.ts's scalesFor, from the slide's own text size (topScale) down to the
// deck's floor, at which every row's parts need no more than the area's height (and, where one exists, at which no
// heading or label leaves one short word alone); then a panel's own type grown to its row (panels.ts), and the rows
// drawn (draw.ts). A table or chart part (frames.ts) is measured at each scale with the pieces and written after them.
// Pieces that need more than their place at the floor are refused with what to write instead, never set smaller.
import type { RefusalReason } from "@agentic-office/contracts";
import { CROWDED } from "../../content-area.ts";
import { measured, type Laid, type LineKit } from "../line-up.ts";
import { drawn, type Drawn } from "./draw.ts";
import { frameNeeds, frameProblem, isFramePart, type FrameAt, type FrameSized } from "./frames.ts";
import { across, partsOf, type Part } from "./grid.ts";
import { BASE, GAP, pt, scalesFor, topScale } from "./looks.ts";
import type { ComposeCtx, RowSized, Trial } from "./model.ts";
import { cardNeeds, type PartAt, type Sized } from "./needs.ts";
import { houseTone } from "../../../pieces/house.ts";
import { panelsUp } from "./panels.ts";
import { partProblem, piecesOf, type Piece } from "./pieces.ts";
import { stepsNeeds, type StepsSized } from "./steps.ts";
import { titleSpec } from "./titles.ts";
import { bodyFace } from "./widths.ts";

/** Every row at scale k, measured; or why the text could not be measured. */
function trial(
  c: ComposeCtx,
  layout: readonly (readonly PartAt[])[],
  pieces: readonly Piece[],
  k: number,
): Trial | string {
  const kit: LineKit = { w: c.w, slide: c.at.slide.slide, x: c.x };
  const face = bodyFace(c.w, c.at.slide.slide);
  const gap = c.op.gap ?? GAP;
  const cards = layout.flat().filter((a) => a.part.arrange !== "timeline" && !isFramePart(a.part));
  const sized = cardNeeds(kit, cards, pieces, k, face, c.at.box.h, c.op.gap);
  if (typeof sized === "string") return sized;
  const rowsIn = c.op.rows ?? [];
  const titles = rowsIn.map((r) => (r.title === null ? null : titleSpec(r.title, c.at.box.w, k)));
  const ls = titles.some((t) => t !== null)
    ? measured(
        kit,
        titles.flatMap((t) => (t === null ? [] : [t])),
      )
    : [];
  if (typeof ls === "string") return ls;
  let t = 0;
  const rows: RowSized[] = [];
  for (const [r, parts] of layout.entries()) {
    const own: (Sized | StepsSized | FrameSized)[] = [];
    for (const at of parts) {
      if (isFramePart(at.part)) {
        const f = frameNeeds(c, at, k);
        if (typeof f === "string") return f;
        own.push(f);
        continue;
      }
      if (at.part.arrange !== "timeline") {
        const s = sized.find((x) => x.part === at.part);
        if (s !== undefined) own.push(s);
        continue;
      }
      const s = stepsNeeds(
        kit,
        at,
        at.part.pieces.map((j) => pieces[j] as Piece),
        k,
        face,
      );
      if (typeof s === "string") return s;
      own.push(s);
    }
    const tl = titles[r] === null ? null : (ls[t++] ?? null);
    const titleH = tl === null ? 0 : tl.needs + Math.round(gap / 2);
    const natural = titleH + Math.max(0, ...own.map((s) => s.natural));
    rows.push({
      title: rowsIn[r]?.title ?? null,
      titleH,
      parts: own,
      natural,
      share: rowsIn[r]?.share ?? null,
    });
  }
  const total = rows.reduce((s, r) => s + r.natural, 0) + gap * (rows.length - 1);
  const widows = sized.flatMap((s) => s.widows);
  return { k, rows, total, widows };
}

/**
 * The scale chosen of `scales`: the largest that fits, a smaller one near it when that one leaves a word alone; the
 * floor's trial when none fits, which the plan refuses.
 */
function choose(
  run: (k: number) => Trial | string,
  height: number,
  scales: readonly number[],
): Trial | string {
  const fits = (t: Trial | string): t is Trial => typeof t !== "string" && t.total <= height;
  let at = scales.length - 1;
  let best = run(scales[at] ?? 1);
  if (typeof best === "string") return best;
  if (fits(best))
    while (at > 0) {
      const up = run(scales[at - 1] ?? 1);
      if (!fits(up)) break;
      best = up;
      at--;
    }
  if (!fits(best) || best.widows.length === 0) return best;
  // One step smaller at most: a word left alone costs less than type a fifth smaller, and the receipt names it.
  const next = scales[at + 1];
  const t = next === undefined ? best : run(next);
  return fits(t) && t.widows.length === 0 ? t : best;
}

const inches = (e: number): string => (e / 914_400).toFixed(2);

/**
 * What a refusal asks for when pieces do not fit their place with their text at the floor. Words moved to the notes
 * leave the slide's case unmade, so the notes are named only as what they are for.
 */
const FEWER_WORDS =
  "fewer words a piece, the pieces split over two slides, or a table; the notes hold what the presenter says, not the slide's words";

/**
 * Why the pieces are not written: at the floor's type they need more than their place, or than the part of it that
 * other pieces leave free.
 */
function tooTall(c: ComposeCtx, need: number, floor: number): RefusalReason {
  const b = c.at.box;
  const span = `(y ${inches(b.y)} to ${inches(b.y + b.h)} in)`;
  const problem = c.at.narrowed
    ? `the pieces need ${inches(need)} in at their smallest type, and the slide's other pieces leave ${inches(b.h)} in of their place free ${span}`
    : `the pieces need ${inches(need)} in with their text at ${pt(BASE.text, floor)} pt, the least it takes, and their place is ${inches(b.h)} in high ${span}`;
  return {
    code: "invalid_input",
    issues: [
      {
        path: `ops[${c.index}]`,
        problem,
        expected: c.at.narrowed ? CROWDED : FEWER_WORDS,
        didYouMean: null,
      },
    ],
  };
}

/** The op's parts laid out as rows, each part's left and width. */
function layoutOf(c: ComposeCtx, parts: readonly Part[]): PartAt[][] {
  const gap = c.op.gap ?? GAP;
  const rows = c.op.rows ?? [];
  return rows.map((_, r) => {
    const own = parts.filter((p) => p.row === r);
    return across(own, c.at.box.x, c.at.box.w, gap).map(([x, w], i) => ({
      part: own[i] as Part,
      x,
      w,
    }));
  });
}

/**
 * Whether the op's pieces fit its place with their text at the floor, the least the plan sets them at; true where the
 * plan refuses them for another reason, which it then names.
 */
export function composedFits(c: ComposeCtx): boolean {
  const parts = partsOf(c.op.rows ?? []);
  const house = houseTone(c.w.state.deck);
  const pieces = piecesOf(c.w, c.at.slide.slide, c.op.shapes, parts, c.index, house);
  const floor = scalesFor(c.w, c.at).at(-1) ?? 1;
  const t = Array.isArray(pieces) ? trial(c, layoutOf(c, parts), pieces, floor) : null;
  return t === null || typeof t === "string" || t.total <= c.at.box.h;
}

/** The composed op's items, lined up, with the receipt's lines, and its tables and charts to write; or the refusal. */
export function planComposed(
  c: ComposeCtx,
): (Laid & Pick<Drawn, "frames" | "foot">) | RefusalReason {
  const parts = partsOf(c.op.rows ?? []);
  const bad = partProblem(parts, c.index) ?? frameProblem(c, parts);
  if (bad !== null) return bad;
  const house = houseTone(c.w.state.deck);
  const pieces = piecesOf(c.w, c.at.slide.slide, c.op.shapes, parts, c.index, house);
  if (!Array.isArray(pieces)) return pieces;
  const layout = layoutOf(c, parts);
  const top = topScale(c.w, c.at);
  const scales = scalesFor(c.w, c.at);
  const t = choose((k) => trial(c, layout, pieces, k), c.at.box.h, scales);
  if (typeof t === "string")
    return {
      code: "invalid_input",
      issues: [
        {
          path: `ops[${c.index}]`,
          problem: `its text cannot be measured: ${t}`,
          expected: "pieces whose text the fit measures, or shapes each at its x, y, w and h",
          didYouMean: null,
        },
      ],
    };
  // Type under the floor would not read from the back of a room, or would be smaller than the deck's own cards'; in a
  // narrowed place the block would cover other pieces.
  if (t.total > c.at.box.h) return tooTall(c, t.total, scales.at(-1) ?? 1);
  const d: Drawn = drawn(c, panelsUp(c, t, pieces, top), pieces);
  const own =
    house !== null &&
    parts.some(
      (p) => p.arrange !== "timeline" && p.pieces.some((j) => pieces[j]?.slots.tone === null),
    );
  const cards = t.rows.flatMap((r) => r.parts).flatMap((s) => ("looks" in s ? s.looks : []));
  const text = cards[0]?.textPt ?? pt(BASE.text, t.k);
  const sizes = `text ${text} pt${own ? `; cards "${house}", as the deck's own boxes` : ""}`;
  const said = [
    `  composed at one scale: ${sizes}; ${d.said}`,
    ...t.widows.map((x) => `  ⚑ ${x}`),
  ];
  return { items: d.items, lined: said.join("\n"), frames: d.frames, foot: d.foot };
}
