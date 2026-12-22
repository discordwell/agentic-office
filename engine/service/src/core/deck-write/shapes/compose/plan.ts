// A composed op planned: its pieces resolved, their default tone the deck's own boxes' (pieces/house.ts), then settled in
// their place at one type scale for the whole op (settle.ts); then a panel's own type grown to its row (panels.ts), and
// the rows drawn (draw.ts). A table or chart part (frames.ts) is measured at each scale with the pieces and written after
// them. Only pieces that need more than their place with their words at the least size are refused, with how many words
// fewer would fit.
import type { RefusalReason } from "@agentic-office/contracts";
import { CROWDED, type Placed } from "../../content-area.ts";
import type { Laid } from "../line-up.ts";
import { blockTone } from "./block.ts";
import { drawn, type Drawn } from "./draw.ts";
import { wordsToCut } from "./fewer.ts";
import { frameProblem } from "./frames.ts";
import { partsOf, type Part } from "./grid.ts";
import { asRead } from "./leftward.ts";
import { BASE, pt, topScale } from "./looks.ts";
import type { ComposeCtx } from "./model.ts";
import { houseTone } from "../../../pieces/house.ts";
import { panelsUp } from "./panels.ts";
import { partProblem, piecesOf, type Piece } from "./pieces.ts";
import { fitsAt, settle, type Settled } from "./settle.ts";
import { waySaid } from "./ways.ts";

const inches = (e: number): string => (e / 914_400).toFixed(2);

/**
 * What a refusal asks for besides fewer words. Words moved to the notes leave the slide's case unmade, so the notes are
 * named only as what they are for.
 */
const OR_SPLIT =
  "the pieces split over two slides, or a table; the notes hold what the presenter says, not the slide's words";

/** Why the pieces are not written: with their words at the least size they need more than their place has free. */
function tooTall(s: Settled): RefusalReason {
  const { at, index } = s.c;
  const b = at.box;
  const span = `(y ${inches(b.y)} to ${inches(b.y + b.h)} in)`;
  const need = `the pieces need ${inches(s.t.total)} in with their text at ${pt(BASE.text, s.t.k)} pt, the least it takes`;
  const cut = wordsToCut(s.pieces, (ps) => fitsAt(s, ps));
  const fewer = cut === null ? "fewer pieces" : `about ${cut} word${cut === 1 ? "" : "s"} fewer in the pieces' texts`;
  return {
    code: "invalid_input",
    issues: [
      {
        path: `ops[${index}]`,
        problem: at.narrowed
          ? `${need}, and the slide's other pieces leave ${inches(b.h)} in of their place free ${span}`
          : `${need}, and their place is ${inches(b.h)} in high ${span}`,
        expected: at.narrowed ? `${fewer}, or ${CROWDED}` : `${fewer}, ${OR_SPLIT}`,
        didYouMean: null,
      },
    ],
  };
}

interface Resolved {
  readonly parts: readonly Part[];
  readonly pieces: readonly Piece[];
}

/** The op's parts and pieces, or the refusal of what they say. */
function resolved(c: ComposeCtx): Resolved | RefusalReason {
  const parts = partsOf(c.op.rows ?? []);
  const bad = partProblem(parts, c.index) ?? frameProblem(c, parts);
  if (bad !== null) return bad;
  const house = houseTone(c.w.state.deck);
  const pieces = piecesOf(c.w, c.at.slide.slide, c.op.shapes, parts, c.index, house, blockTone(c.w, c.at));
  return Array.isArray(pieces) ? { parts, pieces } : pieces;
}

/**
 * The place of `places`, the largest first, that the op's pieces take: the first they fit with their words at the size
 * the deck's cards take, else the one they fit with the largest words, else the first, where the plan refuses them.
 */
export function composedPlace(c: Omit<ComposeCtx, "at">, places: readonly Placed[]): Placed | undefined {
  let best: { readonly at: Placed; readonly k: number } | undefined;
  for (const at of places) {
    const own = { ...c, at };
    const r = resolved(own);
    const s = "code" in r ? null : settle(own, r.parts, r.pieces);
    if (s === null || typeof s === "string" || (s.fits && s.own)) return at;
    if (s.fits && s.t.k > (best?.k ?? 0)) best = { at, k: s.t.k };
  }
  return best?.at ?? places[0];
}

/** The composed op's items, lined up, with the receipt's lines, and its tables and charts to write; or the refusal. */
export function planComposed(
  asked: ComposeCtx,
): (Laid & Pick<Drawn, "frames" | "foot">) | RefusalReason {
  const r = resolved(asked);
  if ("code" in r) return r;
  const { parts } = r;
  const s = settle(asked, parts, r.pieces);
  if (typeof s === "string")
    return {
      code: "invalid_input",
      issues: [
        {
          path: `ops[${asked.index}]`,
          problem: `its text cannot be measured: ${s}`,
          expected: "pieces whose text the fit measures, or shapes each at its x, y, w and h",
          didYouMean: null,
        },
      ],
    };
  if (!s.fits) return tooTall(s);
  const { c, t, pieces } = s;
  const d: Drawn = drawn(c, panelsUp(c, t, pieces, topScale(c.w, c.at)), pieces);
  const house = houseTone(c.w.state.deck);
  const own =
    house !== null &&
    parts.some(
      (p) => p.arrange !== "timeline" && p.pieces.some((j) => pieces[j]?.slots.tone === null && pieces[j]?.tone.sunk !== true),
    );
  const cards = t.rows.flatMap((x) => x.parts).flatMap((x) => ("looks" in x ? x.looks : []));
  const text = cards[0]?.textPt ?? pt(BASE.text, t.k);
  const sizes = `text ${text} pt${own ? `; cards "${house}", as the deck's own boxes` : ""}`;
  const how = waySaid(parts, s.way);
  const said = [
    `  composed at one scale: ${sizes}; ${d.said}`,
    ...(how === null ? [] : [`  ${how}, which their place is too low for`]),
    ...t.widows.map((x) => `  ⚑ ${x}`),
  ];
  return asRead(asked.w, { items: d.items, lined: said.join("\n"), frames: d.frames, foot: d.foot });
}
