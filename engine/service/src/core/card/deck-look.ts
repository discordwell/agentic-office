// What changed in a unit's look between the base and the draft: the look it is drawn with (face, size, bold, italic,
// colour, alignment, bullet), its level, a piece's fill, and the marks and colour spans its line shows, as the
// effect guard holds a declared unit (deck-write/unit-look.ts). Drawn values, so a theme slot changes every unit
// that draws it.
import type { ClassLook } from "@agentic-office/contracts";
import { declaredLine, paragraphOf, unitLook } from "../deck-write/unit-look.ts";
import { unitText } from "../deck-write/lines.ts";
import type { Unit } from "../deck-write/units.ts";
import { placeholderName } from "../pml/index.ts";
import type { DeckState } from "./deck-units.ts";

type Drawn = Readonly<Record<string, unknown>>;

function drawn(state: DeckState, u: Unit): Drawn {
  const l: ClassLook | null = unitLook(state, u);
  const piece = u.kind === "piece" || u.kind === "member" ? u.piece : null;
  return {
    face: l?.face?.name.toLowerCase(),
    size: l?.sizePt,
    bold: l?.bold,
    italic: l?.italic,
    colour: l?.color?.rgb.toUpperCase(),
    alignment: l?.align,
    bullet: l?.bullet,
    level: paragraphOf(u)?.para.level,
    fill: piece === null ? undefined : JSON.stringify(piece.fill),
  };
}

/** The words for what changed in the look of `u` (base) as `v` (draft), empty when its look is as it was. */
export function lookChanged(base: DeckState, u: Unit, draft: DeckState, v: Unit): string[] {
  if (u.kind === "slide" || u.kind === "notes" || u.kind === "bullet_group") return [];
  // A chart's words and points are its own change (deck-chart.ts), not its look.
  if ((u.kind === "piece" || u.kind === "member") && u.piece.kind === "chart") return [];
  const a = drawn(base, u);
  const b = drawn(draft, v);
  const words = Object.keys(a).filter((k) => a[k] !== b[k]);
  if (words.length > 0) return words;
  return declaredLine(base, u) === declaredLine(draft, v) ? [] : ["formatting"];
}

type Now = (l: ClassLook | null, level: number | undefined) => string;
const NOW: Readonly<Record<string, Now>> = {
  face: (l) => `face ${l?.face?.name ?? "unset"}`,
  size: (l) => (l?.sizePt === undefined ? "size unset" : `${l.sizePt} pt`),
  bold: (l) => (l?.bold === true ? "bold" : "not bold"),
  italic: (l) => (l?.italic === true ? "italic" : "not italic"),
  colour: (l) => `colour ${l?.color?.ref ?? l?.color?.rgb ?? "unset"}`,
  alignment: (l) => `aligned ${l?.align ?? "unset"}`,
  bullet: (l) => `bullet ${l?.bullet ?? "none"}`,
  level: (_l, n) => `level ${n ?? 1}`,
};

/** What `v` (draft) shows now in each way its look differs from `u` (base): "not bold, colour accent1, level 2". */
export function lookNow(base: DeckState, u: Unit, draft: DeckState, v: Unit): string {
  const l = unitLook(draft, v);
  const level = paragraphOf(v)?.para.level;
  return lookChanged(base, u, draft, v)
    .map((k) => NOW[k]?.(l, level) ?? k)
    .join(", ");
}

/** A unit as the card names it: "title", "bullet", "cell", or a piece by its placeholder name or its own. */
function nameOf(state: DeckState, u: Unit): string {
  if (u.kind === "paragraph") return "bullet";
  if (u.kind === "cell") return "cell";
  if (u.kind !== "piece" && u.kind !== "member") return u.kind;
  const ph = placeholderName(state.deck, u.slide, u.piece);
  return ph === "title" ? "title" : `"${ph ?? u.piece.name}"`;
}

/** "title: colour changed", "2 bullets: bold, italic changed": each unit of a slide whose look alone changed. */
export function lookLines(
  base: DeckState,
  draft: DeckState,
  pairs: readonly { readonly was: Unit | null; readonly now: Unit | null }[],
): string[] {
  const counts = new Map<string, { who: string; what: string; n: number }>();
  for (const { was, now } of pairs) {
    if (was === null || now === null || unitText(was) !== unitText(now)) continue;
    const what = lookChanged(base, was, draft, now).join(", ");
    if (what === "") continue;
    const who = nameOf(draft, now);
    const key = `${who}|${what}`;
    counts.set(key, { who, what, n: (counts.get(key)?.n ?? 0) + 1 });
  }
  return [...counts.values()].map(({ who, what, n }) => {
    const many = who === "bullet" || who === "cell" ? `${n} ${who}${n === 1 ? "" : "s"}` : who;
    return `${many}: ${what} changed`;
  });
}
