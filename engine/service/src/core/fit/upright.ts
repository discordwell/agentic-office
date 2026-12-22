// Whether upright words have room along their box, a label that runs up the side of a drawing or a table's row:
// PowerPoint breaks a word longer than its box inside itself, and lays lines the box is not wide enough for past it. The
// insets that stand at the ends of an upright line are drawn as the box's left and right ones by some programs and as
// its top and bottom ones by others, so words are cut only where neither pair leaves them room, and fit by a hair where
// one of the two leaves less than a letter.
import type { FontMetricsSource } from "@agentic-office/contracts";
import type { Box } from "@agentic-office/types";
import type { DeckModel, SlideModel, TextAt, TextBody } from "../pml/index.ts";
import { brokenWord } from "./broken.ts";
import { fitShare, heightOf, paragraphs } from "./layout.ts";
import { ENDLESS_PT, leastLength } from "./least.ts";
import type { Measurer } from "./measure.ts";
import { bodySettings, isUpright, type BodySettings } from "./settings.ts";
import { inTextArea } from "./text-area.ts";

const EMU_PER_PT = 12_700;
const ENDLESS = ENDLESS_PT * EMU_PER_PT;

export interface UprightRoom {
  readonly k: "cut" | "hair";
  /** The word its box breaks inside itself, null where it holds each and has no room for the lines side by side. */
  readonly broken: string | null;
  /** The height, in EMU, at which the box holds the words with a letter to spare. */
  readonly height: number;
}

/** A paragraph's characters, one for each its lines count, with a line break as ↵. */
const textOf = (body: TextBody, i: number): string =>
  (body.paragraphs[i]?.runs ?? []).map((r) => (r.kind === "break" ? "↵" : "text" in r ? r.text : "")).join("");

/** A body's words laid along lines of one length: how many, the first word broken inside, and what they take across. */
interface Laid {
  readonly lines: number;
  readonly broken: string | null;
  readonly across: number;
  /** A letter's mean width. */
  readonly letter: number;
  readonly approximate: boolean;
}

/** What lays the words of `at` along lines of a length; null where they are not computed. */
function layer(body: TextBody, s: BodySettings, deck: DeckModel, slide: SlideModel, at: TextAt, fonts: FontMetricsSource) {
  return (length: number): Laid | null => {
    const m: Measurer = { fonts, scale: 100, faces: new Map() };
    const r = paragraphs(m, deck, slide, at, body, { ...s, column: length, reduction: 0 });
    if (typeof r === "string") return null;
    const lines = r.laid.flatMap((p) => p.lines);
    const sum = (of: "width" | "count"): number => lines.reduce((n, l) => n + l[of], 0);
    const broken = r.laid.map((p, i) => brokenWord(textOf(body, i), p.lines.map((l) => l.count)));
    return {
      lines: lines.length,
      broken: broken.find((w) => w !== null) ?? null,
      across: heightOf(r.laid, 1),
      letter: sum("width") / Math.max(sum("count"), 1),
      approximate: r.approximate,
    };
  };
}

/** Upright words in `box`; null for level ones, for those that have room, and where their lines are not computed. */
export function uprightRoom(
  body: TextBody,
  box: Box,
  deck: DeckModel,
  slide: SlideModel,
  at: TextAt,
  fonts: FontMetricsSource,
): UprightRoom | null {
  const s = inTextArea(bodySettings(deck, slide, at, body), slide, at, box);
  if (!isUpright(s) || s.wrap === "none" || s.columns > 1 || s.autofit.kind === "shrink") return null;
  const laid = layer(body, s, deck, slide, at, fonts);
  const one = laid(ENDLESS);
  if (one === null || one.letter === 0) return null;
  const pairs = [s.insets.l + s.insets.r, s.insets.t + s.insets.b];
  const [thin, thick] = [Math.min(...pairs), Math.max(...pairs)];
  // A box that follows its text grows across its lines, not along them.
  const wide = s.autofit.kind === "grow" ? Infinity : box.w - thin;
  const holds = (length: number): boolean => {
    const l = laid(length);
    return l !== null && l.broken === null && (l.lines === one.lines || l.across <= wide);
  };
  const tight = box.h - thick - one.letter;
  if (holds(tight)) return null;
  const height = leastLength(holds, tight, ENDLESS) + one.letter + thick;
  // Another face's widths may be this much off.
  const most = (box.h - thin) / fitShare(one.approximate ? "approximate" : "measured");
  return holds(most) ? { k: "hair", broken: null, height } : { k: "cut", broken: laid(most)?.broken ?? null, height };
}
