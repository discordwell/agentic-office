// A body line a save's box leaves one or two words alone on: in a box the save made, or made narrower, a paragraph of
// four words or more that now ends on a line of one or two, and did not at the box's old width, as cards narrowed to
// take one more leave "month" alone. A save's layout names each with a ⚑ under its piece; a title is title_break's
// (core/pieces/look.ts), a composed piece's heading and label compose's own (compose/needs.ts).
import { layoutBody, packMetrics, type BodyFit } from "@agentic-office/service/core/fit";
import { plainText } from "@agentic-office/service/core/pieces";
import type { DeckModel, PieceModel, SlideModel } from "@agentic-office/service/core/pml";
import type { Emu } from "@agentic-office/types";
import type { SlideFit } from "./drawn.ts";

const IN = 914_400;
const TITLES: ReadonlySet<string> = new Set(["title", "ctrTitle"]);
/** A paragraph of fewer words breaks as it may. */
const WORDS = 4;
const PIECE = /^ *\{([a-z0-9]+)\} .*? · x [\d.-]+ y [\d.-]+ w ([\d.]+) h /gmu;

/** Each piece's width in EMU before the save, by anchor, from the piece lines of the folder's files then. */
export function widthsOf(files: readonly string[]): Map<string, number> {
  const out = new Map<string, number>();
  for (const t of files)
    for (const m of t.matchAll(PIECE)) out.set(m[1] ?? "", Math.round(Number(m[2]) * IN));
  return out;
}

/** A paragraph's lines as the fit laid them, or null where its counts do not cover its text. */
function linesOf(text: string, counts: readonly number[]): string[] | null {
  const chars = Array.from(text);
  if (counts.reduce((a, b) => a + b, 0) !== chars.length) return null;
  let at = 0;
  return counts.map((n) => {
    const line = chars.slice(at, at + n).join("");
    at += n;
    return line.trim();
  });
}

/** The one or two words a paragraph of WORDS or more leaves alone on its last line; null where it leaves none. */
function alone(lines: readonly string[] | null): string | null {
  if (lines === null || lines.length < 2) return null;
  const words = (s: string): string[] => s.split(/\s+/u).filter((w) => w !== "");
  const last = words(lines.at(-1) ?? "");
  return words(lines.join(" ")).length >= WORDS && last.length >= 1 && last.length <= 2
    ? last.join(" ")
    : null;
}

/**
 * The ⚑ lines of piece `p` at `path` on `slide`, its text laid in `body`, where it is new (`was` null) or narrower than
 * `was` EMU before the save.
 */
export function loneWords(
  deck: DeckModel,
  slide: SlideModel,
  at: { readonly p: PieceModel; readonly path: readonly number[]; readonly body: BodyFit },
  was: number | null,
): string[] {
  const { p, path, body } = at;
  if (TITLES.has(p.placeholder?.type ?? "") || p.text === null) return [];
  if (was !== null && p.box.w >= was - IN / 200) return [];
  const old =
    was === null
      ? null
      : layoutBody(
          p.text,
          { ...body.box, w: was as Emu },
          deck,
          slide,
          { piece: path },
          packMetrics(),
        );
  return p.text.paragraphs.flatMap((para, i) => {
    const text = plainText(para);
    const now = alone(linesOf(text, body.layout.counts[i] ?? []));
    if (now === null || (old !== null && alone(linesOf(text, old.counts[i] ?? [])) !== null))
      return [];
    return [
      `⚑ "${text}" leaves "${now}" alone on its last line: a box made or narrowed here takes its room from the gaps between boxes first, or holds fewer words`,
    ];
  });
}

/** Each piece's ⚑ lines on the deck's fitted slides, where `was` names its width before the save or it is new. */
export function loneOf(
  deck: DeckModel,
  fits: readonly (SlideFit | null)[],
  anchorOf: (p: PieceModel) => string | null,
  was: ReadonlyMap<string, number>,
): Map<PieceModel, string[]> {
  const out = new Map<PieceModel, string[]>();
  for (const sf of fits) {
    if (sf === null) continue;
    const bodies = new Map(
      sf.fit.bodies.flatMap((b) => (b.cell === undefined ? [[b.path.join("."), b] as const] : [])),
    );
    for (const [p, path] of sf.all) {
      const anchor = anchorOf(p);
      const body = bodies.get(path.join("."));
      if (anchor === null || body === undefined) continue;
      const lines = loneWords(deck, sf.slide, { p, path, body }, was.get(anchor) ?? null);
      if (lines.length > 0) out.set(p, lines);
    }
  }
  return out;
}
