// A piece whose face is not at hand is measured with another's widths, and its own may set a paragraph's words in a line
// less, and each line in less of its width: the piece as it then stands, for a check that names only what is a fault
// either way.
import type { Box, Emu } from "@agentic-office/types";
import { union, type BodyFit } from "@agentic-office/service/core/fit";
import type { Piece, Slide } from "./drawn-slide.ts";

/** What a face's words take of the width measured with a stand-in, at the narrow end. */
const NARROWER = 0.9;
/** Faces whose letters are wider than their stand-in's: they take no line less. */
const WIDE: ReadonlySet<string> = new Set(["verdana", "dejavu sans", "montserrat", "poppins"]);
const mayBeNarrower = ({ layout }: BodyFit): boolean =>
  layout.faces.some((f) => f.status === "substitute" && !WIDE.has(f.name.trim().toLowerCase()));

const isOwn = ({ path, cell }: BodyFit, { extent }: Piece): boolean =>
  cell === undefined && path.length === extent.path.length && path.every((x, k) => x === extent.path[k]);

/** The lines, as the piece's words stand, that the paragraphs may do without: the last of each whose words may go up into the ones before. */
function spare({ layout, box }: BodyFit, words: readonly Box[], broken: readonly boolean[]): Set<number> {
  const s = layout.settings;
  const held = layout.counts.map((lines) => lines.filter((n) => n > 0).length);
  if (s === null || s.wrap === "none" || held.reduce((a, b) => a + b, 0) !== words.length) return new Set();
  const column = (box.w - s.insets.l - s.insets.r - (s.columns - 1) * s.gap) / s.columns;
  let end = -1;
  return new Set(held.flatMap((n, k) => {
    end += n;
    const all = words.slice(end - n + 1, end + 1).reduce((w, line) => w + line.w, 0);
    return n > 1 && broken[k] !== true && all * NARROWER <= (n - 1) * column ? [end] : [];
  }));
}

/** The lines as narrow as the piece's own face may set them, each about its middle, as it is not known which of its ends stays. */
const narrowed = (words: readonly Box[]): Box[] => words.map((l) => ({ ...l, x: Math.round(l.x + (l.w * (1 - NARROWER)) / 2) as Emu, w: Math.round(l.w * NARROWER) as Emu }));
const withLines = ({ model, extent }: Piece, words: readonly Box[]): Piece => ({ model, extent: { ...extent, words, text: union(words) } });

/** The piece as its own face may set it, in narrower lines and in the fewest; none where that is as it is measured. */
export function inOwnFace(s: Slide, piece: Piece): Piece[] {
  const { model, extent } = piece;
  const body = s.fit.fit.bodies.find((b) => isOwn(b, piece));
  if (body === undefined || extent.turned || !mayBeNarrower(body)) return [];
  const broken = (model.text?.paragraphs ?? []).map((p) => p.runs.some((r) => r.kind === "break"));
  const gone = spare(body, extent.words, broken);
  const narrow = withLines(piece, narrowed(extent.words));
  if (gone.size === 0) return [narrow];
  const anchor = body.layout.settings?.anchor ?? "t";
  const lost = [...gone].reduce((h, k) => h + (extent.words[k]?.h ?? 0), 0);
  const down = anchor === "b" ? lost : anchor === "ctr" ? lost / 2 : 0;
  let up = 0;
  const words = extent.words.flatMap((w, k): Box[] => {
    if (gone.has(k)) {
      up += w.h;
      return [];
    }
    return [{ ...w, y: Math.round(w.y + down - up) as Emu }];
  });
  return [narrow, withLines(piece, words)];
}
