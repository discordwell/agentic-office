// Where a reply's icon goes and how it is drawn. A reply keeps /IRT and /RT /R, so a viewer that threads comments
// shows it in its parent's thread (ISO 32000-2 12.5.6.4); Preview and PDFium draw each note by itself. A reply at its
// parent's /Rect, drawn like it, covers the user's own note and leaves the page looking as it did. So a reply's icon
// sits next to its parent's, never over it, in a look of its own. Display space.
import type { Rect } from "@agentic-office/types";
import { latin1Bytes } from "../objects/syntax.ts";
import type { PageModel, PdfModel } from "../read/index.ts";
import { BESIDE, bounds, drawnNote, FOOT, ICON, nearMark, type MarkPlace } from "./place.ts";

/** A reply's colour, /C: a light blue, unlike the yellow of a note. */
export const REPLY_BLUE: readonly number[] = [0.62, 0.8, 1];
const at = (k: number): string => (ICON * k).toFixed(2);
/** A reply's icon in its ICON-point box: a blue speech bubble holding an arrow that turns back, as a reply button. */
export const REPLY_AP: Uint8Array = latin1Bytes(
  `q ${REPLY_BLUE.join(" ")} rg 0.1 0.25 0.55 RG 1 w 1 j ` +
    `0.5 ${at(0.3)} m 0.5 ${at(0.97)} l ${at(0.97)} ${at(0.97)} l ${at(0.97)} ${at(0.3)} l ` +
    `${at(0.45)} ${at(0.3)} l ${at(0.2)} 0.5 l ${at(0.25)} ${at(0.3)} l h B ` +
    `1.6 w 1 J ${at(0.4)} ${at(0.82)} m ${at(0.22)} ${at(0.64)} l ${at(0.4)} ${at(0.46)} l ` +
    `${at(0.22)} ${at(0.64)} m ${at(0.66)} ${at(0.64)} l ${at(0.8)} ${at(0.64)} ${at(0.8)} ${at(0.42)} ${at(0.62)} ${at(0.42)} c S Q`,
);

/** What a reply sits next to: a sticky note's icon as PDFKit draws it, or another kind's whole box. */
export const answeredBox = (kind: string, rect: Rect): Rect =>
  kind === "note" ? drawnNote(rect) : rect;

const GAP = 2;
const overlap = (a: Rect, b: Rect): number =>
  Math.max(0, Math.min(a.x1, b.x1) - Math.max(a.x0, b.x0)) *
  Math.max(0, Math.min(a.bottom, b.bottom) - Math.max(a.top, b.top));

/** The FOOT squares just right of `t`, left of it, below it and above it, level with its top or its left. */
function sidesOf(t: Rect): Rect[] {
  const box = (x0: number, top: number): Rect => ({ x0, top, x1: x0 + FOOT, bottom: top + FOOT });
  return [
    box(t.x1 + GAP, t.top),
    box(t.x0 - GAP - FOOT, t.top),
    box(t.x0, t.bottom + GAP),
    box(t.x0, t.top - GAP - FOOT),
  ];
}

/**
 * A reply's icon beside `answered`, the box of the note it answers: the nearest free place within BESIDE, level with it
 * first (nearMark); else just beside it over the page's content, on the side inside the page that covers no note or
 * mark placed before it and the least text a reader reads: printed text and filled fields. A reply above its note may
 * cover a filled field's value where one below it covers only an empty box.
 */
export function replyMark(
  model: PdfModel,
  page: PageModel,
  answered: Rect,
  taken: readonly Rect[],
): MarkPlace {
  const near = nearMark(model, page, answered, { w: FOOT, h: FOOT }, taken, BESIDE);
  if (near !== null) return { ...near.place, where: "reply" };
  const area = bounds(page);
  const marks = [
    ...model.notes.filter((n) => n.page === page.key).map((n) => drawnNote(n.rect)),
    ...taken,
  ];
  const text = [
    ...page.lines.flatMap((l) => l.spans.map((s) => s.rect)),
    ...(model.form?.fields ?? []).flatMap((f) =>
      f.value.v === "empty" ? [] : f.widgets.filter((w) => w.page === page.key).map((w) => w.rect),
    ),
  ];
  const sides = sidesOf(answered);
  const open = sides.filter(
    (c) =>
      c.x0 >= area.x0 &&
      c.top >= area.top &&
      c.x1 <= area.x1 &&
      c.bottom <= area.bottom &&
      marks.every((m) => overlap(m, c) === 0),
  );
  const covered = (c: Rect): number => text.reduce((sum, r) => sum + overlap(c, r), 0);
  const box = open.sort((a, b) => covered(a) - covered(b))[0] ?? sides[0];
  return { page, box: box ?? answered, where: "reply" };
}
