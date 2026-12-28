// Words that run over what the layout or the master draws under them, with no room to move: the size at which they stay
// above it, or the paragraphs that leave the others there on another slide. A smaller size alone names none, and fewer
// words are not asked for, as what is taken out is lost.
import { bodyWays, sizedRuns } from "@agentic-office/service/core/pieces";
import { packMetrics } from "@agentic-office/service/core/fit";
import type { Emu } from "@agentic-office/types";
import type { DrawnDeck } from "@agentic-office/deck/drawn";
import { drawingsBehind, inOwnPlace } from "@agentic-office/deck/over";
import type { StillFault } from "@agentic-office/service/ao/found";
import type { Slide } from "@agentic-office/deck/found/drawn-slide";

const SMALLER = /give it fewer words, or set its text smaller$/u;
const OVER = /^its words run over (the (?:layout|master)'s \w+)/u;
/** How far above ink a line is kept, 0.03 in, by which PowerPoint may draw it lower. */
const DROP = 27_432;

const range = (least: number, most: number): string => `${least === most ? least : `${least}–${most}`} pt`;

/** The box the words may take, from `y` down to `cut`, where they are to end, by how they stand in theirs; null where a smaller size leaves them lower. */
function roomAbove(box: { readonly y: number; readonly h: number }, anchor: string, cut: number): number | null {
  if (anchor === "ctr") return 2 * (cut - box.y) - box.h;
  return anchor === "b" ? null : cut - box.y;
}

/** What keeps the words of a fault's piece above the ink they run over; null where nothing does, or it is no such fault. */
function waysAbove(d: DrawnDeck, s: Slide, own: string): readonly string[] {
  const path = s.at.get(own);
  const [p, , extent] = s.fit.all.find(([, at]) => at === path) ?? [];
  const body = s.fit.fit.bodies.find((b) => b.cell === undefined && b.path.join(".") === path?.join("."));
  const [first] = extent?.words ?? [];
  if (path === undefined || p === undefined || p.text === null || body === undefined || extent === undefined || first === undefined || extent.turned) return [];
  const { slide } = s.fit;
  const tops = drawingsBehind(d.deck, slide, d.ink)
    .filter((x) => !inOwnPlace(d.deck, slide, p, x.box))
    .flatMap((x) => extent.words.flatMap((w) => x.under(w.x, w.x + w.w)?.top ?? []))
    .filter((top) => top > first.y + first.h);
  const h = tops.length === 0 ? null : roomAbove(body.box, body.layout.settings?.anchor ?? "t", Math.min(...tops) - DROP);
  if (h === null || h <= 0) return [];
  const { pt, upTo, paras } = bodyWays(d.deck, slide, path, p.text, { ...body.box, h: Math.min(h, body.box.h) as Emu }, packMetrics(), p.placeholder?.type ?? null);
  const now = sizedRuns(d.deck, slide, { piece: path }, p.text).map((r) => r.pt);
  const shrink = body.layout.settings?.autofit;
  const kept = shrink?.kind === "shrink" && (shrink.fontScale ?? 100) < 100 ? ", with its shrinking on overflow taken off" : "";
  return [
    ...(paras === null ? [] : [`move its last ${paras === 1 ? "paragraph" : `${paras} paragraphs`} to another slide`]),
    ...(pt == null ? [] : [`set its text at ${range(pt, upTo ?? pt)}, not ${range(Math.min(...now), Math.max(...now))}${kept}`]),
  ];
}

/** A fault of words over what the master draws, with a size or a move that clears it in place of "smaller". */
export function aboveInk(d: DrawnDeck, s: Slide | null, f: StillFault): StillFault {
  const what = OVER.exec(f.seen)?.[1];
  if (s === null || what === undefined || !SMALLER.test(f.fix)) return f;
  const ways = waysAbove(d, s, f.key.split(">")[0] ?? "");
  return { ...f, fix: ways.length === 0 ? "move part of its words to another slide, or set its text smaller" : `${ways.join(", or ")}, to keep its words off ${what}` };
}
