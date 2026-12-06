// Each planted feature of a generated deck read back with the bench's reader, resolver and geometry, never with the
// generator's model: a departure's value on its paragraph and its class's value on most other slides, a moved
// placeholder's box against its layout's, an overflow and a stale shrink as the bench's line breaker lays them out,
// an overlap and an off-slide piece as the bench's flags find them. Empty means the plant holds.
import { walkPieces } from "../../pptx/census/index.ts";
import { geometryOf, offSlide, overlaps } from "../../pptx/geometry/index.ts";
import {
  effectiveBox,
  effectiveRun,
  layoutOf,
  masterOf,
  type GBox,
} from "../../pptx/inherit/index.ts";
import { paragraphText, type DeckRead, type SlideRead } from "../../pptx/reader/index.ts";
import type { Diff, Planted } from "./fixture.ts";

const fmt = (n: number): string => (n / 914_400).toFixed(2);
const boxText = (b: GBox | null): string =>
  b === null ? "none" : `x ${fmt(b.x)} y ${fmt(b.y)} w ${fmt(b.w)} h ${fmt(b.h)}`;

function pathOf(slide: SlideRead, name: string): number[] | null {
  return walkPieces(slide.pieces).find((w) => w.piece.name === name)?.path ?? null;
}

function valueOf(
  deck: DeckRead,
  slide: SlideRead,
  path: readonly number[],
  paragraph: number,
  prop: Diff["prop"],
): string | null {
  const run = effectiveRun(deck, slide, { piece: path }, paragraph, 0);
  if (run === null) return null;
  if (prop === "face") return run.face;
  if (prop === "sizePt") return String(run.sizePt);
  if (prop === "color") return run.color.ref ?? run.color.rgb;
  return null;
}

/** The value most other slides that hold the same piece name on a content layout show for `prop`. */
function classValue(
  deck: DeckRead,
  at: number,
  name: string,
  level: number,
  prop: Diff["prop"],
): string | null {
  const votes = new Map<string, number>();
  deck.slides.forEach((s, i) => {
    const layout = layoutOf(deck, s)?.name ?? "";
    if (i === at || !["Title and Content", "Two Content", "Title Only"].includes(layout)) return;
    const path = pathOf(s, name);
    const paras =
      path === null
        ? []
        : (walkPieces(s.pieces).find((w) => w.path.join() === path.join())?.piece.text
            ?.paragraphs ?? []);
    const p = paras.findIndex((q) => q.level === level && paragraphText(q) !== "");
    if (path === null || p < 0) return;
    const v = valueOf(deck, s, path, p, prop);
    if (v !== null) votes.set(v, (votes.get(v) ?? 0) + 1);
  });
  return [...votes].sort((a, b) => b[1] - a[1])[0]?.[0] ?? null;
}

function departureProblems(deck: DeckRead, p: Planted & { kind: "departure" }): string[] {
  const at = p.slide - 1;
  const slide = deck.slides[at];
  const path = slide === undefined ? null : pathOf(slide, p.piece);
  if (slide === undefined || path === null) return [`slide ${p.slide}: no piece ${p.piece}`];
  const out: string[] = [];
  if (p.departure === "place_differs") {
    const own = effectiveBox(deck, slide, path);
    const lay =
      layoutOf(deck, slide)?.pieces.find((x) => x.placeholder?.idx === 1)?.xfrm ??
      masterOf(deck, slide)?.pieces.find((x) => x.placeholder?.type === "body")?.xfrm ??
      null;
    const layBox = lay === null ? null : { x: lay.x, y: lay.y, w: lay.cx, h: lay.cy };
    const want = p.diffs[0];
    if (
      own.from !== "slide" ||
      boxText(own.box) !== want?.value ||
      boxText(layBox) !== want.classValue
    )
      out.push(
        `slide ${p.slide} ${p.piece}: box ${boxText(own.box)} from ${own.from}, layout ${boxText(layBox)}`,
      );
    return out;
  }
  if (p.departure === "title_in_text_box") {
    const empty = pathOf(slide, p.emptyTitle ?? "");
    const text =
      empty === null
        ? null
        : walkPieces(slide.pieces).find((w) => w.path.join() === empty.join())?.piece.text;
    if ((text?.paragraphs ?? []).some((q) => paragraphText(q) !== ""))
      out.push(`slide ${p.slide}: ${p.emptyTitle ?? ""} is not empty`);
    const top = effectiveBox(deck, slide, path).box;
    if (top === null || top.y > 914_400) out.push(`slide ${p.slide}: ${p.piece} is not at the top`);
    return out;
  }
  const level =
    walkPieces(slide.pieces).find((w) => w.path.join() === path.join())?.piece.text?.paragraphs[
      p.paragraph ?? 0
    ]?.level ?? 1;
  for (const d of p.diffs) {
    const got = valueOf(deck, slide, path, p.paragraph ?? 0, d.prop);
    const cls = classValue(deck, at, p.piece, level, d.prop);
    if (got !== d.value || cls !== d.classValue)
      out.push(
        `slide ${p.slide} ${p.piece} ${d.prop}: ${got ?? "none"} against ${cls ?? "none"}, declared ${d.value} against ${d.classValue}`,
      );
  }
  return out;
}

export function plantedProblems(deck: DeckRead, p: Planted): string[] {
  if (p.kind === "departure") return departureProblems(deck, p);
  const slide = deck.slides[p.slide - 1];
  if (slide === undefined) return [`no slide ${p.slide}`];
  if (p.kind === "overlap") {
    const [back, front] = p.pieces.map((n) => pathOf(slide, n)?.join() ?? "");
    const hit = overlaps(deck, slide).some(
      (f) => f.back.join() === back && f.front.join() === front,
    );
    return hit ? [] : [`slide ${p.slide}: no overlap of ${p.pieces.join(" and ")}`];
  }
  const path = pathOf(slide, p.piece);
  if (path === null) return [`slide ${p.slide}: no piece ${p.piece}`];
  if (p.kind === "off_slide") {
    const f = offSlide(deck, slide).find((x) => x.path.join() === path.join());
    return f !== undefined && f.wholly === p.wholly
      ? []
      : [`slide ${p.slide} ${p.piece}: off slide ${JSON.stringify(f ?? null)}`];
  }
  const piece = walkPieces(slide.pieces).find((w) => w.path.join() === path.join())?.piece;
  const g = piece === undefined ? null : geometryOf(deck, slide, path, piece);
  const status = g?.layout?.status ?? "none";
  const shrink = piece?.text?.bodyPr.autofit?.kind === "shrink";
  const ok =
    status === "overflows" &&
    (p.kind === "stale_shrink") === shrink &&
    g?.layout?.metrics === "measured";
  return ok
    ? []
    : [
        `slide ${p.slide} ${p.piece}: ${status}, ${g?.layout?.metrics ?? "no layout"}, shrink ${shrink}`,
      ];
}
