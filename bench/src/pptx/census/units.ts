// The census's per-unit facts: what a reader sees of a slide, a piece, a paragraph, a table cell and a notes
// paragraph. Each fact is effective, from the bench's resolver, so a value written out that equals the inherited one
// and an empty list style against none give the same line. Adjacent runs that look alike are one segment. A field is
// its type, never its cached text. a:endParaRPr, proofing attributes, shape ids and relationship ids are never read.
import type { DeckRead, ParagraphRead, PieceRead, SlideRead } from "../reader/index.ts";
import {
  effectiveBox,
  effectivePara,
  effectiveRun,
  layoutOf,
  type TextAt,
} from "../inherit/index.ts";
import type { ResolvedLook } from "./looks.ts";

/** A link as a reader follows it: its target, through the slide's relationships, or its action. */
export function linkTarget(
  slide: SlideRead,
  link: { readonly rel: string | null; readonly action: string | null },
): string {
  const rel = link.rel === null ? undefined : slide.rels.find((r) => r.id === link.rel);
  const target = rel === undefined ? "" : rel.external ? rel.target : (rel.part ?? rel.target);
  return [link.action ?? "", target].filter((x) => x !== "").join(" ");
}

export interface Segment {
  readonly text: string;
  readonly look: ResolvedLook;
}

/** The text a reader sees: runs, a break as a newline, a field as its type in brackets, math as its text. */
export function paragraphText(p: ParagraphRead): string {
  return p.runs
    .map((r) => (r.kind === "break" ? "\n" : r.kind === "field" ? `⟦${r.type}⟧` : r.text))
    .join("");
}

export function lookOf(
  deck: DeckRead,
  slide: SlideRead,
  at: TextAt,
  paragraph: number,
  run: number,
): ResolvedLook | null {
  const look = effectiveRun(deck, slide, at, paragraph, run);
  if (look === null) return null;
  return {
    face: look.notComputed.includes("face") ? "not computed" : look.face,
    size: look.sizePt,
    bold: look.notComputed.includes("bold") ? null : look.bold,
    italic: look.notComputed.includes("italic") ? null : look.italic,
    caps: look.caps,
    color: look.notComputed.includes("color") ? null : (look.color.ref ?? look.color.rgb),
    rgb: look.color.rgb,
  };
}

/** A paragraph's runs as segments of equal look; runs that draw nothing are left out. */
export function segments(
  deck: DeckRead,
  slide: SlideRead,
  at: TextAt,
  index: number,
  p: ParagraphRead,
): Segment[] {
  const out: { text: string; look: ResolvedLook; key: string }[] = [];
  p.runs.forEach((r, i) => {
    const text = r.kind === "break" ? "\n" : r.kind === "field" ? `⟦${r.type}⟧` : r.text;
    if (text === "") return;
    const base = lookOf(deck, slide, at, index, i);
    if (base === null) return;
    const props = r.kind === "math" ? {} : r.props;
    const look: ResolvedLook = {
      ...base,
      ...(props.underline !== undefined && props.underline !== "none"
        ? { underline: props.underline }
        : {}),
      ...(props.strike !== undefined && props.strike !== "noStrike"
        ? { strike: props.strike }
        : {}),
      ...(props.baseline !== undefined && props.baseline !== 0 ? { baseline: props.baseline } : {}),
      ...(props.link !== undefined ? { link: linkTarget(slide, props.link) } : {}),
    };
    const key = JSON.stringify(look);
    const last = out.at(-1);
    if (last !== undefined && last.key === key) last.text += text;
    else out.push({ text, look, key });
  });
  return out.map(({ text, look }) => ({ text, look }));
}

export function paragraphFacts(
  deck: DeckRead,
  slide: SlideRead,
  at: TextAt,
  index: number,
  p: ParagraphRead,
): Record<string, unknown> {
  const para = effectivePara(deck, slide, at, index);
  return {
    level: p.level,
    text: paragraphText(p),
    align: para?.align,
    marL: para?.marL,
    indent: para?.indent,
    bullet:
      para?.bullet.kind === "char"
        ? `char ${para.bullet.char}`
        : para?.bullet.kind === "auto"
          ? `auto ${para.bullet.scheme} ${para.bullet.start}`
          : para?.bullet.kind,
    spacing: [para?.lineSpacing, para?.before, para?.after],
    runs: segments(deck, slide, at, index, p).map((s) => [s.text, s.look]),
  };
}

export function titleOf(slide: SlideRead): string {
  const t = slide.pieces.find(
    (p) => p.placeholder?.type === "title" || p.placeholder?.type === "ctrTitle",
  );
  return (t?.text?.paragraphs ?? []).map(paragraphText).join("\n");
}

export function notesText(slide: SlideRead): string {
  const body = slide.notes?.pieces.find((p) => p.placeholder?.type === "body");
  return (body?.text?.paragraphs ?? []).map(paragraphText).join("\n");
}

export function slideFacts(deck: DeckRead, slide: SlideRead): Record<string, unknown> {
  const layout = layoutOf(deck, slide);
  const section = deck.sections.find((s) => s.slides.includes(slide.id))?.name ?? null;
  return {
    title: titleOf(slide),
    layout: layout?.name ?? null,
    layoutType: layout?.type ?? null,
    hidden: slide.hidden,
    section,
    notes: notesText(slide),
  };
}

const round = (n: number): number => Math.round(n);

export function pieceFacts(
  deck: DeckRead,
  slide: SlideRead,
  path: readonly number[],
  piece: PieceRead,
  extra: Record<string, unknown>,
): Record<string, unknown> {
  const placed = effectiveBox(deck, slide, path);
  const b = placed.box;
  return {
    kind: piece.kind,
    placeholder:
      piece.placeholder === null ? null : `${piece.placeholder.type}:${piece.placeholder.idx}`,
    box: b === null ? null : [round(b.x), round(b.y), round(b.w), round(b.h)],
    rot: piece.xfrm?.rot ?? 0,
    flip: [piece.xfrm?.flipH ?? false, piece.xfrm?.flipV ?? false],
    name: piece.name,
    alt: piece.alt,
    hidden: piece.hidden,
    geometry: piece.geometry,
    fill: piece.fill ?? null,
    line: piece.line ?? null,
    link: piece.link === null ? null : linkTarget(slide, piece.link),
    alternate: piece.alternate,
    ...extra,
  };
}
