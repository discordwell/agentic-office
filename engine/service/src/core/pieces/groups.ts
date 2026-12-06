// Bullet groups: the bullets of one box move together, and each bullet changes alone. A group is a maximal run of
// paragraphs whose effective bullet is visible or whose level is 2 or more; an empty paragraph, or a level-1
// paragraph with no bullet, ends it. A paragraph belongs to the nearest item above it of a lower level, so a
// sub-point moves with its point; one with no such item is an item of the group. A body's units are its groups and
// its runs of plain paragraphs; a run of empty paragraphs joins the unit before it, or the one after at the start.
import type { BulletItem } from "@agentic-office/contracts";
import type { SlideKey } from "@agentic-office/types";
import {
  effectivePara,
  pieceAt,
  type DeckModel,
  type ParagraphModel,
  type SlideModel,
} from "../pml/index.ts";

export interface BulletGroup {
  readonly slide: SlideKey;
  /** The piece's spTree path. */
  readonly piece: readonly number[];
  readonly first: number;
  readonly last: number;
  readonly items: readonly BulletItem[];
}

/** One unit of a body: a bullet group, or a run of plain paragraphs. first and last include joined empty ones. */
export interface BodyUnit {
  readonly first: number;
  readonly last: number;
  readonly group: BulletGroup | null;
}

/** A paragraph with nothing a viewer sees: no character, field or equation. */
export function isEmptyParagraph(p: ParagraphModel): boolean {
  return p.runs.every((r) => r.kind === "text" && r.text === "");
}

function nest(paragraphs: readonly ParagraphModel[], first: number, last: number): BulletItem[] {
  interface Open {
    readonly level: number;
    readonly children: BulletItem[];
  }
  const top: BulletItem[] = [];
  const stack: Open[] = [];
  for (let i = first; i <= last; i++) {
    const level = paragraphs[i]?.level ?? 1;
    while ((stack.at(-1)?.level ?? 0) >= level) stack.pop();
    const children: BulletItem[] = [];
    (stack.at(-1)?.children ?? top).push({ paragraph: i, level, children });
    stack.push({ level, children });
  }
  return top;
}

/** Whether each paragraph of the piece's body is in a group. */
function membership(deck: DeckModel, slide: SlideModel, path: readonly number[]): boolean[] {
  const body = pieceAt(slide.pieces, path)?.text;
  if (body == null) return [];
  return body.paragraphs.map(
    (p, i) =>
      !isEmptyParagraph(p) &&
      (p.level >= 2 || effectivePara(deck, slide, { piece: path }, i).bullet.kind !== "none"),
  );
}

export function bulletGroups(
  deck: DeckModel,
  slide: SlideModel,
  path: readonly number[],
): BulletGroup[] {
  const paragraphs = pieceAt(slide.pieces, path)?.text?.paragraphs ?? [];
  const inGroup = membership(deck, slide, path);
  const out: BulletGroup[] = [];
  for (let i = 0; i < inGroup.length; i++) {
    if (inGroup[i] !== true) continue;
    let last = i;
    while (inGroup[last + 1] === true) last++;
    out.push({
      slide: slide.key,
      piece: path,
      first: i,
      last,
      items: nest(paragraphs, i, last),
    });
    i = last;
  }
  return out;
}

/** The body's units in order. A body whose paragraphs are all empty is one plain unit; one with none has none. */
export function bodyUnits(deck: DeckModel, slide: SlideModel, path: readonly number[]): BodyUnit[] {
  const paragraphs = pieceAt(slide.pieces, path)?.text?.paragraphs ?? [];
  const groups = bulletGroups(deck, slide, path);
  const runs: { first: number; last: number; group: BulletGroup | null; empty: boolean }[] = [];
  let at = 0;
  for (const g of [...groups, null]) {
    const end = g === null ? paragraphs.length : g.first;
    if (at < end)
      runs.push({
        first: at,
        last: end - 1,
        group: null,
        empty: paragraphs.slice(at, end).every(isEmptyParagraph),
      });
    if (g !== null) {
      runs.push({ first: g.first, last: g.last, group: g, empty: false });
      at = g.last + 1;
    }
  }
  if (runs.length > 0 && runs.every((r) => r.empty))
    return [{ first: 0, last: paragraphs.length - 1, group: null }];
  const units: BodyUnit[] = [];
  let lead: { first: number } | null = null;
  for (const r of runs) {
    const prev = units.at(-1);
    if (r.empty && prev !== undefined) units[units.length - 1] = { ...prev, last: r.last };
    else if (r.empty) lead = { first: r.first };
    else {
      units.push({ first: lead?.first ?? r.first, last: r.last, group: r.group });
      lead = null;
    }
  }
  return units;
}
