// What a line draws otherwise than before though its words say nothing of it: a picture of another size, another picture
// in the same frame, or other figures in a chart. Worked out from the two files alone, not from what was asked.
import { frameOf, imageIdOf, partBytes, relationshipsOf, samePart, viewOf } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import type { Laid, Layout } from "../layout.ts";
import { chartOtherwise } from "./chart-drawn.ts";
import { chartsOn } from "./charts.ts";
import { listLines, listOtherwise } from "./listed.ts";
import { picturesOn, type PictureAt } from "./pictures.ts";

/** The part that holds a picture's file; null for one of none. */
function partOf(layout: Layout, p: PictureAt): PartName | null {
  const story = viewOf(layout.doc).wdoc.stories.find((s) => s.scope === p.line.scope);
  const frame = story === undefined ? null : frameOf(story.named, p.el);
  const id = story === undefined || frame === null ? null : imageIdOf(story.named, frame);
  return story === undefined || id === null ? null : (relationshipsOf(layout.doc, story.part).find((r) => r.id === id)?.part ?? null);
}

/** Whether two pictures show the same file, whatever its part is called. */
function sameFile(before: Layout, p: PictureAt, after: Layout, q: PictureAt): boolean {
  const [a, b] = [partOf(before, p), partOf(after, q)];
  if (a === null || b === null) return a === b;
  if (a === b && (samePart(before.doc, after.doc, a) || partBytes(before.doc, a) === undefined)) return true;
  const [old, now] = [partBytes(before.doc, a), partBytes(after.doc, b)];
  return old?.ok === true && now?.ok === true && old.bytes.length === now.bytes.length && old.bytes.every((x, i) => x === now.bytes[i]);
}

/** What a chart draws otherwise, under its title; none for a picture that is no chart. */
function chartSaid(before: Layout, p: PictureAt, after: Layout, q: PictureAt, name: string): string[] {
  const of = (layout: Layout, x: PictureAt) => chartsOn(layout).get(x.line)?.find((c) => c.picture.id === x.picture.id)?.chart;
  const [was, now] = [of(before, p), of(after, q)];
  if (was === undefined || now === undefined) return [];
  const said = chartOtherwise(was, now);
  return said.length === 0 ? [] : [`${name}${was.title === null ? "" : ` "${was.title}"`}: ${said.join(" · ")}`];
}

const size = ({ picture: p }: PictureAt): string => `${p.width} × ${p.height} pt`;

/** The lines of a file that draw or list something their words do not say whole. */
export const drawingLines = (layout: Layout): Iterable<Laid> => new Set([...picturesOn(layout).keys(), ...listLines(layout)]);

/** What `now` draws or lists otherwise than `was`, in words; null for nothing, or where a picture came or went. */
export function drawnOtherwise(before: Layout, was: Laid, after: Layout, now: Laid): string | null {
  const list = listOtherwise(before, was, after, now);
  if (list !== null) return list;
  const [old, own] = [picturesOn(before).get(was) ?? [], picturesOn(after).get(now) ?? []];
  if (old.length !== own.length) return null;
  const said = old.flatMap((p, k) => {
    const q = own[k] as PictureAt;
    const name = old.length === 1 ? q.picture.kind : `${q.picture.kind} ${k + 1}`;
    return [
      ...(size(p) === size(q) ? [] : [`${name} ${size(p)} → ${size(q)}`]),
      ...(sameFile(before, p, after, q) ? [] : [`${name} → another picture`]),
      ...chartSaid(before, p, after, q, name),
      // An alt text too long for the line shows only its start there.
      ...(p.picture.alt === q.picture.alt || was.text !== now.text ? [] : [`${name} → another alt text`]),
    ];
  });
  return said.length === 0 ? null : said.join(" · ");
}
