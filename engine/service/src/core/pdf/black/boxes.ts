// The boxes that are black over some letters: one for those of a line, or as many as follow a slanted one.
import type { Rect } from "@agentic-office/types";
import { farApart, type Char } from "./letters.ts";

const area = (r: Rect): number => Math.max(0, r.x1 - r.x0) * Math.max(0, r.bottom - r.top);
const around = (a: Rect, b: Rect): Rect => ({ x0: Math.min(a.x0, b.x0), top: Math.min(a.top, b.top), x1: Math.max(a.x1, b.x1), bottom: Math.max(a.bottom, b.bottom) });

/** Whether a letter leans, by more than a page that was laid askew on a scanner. */
const leans = ({ angle }: Char): boolean => Math.abs((((angle % 90) + 90) % 90) - 45) < 40;
/** How far under its line and over it a letter reaches, of its size. */
const [FOOT, HEAD] = [0.2, 0.75];

/** Boxes that make up the slanted strip some letters of one line stand in: none of them reaches over a letter beside it. `next`: the character after them. */
function stripOf(line: readonly Char[], next: Char | undefined): Rect[] {
  const [first, last] = [line[0], line.at(-1)];
  if (first === undefined || last === undefined) return [];
  const middle = (c: Char): { x: number; y: number } => ({ x: (c.rect.x0 + c.rect.x1) / 2, y: (c.rect.top + c.rect.bottom) / 2 });
  const long = Math.hypot(last.origin.x - first.origin.x, last.origin.y - first.origin.y);
  if (long < 0.01) return line.map((c) => c.rect);
  const [ux, uy] = [(last.origin.x - first.origin.x) / long, (last.origin.y - first.origin.y) / long];
  // A letter ends as far behind its middle as it begins before it.
  const own = long + 2 * ((middle(last).x - last.origin.x) * ux + (middle(last).y - last.origin.y) * uy);
  const [dx, dy] = [(next?.origin.x ?? 0) - first.origin.x, (next?.origin.y ?? 0) - first.origin.y];
  const [on, off] = [dx * ux + dy * uy, dx * uy - dy * ux];
  const end = next !== undefined && on > long + 0.01 && Math.abs(off) < 0.1 * last.size ? Math.min(own, on) : own;
  const size = Math.max(...line.map((c) => c.size));
  const at = (along: number, up: number): { x: number; y: number } => ({ x: first.origin.x + along * ux + up * size * uy, y: first.origin.y + along * uy - up * size * ux });
  const corners = [at(0, -FOOT), at(end, -FOOT), at(end, HEAD), at(0, HEAD)];
  const [top, bottom] = [Math.min(...corners.map((p) => p.y)), Math.max(...corners.map((p) => p.y))];
  const count = Math.min(200, Math.ceil(bottom - top));
  return Array.from({ length: count }, (_, k) => k).flatMap((k): Rect[] => {
    const [from, to] = [k, k + 1].map((n) => top + (n * (bottom - top)) / count) as [number, number];
    const y = (from + to) / 2;
    const xs = corners.flatMap((p, i) => { const q = corners[(i + 1) % 4] ?? p; return (p.y <= y) === (q.y <= y) ? [] : [p.x + ((y - p.y) / (q.y - p.y)) * (q.x - p.x)]; });
    // Each reaches a little over the next, so that nothing shines through between them.
    return xs.length < 2 ? [] : [{ x0: Math.min(...xs), x1: Math.max(...xs), top: from, bottom: to + 0.02 }];
  });
}

/** The boxes round letters, one for those of a line; where the line is slanted, as many as follow it. */
export function boxesOf(chars: readonly Char[], hit: readonly number[]): Rect[] {
  const out: { box: Rect; ink: number }[] = [];
  const slanted: { readonly line: Char[]; next: Char | undefined }[] = [];
  for (const i of new Set(hit)) {
    const c = chars[i];
    if (c === undefined) continue;
    if (leans(c)) {
      const [strip, before] = [slanted.at(-1), slanted.at(-1)?.line.at(-1)];
      if (strip !== undefined && before !== undefined && before.angle === c.angle && !farApart(before, c)) [strip.next] = [chars[i + 1], strip.line.push(c)];
      else slanted.push({ line: [c], next: chars[i + 1] });
      continue;
    }
    const last = out.at(-1);
    const size = Math.max(4, c.size);
    const box = last === undefined ? c.rect : around(last.box, c.rect);
    const near = last !== undefined && area(box) <= 2.5 * (last.ink + area(c.rect)) && Math.min(Math.max(c.rect.x0 - last.box.x1, last.box.x0 - c.rect.x1), Math.max(c.rect.top - last.box.bottom, last.box.top - c.rect.bottom)) < size;
    if (last !== undefined && near) out[out.length - 1] = { box, ink: last.ink + area(c.rect) };
    else out.push({ box: c.rect, ink: area(c.rect) });
  }
  return [...out.map((o) => o.box), ...slanted.flatMap((x) => stripOf(x.line, x.next))];
}
