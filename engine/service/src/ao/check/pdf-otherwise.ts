// Whether two versions of a PDF differ in what their pages show or do, asked where no line tells what changed between
// them. A program that only saves a PDF again writes its objects otherwise and draws the same things in the same places.
import { linksOf, type PdfRead } from "./pdf-things.ts";

type Box = readonly [number, number, number, number];
/** One thing a page has: what it is, and where it stands, in points. */
interface Shown {
  readonly is: string;
  readonly at: Box;
}
/** How far apart two programs may set one thing, in points. */
const NEAR = 2;

const boxOf = (r: { readonly x0: number; readonly top: number; readonly x1: number; readonly bottom: number }): Box => [r.x0, r.top, r.x1, r.bottom];

/** What the file shows, page by page, and past them what its form asks and its list of contents leads to. */
function shownIn(read: PdfRead): Shown[][] {
  const { pages, notes, form, outline } = read.model;
  const links = linksOf(read);
  const index = new Map(pages.map((p, k) => [p.key, k] as const));
  const titles = (items: typeof outline): string[] => items.flatMap((i) => [i.title, ...titles(i.children)]);
  const nowhere: Box = [0, 0, 0, 0];
  return [
    ...pages.map((p) => [
      { is: `page ${p.rotate}`, at: p.boxes.crop },
      ...p.images.map((i) => ({ is: `picture ${i.px.w} ${i.px.h}`, at: boxOf(i.rect) })),
      ...p.fills.map((f) => ({ is: `fill ${f.color}`, at: boxOf(f) })),
      ...p.strokes.map((s) => ({ is: `stroke ${s.color}`, at: boxOf(s) })),
      ...p.lines.map((l) => ({ is: `line ${l.text}`, at: boxOf(l.rect) })),
      ...notes.filter((n) => n.page === p.key).map((n) => ({ is: `note ${n.kind} ${n.author ?? ""} ${n.text ?? ""}`, at: boxOf(n.rect) })),
      ...links.filter((l) => l.on === p && l.box !== null).map((l) => ({ is: `link ${l.to === null ? l.words : String(index.get(l.to.key))}`, at: l.box === null ? nowhere : boxOf(l.box) })),
    ]),
    (form?.fields ?? []).map((f) => ({ is: `field ${f.fullName} ${f.kind} ${f.maxLen ?? ""} ${f.choices.map((c) => c.shown).join("|")} ${JSON.stringify(f.flags)}`, at: nowhere })),
    titles(outline).map((t) => ({ is: `title ${t}`, at: nowhere })),
  ];
}

/** Whether each of `a` stands in `b` too, and no other. */
function alike(a: readonly Shown[], b: readonly Shown[]): boolean {
  if (a.length !== b.length) return false;
  const left = Map.groupBy(b, (s) => s.is);
  return a.every((s) => {
    const same = left.get(s.is) ?? [];
    const k = same.findIndex((o) => o.at.every((n, i) => Math.abs(n - (s.at[i] ?? 0)) <= NEAR));
    if (k !== -1) same.splice(k, 1);
    return k !== -1;
  });
}

export function pdfOtherwise(was: PdfRead, now: PdfRead): boolean {
  const [a, b] = [shownIn(was), shownIn(now)];
  return a.length !== b.length || a.some((shown, k) => !alike(shown, b[k] ?? []));
}

/** Whether a page, the form or the list of contents that `b` has otherwise than `a`, the version before, stands in `c`, the one after, as `a` has it. */
export function pdfSetBack(a: PdfRead, b: PdfRead, c: PdfRead): boolean {
  const [was, by, now] = [a, b, c].map(shownIn) as [Shown[][], Shown[][], Shown[][]];
  return was.length === by.length && was.length === now.length && was.some((shown, k) => !alike(shown, by[k] ?? []) && alike(shown, now[k] ?? []));
}
