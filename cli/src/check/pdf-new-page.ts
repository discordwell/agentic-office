// A page put into a finished PDF that is plainly not set like the pages beside it, as a script draws it with measures of
// its own: its text starts further in, its heading and its footer stand elsewhere, its letters are of another size or
// grey, and the contents do not list it. Named once, with the measures to set. A page that is another kind on purpose,
// a cover, an annex, a page of another document, is not: only one that carries on the file's own lines or numbers is.
import { cut, facesApart, newPages, sectionsOf, titled, type Finding, type HeadSet, type Margin, type NewPage, type PageSet, type Sections } from "@agentic-office/service/ao/check";
import type { PdfLook } from "./parts.ts";
import { rowsOf } from "./pdf-pages.ts";

/** What is off, in words, and how plainly the eye sees it. */
interface Off {
  readonly says: string;
  readonly plain: 1 | 2;
}
/** How plain it must be in all: one thing seen at once, or two that are only just seen. */
const PLAIN = 2;

const points = (n: number): string => `${Math.round(n * 2) / 2} pt`;

/** What the pages beside agree on, all but one of four or more; null where they do not. */
function agreed<T, V>(pages: readonly T[], of: (p: T) => V | null, same: (a: V, b: V) => boolean): V | null {
  const all = pages.map(of).filter((v) => v !== null);
  const [best] = all.map((v) => ({ v, n: all.filter((o) => same(o, v)).length })).toSorted((a, b) => b.n - a.n);
  return best !== undefined && best.n >= 2 && best.n >= (pages.length >= 4 ? pages.length - 1 : pages.length) ? best.v : null;
}
const within = (most: number) => (a: number, b: number): boolean => Math.abs(a - b) <= most;
const same = <T>(a: T, b: T): boolean => a === b;

/** The most that one part of two colours differs, from 0 to 255. */
const shade = (a: string, b: string): number => Math.max(...[1, 3, 5].map((k) => Math.abs(Number.parseInt(a.slice(k, k + 2), 16) - Number.parseInt(b.slice(k, k + 2), 16))));
/** Greys this far apart are seen to be two. */
const GREY = 40;

const measured = (name: string, has: number, theirs: number | null, seen: number, plain: number): Off[] =>
  theirs === null || Math.abs(has - theirs) < seen ? [] : [{ says: `${name} ${points(has)}, theirs ${points(theirs)}`, plain: Math.abs(has - theirs) >= plain ? 2 : 1 }];

function textOff(set: PageSet, beside: readonly PageSet[]): Off[] {
  const edge = set.onEdge >= 3 ? agreed(beside, (p) => p.edge, within(2)) : null;
  const colour = agreed(beside, (p) => p.colour, same);
  const font = agreed(beside, (p) => p.font, same);
  return [
    ...measured("its text starts at", set.edge, edge, 6, 12).map((o) => ({ ...o, says: `${o.says} from the left edge` })),
    ...measured("its letters are", set.size, agreed(beside, (p) => p.size, within(0.2)), 0.6, 1.5),
    ...(colour !== null && shade(colour, set.colour) >= GREY ? [{ says: `its text is ${set.colour}, theirs ${colour}`, plain: 1 as const }] : []),
    ...(font !== null && font !== "" && set.font !== "" && facesApart(font, set.font) ? [{ says: `its text is in ${set.font}, theirs in ${font}`, plain: 1 as const }] : []),
  ];
}

function headingOff(set: PageSet, beside: readonly PageSet[]): Off[] {
  const { head } = set;
  const heads = beside.filter((p) => p.head !== null);
  if (head === null || heads.length < 2) return [];
  const of = <V>(get: (h: HeadSet) => V, alike: (a: V, b: V) => boolean): V | null => agreed(heads, (p) => (p.head === null ? null : get(p.head)), alike);
  const colour = of((h) => h.colour, same);
  const bold = of((h) => h.bold, same);
  return [
    ...measured("its heading is", head.size, of((h) => h.size, within(0.3)), 0.9, 3),
    ...measured("its heading stands", head.down, of((h) => h.down, within(2)), 6, 15).map((o) => ({ ...o, says: `${o.says} from the top` })),
    ...(colour !== null && shade(colour, head.colour) >= GREY ? [{ says: `its heading is ${head.colour}, theirs ${colour}`, plain: 1 as const }] : []),
    ...(bold !== null && bold !== head.bold ? [{ says: `its heading is ${bold ? "not bold" : "bold"}`, plain: 1 as const }] : []),
  ];
}

/** What tells one file's line from another's: a page's number alone does not. */
const WORD = /\p{L}{3}/u;
const sameMargin = (a: Margin, b: Margin): boolean => a.row === b.row && a.words === b.words && Math.abs(a.off - b.off) <= 1.5 && (Math.abs(a.x0 - b.x0) <= 3 || Math.abs(a.x1 - b.x1) <= 3);

/** The header, the footer, or a rule in a margin, that all the pages beside have, against the page's own. */
function marginOff(name: string, theirs: readonly Margin[], own: readonly Margin[], row: Margin["row"]): Off[] {
  const pairs = theirs.map((m) => ({ m, o: own.filter((x) => x.row === row && x.words === m.words).toSorted((a, b) => Math.abs(a.off - m.off) - Math.abs(b.off - m.off))[0] }));
  const lacks = pairs.filter((p) => p.o === undefined).map((p) => p.m);
  const both = pairs.flatMap(({ m, o }) => (o === undefined ? [] : [{ m, o }]));
  const [first] = both;
  if (theirs.length === 0) return [];
  const words = lacks.map((m) => m.text).filter((t) => t !== "").join(" … ");
  const none: Off[] = lacks.length === 0 || (words !== "" && !WORD.test(words)) ? [] : [{ says: `it has no ${name}${words === "" ? "" : ` like "${cut(words, 40)}"`}`, plain: words === "" ? 1 : 2 }];
  if (first === undefined) return none;
  const across = (ms: readonly Margin[]): [number, number] => [Math.min(...ms.map((m) => m.x0)), Math.max(...ms.map((m) => m.x1))];
  const [[x0, x1], [t0, t1]] = [across(both.map((p) => p.o)), across(both.map((p) => p.m))];
  const wide = both.some(({ m, o }) => (m.words === "" ? Math.max : Math.min)(Math.abs(o.x0 - m.x0), Math.abs(o.x1 - m.x1)) >= 6);
  return [
    ...none,
    ...measured(`its ${name} stands`, first.o.off, first.m.off, 4, 8).map((o) => ({ ...o, says: `${o.says} from the ${row === "top" ? "top" : "foot"}` })),
    ...(wide ? [{ says: `its ${name} runs from ${points(x0)} to ${points(x1)} across, theirs from ${points(t0)} to ${points(t1)}`, plain: 1 as const }] : []),
  ];
}

/** What runs in the margins of the pages beside and stands elsewhere on the page, or is not there. */
function marginsOff(set: PageSet, beside: readonly PageSet[]): Off[] {
  const theirs = (beside[0]?.margins ?? []).filter((m) => agreed(beside, (p) => p.margins.find((o) => sameMargin(o, m)) ?? null, sameMargin) !== null);
  return (["top", "bottom"] as const).flatMap((row) => {
    const here = theirs.filter((m) => m.row === row);
    const name = row === "top" ? "header" : "footer";
    return [...marginOff(name, here.filter((m) => m.words !== ""), set.margins, row), ...marginOff(`rule at the ${row === "top" ? "top" : "foot"}`, here.filter((m) => m.words === "").slice(0, 1), set.margins, row)];
  });
}

/** Words a page of another document, or an extra one, starts with. */
const ANNEX = /^\W*(?:annex|appendix|attachment|schedule|enclosure|exhibit|anhang|anlage|annexe|anexo|allegato|bijlage|bilag|bilaga)\b/iu;

/** Whether the page carries on the file: its heading counts on from the one before or to the one after, or a list names it, or the file's lines run on it, in the file's own letters. `row`: the new pages it stands among. */
function belongs({ at, set, beside }: NewPage, row: readonly number[], sections: Sections, isNew: (page: number) => boolean): boolean {
  if (set.head !== null && ANNEX.test(set.head.text)) return false;
  // Of the lists of the old pages: a document put in whole brings contents and bookmarks of its own.
  if (sections.entries.some((e) => e.on !== null && !isNew(e.on) && e.of?.page === at)) return true;
  const numbered = sections.headings.filter((h) => h.number !== "" && !h.number.includes("."));
  const own = numbered.filter((h) => row.includes(h.page));
  const [first, last] = [own[0], own.at(-1)];
  const others = numbered.filter((h) => !isNew(h.page));
  const [before, after] = [others.findLast((h) => h.page < at), others.find((h) => h.page > at)];
  const counts = first !== undefined && (Number(before?.number) === Number(first.number) - 1 || [0, 1].includes(Number(after?.number) - Number(last?.number)));
  if (first !== undefined && before !== undefined && !counts) return false;
  const runs = set.margins.some((m) => WORD.test(m.words) && beside.some((p) => p.margins.some((o) => o.words === m.words)));
  const alike = beside.some((p) => !facesApart(p.font, set.font));
  return [counts, runs, alike].filter(Boolean).length >= 2;
}

/** The page of the contents that lists every section that starts a page like this one, and not this one; null for none. */
function unlistedOn({ at, set }: NewPage, { headings, entries }: Sections, words: (page: number) => string): number | null {
  if (set.head === null) return null;
  const own = titled(set.head.text.replace(/\s+/gu, " "));
  const starts = [...Map.groupBy(headings, (h) => h.page)].flatMap(([page, hs]) => (hs[0] === undefined || page === at ? [] : [hs[0]]));
  return (
    [...Map.groupBy(entries.filter((e) => e.on !== null && e.on < at), (e) => e.on)].flatMap(([on, es]) => {
      const like = starts.filter((h) => on !== null && h.page > on && (h.number === "") === (own.number === ""));
      const all = like.length >= 3 && like.every((h) => es.some((e) => e.of === h));
      return on !== null && all && own.key !== "" && !words(on).includes(own.key) ? [on] : [];
    })[0] ?? null
  );
}

export function unlikeBeside({ was, now }: PdfLook): Finding[] {
  const put = was === null ? [] : newPages(was, now);
  if (put.length === 0) return [];
  const sections = sectionsOf(now);
  const words = (page: number): string => titled(now.model.pages[page]?.lines.map((l) => l.text).join(" ") ?? "").key;
  const rows = rowsOf(put.map((p) => p.at));
  const isNew = (page: number): boolean => put.some((p) => p.at === page);
  return put.filter((p) => belongs(p, rows.find((r) => r.includes(p.at)) ?? [p.at], sections, isNew)).flatMap((p): Finding[] => {
    const on = unlistedOn(p, sections, words);
    const off = [...textOff(p.set, p.beside), ...headingOff(p.set, p.beside), ...marginsOff(p.set, p.beside)];
    const unlisted = on === null ? [] : [`the contents on page ${on + 1} do not list "${cut(p.set.head?.text ?? "", 40)}"`];
    const plain = off.reduce((n, o) => n + o.plain, 0) >= PLAIN ? off.map((o) => o.says) : [];
    if (plain.length + unlisted.length === 0) return [];
    const fix = [...(plain.length === 0 ? [] : ["unless another look was asked for, set it with their measures"]), ...(on === null ? [] : [`write its line in the contents, with page ${sections.numbers.of(p.at) ?? p.at + 1}`])].join(", and ");
    return [
      {
        key: `unlike beside ${wordsKey(p)}`,
        at: `page ${p.at + 1}`,
        seen: `${plain.length === 0 ? "" : `this new page is not set like the pages beside it: ${plain.join("; ")}`}${plain.length > 0 && unlisted.length > 0 ? "; " : ""}${unlisted.join("")}${plain.length === 0 ? ", where every other section is there" : ""}`,
        fix: `${fix.slice(0, 1).toUpperCase()}${fix.slice(1)}`,
        rank: 2,
      },
    ];
  });
}
const wordsKey = ({ at, set }: NewPage): string => set.head?.text ?? String(at);
