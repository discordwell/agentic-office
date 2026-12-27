// Words a change put in the place of others on a PDF's page, as a script does that takes a word out and writes the new
// one over the gap: each with its look and the look of those it replaced. A page set anew, whose words nearly all stand
// elsewhere, has none, and a line in letters of several looks tells nothing of the new ones'.
import type { ObjRef } from "@agentic-office/types";
import { fontFrom } from "../../core/pdf/fill/fonts.ts";
import { styleBy } from "../../core/pdf/print/look.ts";
import { nameKey, nameless, withTwins } from "../../core/pdf/print/shelf.ts";
import type { ObjectDoc } from "../../core/pdf/objects/index.ts";
import type { PageModel, TextLine } from "../../core/pdf/read/index.ts";
import { onceFor } from "./once-for.ts";
import { pagesNow, type PdfRead } from "./pdf-things.ts";

export interface WordLook {
  /** The font's name in the file, without the mark of a part. */
  readonly font: string;
  readonly size: number;
  readonly bold: boolean;
  readonly italic: boolean;
  /** "#rrggbb". */
  readonly colour: string;
  /** Its baseline, down the page as it is shown. */
  readonly base: number;
}
export interface PutIn {
  readonly page: PageModel;
  readonly text: string;
  readonly was: WordLook;
  readonly now: WordLook;
  /** Whether other words of the old line still stand where they did. */
  readonly amid: boolean;
  /** Whether they are the words they replaced, said again. */
  readonly again: boolean;
}

/** Whether two fonts are of two faces, and neither the other's twin in width and drawing. */
export const facesApart = (a: string, b: string): boolean => !withTwins(a).some((f) => nameKey(f) === nameKey(b));

/** The families one of a face can be set in, itself first. */
export const familiesOf = (font: string): string[] => withTwins(font);

interface Word {
  readonly text: string;
  readonly x0: number;
  readonly x1: number;
  readonly look: WordLook;
}

/** Two places nearer than this, in points, are one. */
const [ALONG, ACROSS] = [1.2, 0.6];
/** The share of a page's words that stand where they stood, below which it was set anew. */
const STANDS = 0.5;
/** Letters this many times as large as those under them are a mark set over the page, no word of its line. */
const LARGER = 1.6;
/** A word that shares more of its place than this with another is printed over it, which is another fault. */
const OVER = 0.5;

const sameLook = (a: WordLook, b: WordLook): boolean =>
  a.font === b.font && a.bold === b.bold && a.colour === b.colour && Math.abs(a.size - b.size) < 0.3 && Math.abs(a.base - b.base) < ACROSS;

/** What a font's name in the file and its descriptor say of it. */
interface Face {
  readonly name: string;
  readonly bold: boolean;
  readonly italic: boolean;
}
export type Faces = (ref: ObjRef | null) => Face;

export function facesOf(doc: ObjectDoc): Faces {
  const faces = new Map<ObjRef | null, Face>();
  return (ref) => {
    const had = faces.get(ref);
    if (had !== undefined) return had;
    const font = ref === null ? null : fontFrom(doc, "F", { t: "ref", v: ref });
    const name = (font?.baseFont ?? "").replace(/^[A-Z]{6}\+/u, "");
    const face = { name, bold: /bold|black|heavy/iu.test(name), italic: font !== null && styleBy(doc, font, false).italic };
    faces.set(ref, face);
    return face;
  };
}

/** The words of a page's level line, letters of one look side by side as one: two words over one another stay two. */
function wordsIn(line: PageModel["lines"][number], faceOf: Faces): Word[] {
  const out: Word[] = [];
  let open: number[] = [];
  for (const s of line.spans) {
    const face = faceOf(s.font);
    const look = { font: face.name, size: s.size, bold: s.bold || face.bold, italic: face.italic, colour: s.color, base: line.base - s.rise };
    const alike = (k: number): boolean => sameLook(out[k]?.look ?? look, look);
    for (let k = 0; k < s.text.length; k++) {
      const [ch, x0, x1] = [s.text[k] ?? "", s.xs[2 * k] ?? 0, s.xs[2 * k + 1] ?? 0];
      if (ch.trim() === "") {
        open = open.filter((o) => !alike(o));
        continue;
      }
      const at = open.find((o) => alike(o) && Math.abs(x0 - (out[o]?.x1 ?? 0)) < 0.2 * s.size);
      const last = at === undefined ? undefined : out[at];
      if (at === undefined || last === undefined) open.push(out.push({ text: ch, x0, x1, look }) - 1);
      else out[at] = { ...last, text: last.text + ch, x1 };
    }
  }
  return out;
}

/** The level words of a page a reader sees. */
const wordsOn = (page: PageModel, faceOf: Faces): Word[] =>
  page.lines.filter((l) => l.dir === 0 && l.aslant !== true && !l.invisible).flatMap((l) => wordsIn(l, faceOf));

const level = (a: Word, b: Word): boolean => Math.abs(a.look.base - b.look.base) < 0.6 * Math.max(a.look.size, b.look.size);
/** The share of the narrower of two words that lies over the other, along the line. */
const over = (a: Word, b: Word): number => (Math.min(a.x1, b.x1) - Math.max(a.x0, b.x0)) / Math.min(a.x1 - a.x0, b.x1 - b.x0);

/** A text without the stop behind it, which may stand there still, and in one piece: bold figures may be read as parted, "1 4 May". */
const bare = (t: string): string => t.replace(/\s+|[.,;:)]+$/gu, "");
/** The same word where it went, near a new one's place. */
const sameThere = (n: Word, gone: readonly Word[]): Word | undefined => gone.find((o) => bare(o.text) === bare(n.text) && level(o, n) && Math.abs(o.x0 - n.x0) < 3 * n.look.size);

/** The look the words that went from a new word's place all had, and those that stay beside it; null where they part. */
function lookThere(n: Word, gone: readonly Word[], kept: readonly Word[]): WordLook | null {
  const same = sameThere(n, gone);
  const there = same === undefined ? gone.filter((o) => level(o, n) && over(o, n) > 0.2) : [same];
  const [first] = there;
  if (first === undefined || n.look.size > LARGER * first.look.size) return null;
  const beside = kept.filter((k) => Math.abs(k.look.base - first.look.base) < ACROSS && Math.max(k.x0 - n.x1, n.x0 - k.x1) < 0.8 * first.look.size);
  return [...there, ...beside].every((o) => sameLook(o.look, first.look)) ? first.look : null;
}

/** The words put in on a page, those side by side that look alike as one. */
function putInOn(page: PageModel, before: readonly Word[], after: readonly Word[]): PutIn[] {
  const at = (w: Word): string => `${w.text} ${Math.round(w.look.base / 4)}`;
  const near = (a: Word, b: Word): boolean => a.text === b.text && Math.abs(a.x0 - b.x0) < ALONG && Math.abs(a.look.base - b.look.base) < ACROSS && sameLook(a.look, b.look);
  const standing = (from: readonly Word[], of: readonly Word[]): Set<Word> => {
    const by = Map.groupBy(of, at);
    return new Set(from.filter((w) => [-1, 0, 1].some((d) => (by.get(`${w.text} ${Math.round(w.look.base / 4) + d}`) ?? []).some((o) => near(o, w)))));
  };
  const [stood, stands] = [standing(before, after), standing(after, before)];
  if (stood.size < STANDS * before.length) return [];
  const [gone, kept] = [before.filter((w) => !stood.has(w)), after.filter((w) => stands.has(w))];
  const out: (PutIn & { readonly x1: number })[] = [];
  for (const n of after) {
    if (stands.has(n) || !/[\p{L}\p{N}]/u.test(n.text) || after.some((o) => o !== n && level(o, n) && over(o, n) > OVER)) continue;
    const was = lookThere(n, gone, kept);
    if (was === null) continue;
    const amid = kept.some((k) => Math.abs(k.look.base - was.base) < ACROSS);
    const again = sameThere(n, gone) !== undefined;
    const last = out.at(-1);
    if (last !== undefined && sameLook(last.now, n.look) && sameLook(last.was, was) && n.x0 >= last.x1 && n.x0 - last.x1 < n.look.size)
      out[out.length - 1] = { ...last, text: `${last.text} ${n.text}`, again: last.again && again, x1: n.x1 };
    else out.push({ page, text: n.text, was, now: n.look, amid, again, x1: n.x1 });
  }
  const lineAt = ({ base }: WordLook): string => gone.filter((o) => Math.abs(o.look.base - base) < ACROSS).map((o) => o.text).join("");
  return out.map((p) => ({ ...p, again: p.again || bare(p.text) === bare(lineAt(p.was)) }));
}

/** A line that tells by its place whether a file was set anew has as many letters, and as many of them moved in one that was; one that stands is off by less, in points. */
const [TELLS, MOVED, OFF] = [8, 2, 1.5];
interface Told {
  readonly page: PageModel;
  readonly line: TextLine;
  readonly font: string;
  readonly size: number;
}
/** The lines that a file has once. */
function singled({ doc, model }: PdfRead): Map<string, Told> {
  const faceOf = facesOf(doc);
  const told = ({ text, spans: [first], invisible }: TextLine): boolean => first !== undefined && !invisible && text.trim().length >= TELLS;
  const lines = model.pages.flatMap((page) => page.lines.filter(told).map((line): Told => ({ page, line, font: faceOf(line.spans[0]?.font ?? null).name, size: line.spans[0]?.size ?? 0 })));
  return new Map([...Map.groupBy(lines, (l) => l.line.text.trim())].flatMap(([text, [first, ...more]]) => (first === undefined || more.length > 0 ? [] : [[text, first] as const])));
}
/**
 * Whether the program that a file came from set it anew: lines moved on their pages and look as they did, as under a
 * text that grew. A script that writes on finished pages leaves the others where they are, or writes them in its own
 * letters; in a file set anew the words that stand somewhere now took no others' place.
 */
export const isSetAnew: (was: PdfRead, now: PdfRead) => boolean = onceFor((was: PdfRead, now: PdfRead): boolean => {
  const [{ to }, has] = [pagesNow(was.model, now.model), singled(now)];
  const moved = [...singled(was)].filter(([text, { page, line, font, size }]) => {
    const n = has.get(text);
    const isOther = n !== undefined && n.font !== font && ![n.font, font].some((f) => f === "" || nameless(f));
    if (n === undefined || to.get(page) !== n.page || isOther || Math.abs(n.size - size) > 0.3) return false;
    return Math.abs(n.line.base - line.base) > OFF || Math.abs(n.line.rect.x0 - line.rect.x0) > OFF;
  });
  return moved.length >= MOVED;
});

/** The words `now` prints in the place of others `was` printed, where the fonts of both can be told. */
export function putIn(was: PdfRead, now: PdfRead): PutIn[] {
  if (isSetAnew(was, now)) return [];
  const [old, own] = [facesOf(was.doc), facesOf(now.doc)];
  return [...pagesNow(was.model, now.model).to]
    .flatMap(([a, b]) => putInOn(b, wordsOn(a, old), wordsOn(b, own)))
    .filter((p) => [p.was.font, p.now.font].every((f) => f !== "" && !nameless(f)));
}
