// The edits of a call that black something out: words wherever the file has them, or what stands under boxes. They are
// made last, on the file as the other edits leave it, and either all of what they name is gone from it or nothing is done.
import { blackOut, ENDED, lettered, othersIn, saidBesides, Telling, wordsAt, wordsOver, type BlackRefusal, type Copy, type How, type Lettered, type Place, type Spot } from "@agentic-office/service/core/pdf/black";
import { forbiddenFor } from "@agentic-office/service/core/pdf/fill";
import { displaySize, keptReads, pageTree, type PageModel } from "@agentic-office/service/core/pdf/read";
import { readOnce } from "@agentic-office/service/session/pdf";
import type { EngineDoc } from "@agentic-office/contracts";
import type { Rect } from "@agentic-office/types";
import type { Box, Note, Refusal } from "../types.ts";
import { aboutOf } from "./about.ts";
import { boxOf, linesOf, pageName, printedOn, saidBy } from "./lines.ts";
import { shown, type Raw } from "./marks.ts";
import { readOf, type Read } from "./open.ts";
import { facesOf, pairPages, unlike } from "./same-pages.ts";
import { namesOf, refusalOf, refuse } from "./said.ts";

/** What one edit blacks out, a text of it or its boxes; `page`: of the file given, from 0; `at`: which one of its list a text is, from 1, or null. */
type Asked = { readonly k: number } & ({ readonly words: string; readonly at: number | null; readonly page: number | null } | { readonly boxes: readonly Rect[]; readonly page: number });
const atSaid = (at: number | null): string => (at === null ? "" : `, number ${at} of the list`);

const isBox = (v: unknown): v is Box => Array.isArray(v) && v.length === 4 && v.every((n) => typeof n === "number" && Number.isFinite(n)) && (v[2] as number) > 0 && (v[3] as number) > 0;

export class Black {
  readonly asked: Asked[] = [];
  private readonly read: Read;
  constructor(read: Read) {
    this.read = read;
  }

  take(k: number, e: Raw): Refusal | null {
    const { model, doc } = this.read;
    // A signature holds for the words that were signed.
    const barred = forbiddenFor(model, "text");
    if (barred !== null) return refusalOf(k, barred, namesOf([]));
    const { blackOut: what, page } = e;
    const count = model.pages.length;
    if (page !== undefined && !(Number.isInteger(page) && (page as number) >= 1 && (page as number) <= count))
      return refuse(k, "page_not_found", `The file has ${count} page${count === 1 ? "" : "s"}, and no page ${shown(page)}: a page is named by its number, from 1`);
    const on = page === undefined ? null : (page as number) - 1;
    const all: readonly unknown[] = Array.isArray(what) ? what : [what];
    if (!all.every((x) => typeof x === "string" || (isBox(x) && all === what))) return refuse(k, "box_unread", "`blackOut` is the words to black out, or a list of such texts and of boxes, each box `[x, y, width, height]` in points from the page's top left corner");
    const texts = all.flatMap((x, i) => (typeof x === "string" ? [{ words: x, at: all === what ? i + 1 : null }] : []));
    const empty = texts.find((t) => !/[\p{L}\p{N}]/u.test(t.words));
    if (all.length === 0 || empty !== undefined) return refuse(k, "text_empty", `\`blackOut\` has no words in it${atSaid(empty?.at ?? null)}`);
    const boxed = all.filter(isBox);
    const asked = texts.map((t) => ({ k, ...t, page: on }));
    if (boxed.length === 0) {
      this.asked.push(...asked);
      return null;
    }
    const node = pageTree(doc)[on ?? -1];
    if (on === null || node === undefined) return refuse(k, "edit_unread", "Boxes to black out stand on a `page`");
    const { w, h } = displaySize(node);
    const boxes = boxed.map(([x, y, bw, bh]) => ({ x0: Math.max(0, x), top: Math.max(0, y), x1: Math.min(w, x + bw), bottom: Math.min(h, y + bh) }));
    const off = boxes.findIndex((b) => b.x1 - b.x0 < 0.5 || b.bottom - b.top < 0.5);
    if (off >= 0) return refuse(k, "place_outside", `The box ${shown(boxed[off])} is not on page ${on + 1}, which is ${Math.round(w)} points wide and ${Math.round(h)} high as it is shown`);
    this.asked.push(...asked, { k, boxes, page: on });
    return null;
  }
}

export interface BlackMade {
  readonly file: Uint8Array;
  readonly read: Read;
  readonly refused: readonly Refusal[];
  readonly notes: readonly Note[];
  /** What was blacked out on each page of the file made, from 0, with the edit that asked for it. */
  readonly black: readonly { readonly k: number; readonly page: number; readonly box: Box }[];
  /** The words that were asked for and are gone, each with its edit. */
  readonly words: readonly { readonly k: number; readonly words: string }[];
  /** On which pages of the file made, from 1, the words stood spelt otherwise than they were asked for, and in how many places. */
  readonly otherwise: ReadonlyMap<number, number>;
  /** Something went that no line tells of: from the properties, a bookmark, what a program kept in the file. */
  readonly besides: boolean;
}

/** Characters that a typeface gives no meaning, so many together that they may be words. */
const UNTOLD = /[\u0000-\u0008\u000e-\u001f\ue000-\uf8ff\ufffd]{3}/u;

/** Why nobody can tell whether words stand on a page. */
const BLIND = {
  scan: "is a scan, whose words cannot be searched",
  letters: "has letters that the file gives no meaning, so that nobody can tell whether the words are among them",
} as const;
type Blind = keyof typeof BLIND;
const blindSaid = (page: number, why: Blind): string => `Page ${page + 1} ${BLIND[why]}: \`{ blackOut: [box], page: ${page + 1} }\` blacks out what stands in a box on it`;

const meet = (a: Rect, b: Rect): boolean => a.x0 < b.x1 && b.x0 < a.x1 && a.top < b.bottom && b.top < a.bottom;

type Chars = Awaited<ReturnType<EngineDoc["chars"]>>;
/** The letters of a page of one file, as PDFium gives them. */
type Letters = (page: number) => Promise<Chars>;
/** Those of pages that were read already are held with the file. */
const lettersOf = (doc: Read["doc"], opened: EngineDoc): Letters => async (page) => keptReads(doc)?.[page]?.chars ?? opened.chars(page);
/** A text that is asked for, with the page it is asked for on in the file as it is now, from 0: null for all pages, and for one that is out. */
interface Ask {
  readonly of: Extract<Asked, { readonly words: string }>;
  readonly on: number | null;
}
const isOn = ({ of, on }: Ask, page: number): boolean => of.page === null || on === page;
/** Words on a page, with the edit that asks for them; of those that go on over the page's end there are two, of one `place`. */
interface Hit {
  readonly of: Ask["of"];
  readonly page: number;
  readonly spot: Spot;
  readonly place: Place & { readonly page: number };
}

/** A page with so few lines or fewer has none of the text that goes on over it, but a picture, or nothing. */
const FEW = 3;
/** Where pages have the words, one page after another; `see`: what else is to be known of a page that is searched. */
async function hitsOf(pages: readonly PageModel[], letters: Letters, asks: readonly Ask[], see: (page: number, chars: Chars, left: ReadonlySet<How>) => void | Promise<void>): Promise<Hit[]> {
  const out: Hit[] = [];
  // The pages before, from which a text may go on: the last one, and the one before it where a picture stands between.
  let before: { readonly at: number; readonly own: Lettered }[] = [];
  for (const [page, p] of pages.entries()) {
    const here = asks.filter((a) => isOn(a, page));
    if (here.length === 0) {
      before = [];
      continue;
    }
    const own = lettered(p, await letters(page));
    const found = here.flatMap(({ of }) => wordsAt(own, of.words).map((spot) => ({ of, page, spot, place: { page, from: spot.from, to: spot.to, said: spot.said } })));
    out.push(...found.filter((f) => f.spot.how === "whole"));
    await see(page, own.chars, new Set(found.flatMap((f) => (f.spot.how === "longer" && f.of.words.replace(/[^\p{L}]/gu, "").length < ENDED ? [] : [f.spot.how]))));
    for (const earlier of before)
      for (const { of } of here.filter((a) => a.of.page === null))
        for (const { head, tail } of wordsOver(earlier.own, own, of.words)) {
          const place = { page: earlier.at, from: head.from, to: head.to, said: `${head.said}\n${tail.said}` };
          out.push({ of, page: earlier.at, spot: head, place }, { of, page, spot: tail, place });
        }
    before = [...(p.lines.length > FEW ? [] : before), { at: page, own }];
  }
  return out;
}

/** What a search of all pages tells: where the words are, and where they may be and cannot be seen. */
interface Searched {
  readonly hits: readonly Hit[];
  /** Pages, from 1, with pictures that nobody reads, with the words in longer ones, and with their letters in ordinary words. */
  readonly pictures: ReadonlySet<number>;
  readonly longer: ReadonlySet<number>;
  readonly ordinary: ReadonlySet<number>;
  readonly blind: ReadonlyMap<number, Blind>;
  readonly refused: readonly Refusal[];
}

async function searched(model: Read["model"], letters: Letters, asks: readonly Ask[], besides: (words: string) => boolean): Promise<Searched> {
  const [pictures, longer, ordinary, blind, unsearched] = [new Set<number>(), new Set<number>(), new Set<number>(), new Map<number, Blind>(), new Map<Ask["of"], Blind>()];
  const hits = await hitsOf(model.pages, letters, asks, (page, chars, left) => {
    const p = model.pages[page];
    if (p === undefined) return;
    const why = p.text === "scanned" ? "scan" : UNTOLD.test(chars.map((c) => c.ch).join("")) ? "letters" : null;
    if (why === null && (p.images.length > 0 || (p.text === "none" && !p.blank))) pictures.add(page + 1);
    for (const { of } of asks.filter((a) => isOn(a, page))) {
      if (why !== null && of.page !== null) unsearched.set(of, why);
      else if (why !== null) blind.set(page, why);
    }
    if (left.has("longer")) longer.add(page + 1);
    if (left.has("ordinary")) ordinary.add(page + 1);
  });
  const refused: Refusal[] = [];
  for (const { of, on } of asks) {
    const why = unsearched.get(of);
    if (why !== undefined) {
      // Once for an edit, however many texts it names.
      if (!refused.some((r) => r.edit === of.k)) refused.push(refuse(of.k, "page_unsearched", `${blindSaid(on ?? 0, why)}, and \`{ blackOut: words }\`, with no \`page\`, the words wherever else the file has them`));
      continue;
    }
    // Words that are nowhere are more often written otherwise than gone already.
    if (hits.some((h) => h.of === of) || (of.page === null && besides(of.words))) continue;
    const [page] = blind.keys();
    if (page === undefined) refused.push(refuse(of.k, "words_not_found", `${of.page === null ? "The file" : `Page ${of.page + 1}`} does not have the words "${of.words}"${atSaid(of.at)}${longer.size === 0 ? "" : ` but in longer ones on page ${[...longer].join(", ")}, which are blacked out by all of their letters`}${ordinary.size === 0 ? "" : ` but its letters in ordinary words on page ${[...ordinary].join(", ")}, which are blacked out as they are parted there`}${pictures.size === 0 ? "" : `, and nobody looked for them in the pictures and drawings on page ${[...pictures].join(", ")}`}`));
    else refused.push(refuse(of.k, "page_unsearched", `Nothing that can be searched in the file has the words "${of.words}"${atSaid(of.at)}. ${blindSaid(page, blind.get(page) ?? "scan")}, and this edit is then left out${blind.size === 1 ? "" : `. The same holds for page ${[...blind.keys()].slice(1).map((p) => p + 1).join(", ")}`}`));
  }
  return { hits, pictures, longer, ordinary, blind, refused };
}

/** How often a page is blacked out again where what is left on it says the words anew, before the call is refused. */
const ROUNDS = 3;
const LOST = "The file does not read again";

/** `now`: where a page of the file given stands in this one, both from 0; null where it is out. `alone`: no other edit was made in it. */
export async function blackedOut(file: Uint8Array, last: Read, { asked }: Black, now: (page: number) => number | null, alone: boolean): Promise<BlackMade> {
  const no = (...refused: readonly Refusal[]): BlackMade => ({ file, read: last, notes: [], black: [], words: [], otherwise: new Map(), besides: false, refused });
  const asks = asked.flatMap((of) => ("words" in of ? [{ of, on: of.page === null ? null : now(of.page) }] : []));
  // All pages are read, but where every edit names its own.
  const { engine } = last;
  const { only } = engine;
  engine.only = asked.some((a) => a.page === null) ? undefined : new Set(asked.flatMap((a) => (a.page === null ? [] : (now(a.page) ?? []))));
  const opened = await readOnce(last.doc, engine);
  const bare = opened.ok ? await engine.open(opened.state.doc.plain, OPEN_MS) : null;
  if (!opened.ok || bare === null || "refused" in bare) return no(refuse(null, "check_failed", LOST));
  const { doc, model } = opened.state;
  try {
    const { hits, pictures, longer, ordinary, blind, refused } = await searched(model, lettersOf(doc, bare), asks, (words) => saidBesides(doc, words));
    if (refused.length > 0) return no(...refused);
    const boxes = asked.flatMap((of) => {
      const page = "boxes" in of ? now(of.page) : null;
      return "boxes" in of && page !== null ? of.boxes.map((rect) => ({ of: of as Asked, page, rect })) : [];
    });
    const under = (all: readonly Hit[]): typeof boxes => all.flatMap(({ of, page, spot }) => spot.boxes.map((rect) => ({ of, page, rect })));
    const byPage = (all: typeof boxes): Map<number, Rect[]> => new Map([...Map.groupBy(all, (b) => b.page)].map(([page, on]) => [page, on.map((b) => b.rect)] as const));
    const boxed = byPage(boxes);
    const words = asks.filter((a) => a.of.page === null).map((a) => a.of.words);
    // Words that are asked for on one page alone may stand on others.
    const onPages = new Map([...Map.groupBy(asks.filter((a) => a.on !== null), (a) => a.on as number)].map(([page, all]) => [page, all.map((a) => a.of.words)] as const));
    let black = [...boxes, ...under(hits)];
    for (let round = 1; ; round++) {
      const made = await blackOut(doc, model, engine, { areas: byPage(black), boxed, words, onPages }).catch(() => null);
      // A file that PDFium gives up on, drawing a picture of it, is one that nothing can be shown of.
      if (made === null) return no(refuse(asked[0]?.k ?? null, "not_provable", "The file cannot be drawn, so that nobody can tell what stands under the black"));
      if (!made.ok) return no(...made.refused.map((r) => refuse(black.find((b) => "page" in r && b.page === r.page)?.of.k ?? asked[0]?.k ?? null, ...said(r))));
      // Every other page is drawn from what it was, and was searched.
      const [, written] = unlike(doc, made.doc, pairPages(facesOf(doc, []), facesOf(made.doc, [])));
      engine.only = alone && only === undefined ? written.union(made.pages) : only;
      const again = await readOnce(made.doc, engine);
      if (!again.ok) return no(refuse(null, "check_failed", LOST));
      const read = readOf(again.state, engine);
      const left = await leftOn(read, model, lettersOf(doc, bare), asks, hits, boxed);
      if (left === null) return no(refuse(null, "check_failed", LOST));
      if (left.hits.length > 0 && round < ROUNDS) {
        black = [...black, ...under(left.hits)];
        continue;
      }
      const [still] = left.hits.length > 0 ? left.hits : left.said;
      if (still !== undefined) return no(refuse(still.of.k, "not_provable", `Page ${still.page + 1} would still say some of it, so the file is not given back`));
      // Another edit may ask for the very spelling that a page has.
      const printed = Map.groupBy(new Set(hits.map((h) => h.place)), (p) => p.page);
      const otherwise = new Map(model.pages.flatMap((_, page) => {
        const n = othersIn(printed.get(page) ?? [], asks.filter((a) => isOn(a, page)).map((a) => a.of.words)) + (made.otherwise.get(page) ?? 0);
        return n === 0 ? [] : [[page + 1, n] as const];
      }));
      // Under a box on a picture nobody here reads what goes, so that a title or a bookmark that says it is not known either.
      const unread = words.length > 0 || (model.meta.title === null && model.outline.length === 0) ? [] : [...boxed].flatMap(([page, rects]) => {
        const p = model.pages[page];
        return p !== undefined && rects.some((r) => p.images.some((i) => meet(i.rect, r)) && !p.lines.some((l) => meet(l.rect, r))) ? [page] : [];
      });
      const all = new Telling(words);
      const besides = new Set([...linesOf(read).flatMap((l) => (l.part === "marks" || l.part === "fields" ? [`${l.text}\n${saidBy(l)}`] : [])), ...aboutOf(read)].flatMap((t) => [...all.kept(t)]));
      const notes = [
        ...[...blind].map(([page, why]): Note => ({ code: "page_unsearched", line: pageName(page + 1), said: `The words may still stand on page ${page + 1}. ${blindSaid(page, why)}.` })),
        ...unread.map((page): Note => ({ code: "picture_unread", line: pageName(page + 1), said: `What went black on page ${page + 1} is a part of a picture, whose words are not read here, so nobody looked whether the title or a bookmark says them too: \`{ blackOut: words }\` takes them out there.` })),
        ...[...left.beside].map(([page, n]): Note => ({ code: "letters_beside", line: pageName(page + 1), said: `${n === 1 ? "A letter that stood" : `${n} letters that stood`} beside the words on page ${page + 1} went with them, as the black lies over ${n === 1 ? "it" : "them"} too.` })),
        ...[...made.copies].map((c): Note => ({ code: `${c}_out`, line: null, said: COPIES[c] })),
        ...(made.elsewhere ? [{ code: "words_elsewhere", line: null, said: "Other fields or marks of the file say what was blacked out too: only what was asked for is gone." }] : []),
        ...(made.numbered ? [{ code: "typeface_numbered", line: null, said: "A typeface in the file numbers its letters in the order in which they were first used, and that was in what went black: whoever takes the typeface apart may still make it out. A PDF made anew without these words has none of it." }] : []),
        ...(made.pictures ? [{ code: "picture_elsewhere", line: null, said: "A picture that is black in part now is drawn at another place of the file too, and is whole there." }] : []),
        ...[...longer].map((page): Note => ({ code: "longer_words", line: pageName(page), said: `Page ${page} has the words within longer ones too, as a name with an ending is: these stay, and are blacked out by all of their letters.` })),
        ...(besides.has("longer") ? [{ code: "longer_words", line: null, said: "A mark, a field, a bookmark or the like has the words within longer ones too: these stay, and are blacked out by all of their letters." }] : []),
        ...[...[...ordinary].map((page) => [pageName(page), `Page ${page}`] as const), ...(besides.has("ordinary") ? [[null, "A mark, a field, a bookmark or the like"] as const] : [])].map(([line, where]): Note => ({ code: "ordinary_words", line, said: `${where} has the letters of a word that was asked for in several small words too, as ordinary ones may have them: these stay, and are blacked out as they are parted there.` })),
        ...(pictures.size > 0 ? [{ code: "pictures_not_searched", line: null, said: `Nobody looked for the words in the pictures and drawings on page ${[...pictures].join(", ")}.` }] : []),
      ];
      return { file: made.bytes, read, refused: [], notes, black: black.map(({ of, page, rect }) => ({ k: of.k, page, box: boxOf(rect) })), words: asks.map(({ of }) => ({ k: of.k, words: of.words })), otherwise, besides: made.copies.size > 0 || made.marks };
    }
  } finally {
    bare.close();
  }
}

const OPEN_MS = 20_000;
/** What a file still says after it was blacked out. */
interface Left {
  readonly hits: readonly Hit[];
  /** Words that nothing tells the place of: the page's lines have them as a caller reads them. */
  readonly said: readonly { readonly of: Ask["of"]; readonly page: number }[];
  /** How many letters beside the words are gone from a page. */
  readonly beside: ReadonlyMap<number, number>;
}

/**
 * The whole of a file searched again as whoever gets it would, also its pages that nothing was done to, and its lines as
 * they are read; `model` and `was`: what it was made from, where `gone` was found; null where it does not open.
 */
async function leftOn(read: Read, model: Read["model"], was: Letters, asks: readonly Ask[], gone: readonly Hit[], boxed: ReadonlyMap<number, readonly Rect[]>): Promise<Left | null> {
  const { engine } = read;
  if (asks.length === 0) return { hits: [], said: [], beside: new Map() };
  const opened = await engine.open(read.doc.plain, OPEN_MS);
  if ("refused" in opened) return null;
  const isRead = (page: number): boolean => engine.only?.has(page) ?? true;
  const beside = new Map<number, number>();
  try {
    const hits = await hitsOf(read.model.pages.map((p, i) => (isRead(i) ? p : (model.pages[i] ?? p))), lettersOf(read.doc, opened), asks, async (page, chars) => {
      const own = gone.filter((h) => h.page === page).flatMap((h) => h.spot.letters);
      if (own.length === 0) return;
      const stay = placesTaken(chars);
      // The same letter over one of the words, about as large, is of a layer that lies under them.
      const had = await was(page);
      const lost = had.filter((c) => /[\p{L}\p{N}]/u.test(c.ch) && c.obj >= 0 && !stay(c) && !(boxed.get(page) ?? []).some((b) => meet(b, c.rect)) && !own.some((o) => o.ch === c.ch && Math.abs(o.size - c.size) < o.size / 3 && meet(o.rect, c.rect)));
      // One that only stands elsewhere now is not gone.
      const count = (all: Chars, ch: string): number => all.filter((c) => c.ch === ch && c.obj >= 0).length;
      const n = [...Map.groupBy(lost, (c) => c.ch)].reduce((sum, [ch, all]) => sum + Math.max(0, Math.min(all.length, count(had, ch) - count(own, ch) - count(chars, ch))), 0);
      if (n > 0) beside.set(page, n);
    });
    const said = read.model.pages.flatMap((_, page) => {
      const here = isRead(page) ? asks.filter((a) => isOn(a, page)) : [];
      if (here.length === 0) return [];
      const text = printedOn(read, page).map((l) => l.line.text).join("\n");
      return here.filter(({ of }) => new Telling([of.words]).those(text, true).length > 0).map(({ of }) => ({ of, page }));
    });
    return { hits, said, beside };
  } finally {
    opened.close();
  }
}

/** Whether a letter begins where one of these does, to a point. */
function placesTaken(chars: Chars): (c: Chars[number]) => boolean {
  const key = (x: number, y: number): string => `${Math.round(x)} ${Math.round(y)}`;
  const taken = new Set(chars.flatMap((c) => (c.obj < 0 || c.ch.trim() === "" ? [] : [key(c.origin.x, c.origin.y)])));
  return (c) => [-0.4, 0.4].some((dx) => [-0.4, 0.4].some((dy) => taken.has(key(c.origin.x + dx, c.origin.y + dy))));
}

const COPIES: Readonly<Record<Copy, string>> = {
  properties: "The properties of the file said some of it too, its title or its author among them, and do so no more.",
  bookmarks: "A bookmark said some of it too, and says \u201c\u2026\u201d now.",
  page_labels: "The names that the file gives its pages said some of it too, and are plain numbers now.",
  layers: "A layer's name said some of it too, and is \u201c\u2026\u201d now.",
  read_aloud: "What the file has read aloud said some of it too, and is out.",
  form_layer: "The form kept its values in a second layer (XFA) too: that layer is out, and every viewer shows the fields.",
  attached: "The files that were attached to it are out, as any of them may hold a copy.",
  programs: "What other programs kept in the file for themselves, small pictures of its pages among it, is out.",
};

/** Where a file keeps a text, by the key it stands under. */
const KEYS: Readonly<Record<string, string>> = {
  T: "in the name of a field",
  Dests: "in the name of a place that links go to",
  Names: "in the name of a place that links go to",
  D: "in the name of a place that links go to",
  JS: "in a script",
  Order: "in the list of its layers",
  Pattern: "in a pattern that its pages are painted with",
  XObject: "in a drawing that its pages are made of",
  N: "in the name of a choice",
  AS: "in the name of a choice",
  V: "in the name of a choice",
  Separation: "in the name of a colour",
  stream: "in what it keeps packed",
};

const boxSaid = (r: Rect): string => `[${[r.x0, r.top, r.x1 - r.x0, r.bottom - r.top].map((n, i) => (i < 2 ? Math.floor(n) - 1 : Math.ceil(n) + 3)).join(", ")}]`;

/** Why what was asked cannot be shown to be gone. */
function said(r: BlackRefusal): readonly [string, string] {
  const page = "page" in r && r.page !== null ? r.page + 1 : 0;
  switch (r.why) {
    case "drawing":
      return ["not_provable", `A drawing on page ${page} goes on past the box, and its lines would tell what was under it: a box round all of it, ${boxSaid(r.box)}, takes it out`];
    case "picture":
      return ["not_provable", `A picture on page ${page} goes on past the box and cannot be cut: a box round all of it, ${boxSaid(r.box)}, takes it out`];
    case "packed":
      return ["not_provable", `A picture on page ${page} is packed in a way that is not taken apart here, so that what is under the box would stay in it`];
    case "letters":
      return ["not_provable", `Page ${page} has letters in a typeface that is not read, or that run down the page, and it cannot be told which of them stand under the box`];
    case "mask":
      return ["not_provable", `What page ${page} draws under the box shows through a mask that has a drawing of its own there, which is not taken apart here`];
    case "clip":
      return ["not_provable", `Page ${page} draws through the shape of letters that stand under the box, and would show their shape without them: a box round all that is drawn through them takes both out`];
    case "pattern":
      return ["not_provable", `Page ${page} is painted with a pattern under the box, which may hold words of its own`];
    case "unread":
      return ["not_provable", `A part of what page ${page} draws cannot be read, so that nobody can tell what is in it`];
    case "said":
      return ["not_provable", `The file would still say some of it${page === 0 ? "" : ` on page ${page}`}, ${KEYS[r.key] ?? `under "${r.key}"`}, which is not changed here`];
    case "shown":
      return r.by === "drawing"
        ? ["not_provable", `Page ${page} would be drawn otherwise beside the black, as its letters are not as wide as the file says: boxes over the whole of the lines there leave none of them beside it`]
        : ["check_failed", "The file read anew did not show that all of it is gone, so it is not given back"];
  }
}
