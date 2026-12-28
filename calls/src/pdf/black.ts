// The edits of a call that black something out: words wherever the file has them, or what stands under boxes. They are
// made last, on the file as the other edits leave it, and either all of what they name is gone from it or nothing is done.
import { blackOut, saidBesides, spelt, wordsAt, wordsOf, type BlackRefusal, type Copy } from "@agentic-office/service/core/pdf/black";
import { forbiddenFor } from "@agentic-office/service/core/pdf/fill";
import { displaySize, pageTree } from "@agentic-office/service/core/pdf/read";
import { readOnce } from "@agentic-office/service/session/pdf";
import type { Rect } from "@agentic-office/types";
import type { Box, Note, Refusal } from "../types.ts";
import { boxOf, linesOf, pageName } from "./lines.ts";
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
  /** On which pages of the file made, from 1, the words were printed with other accents than they were asked for with, and in how many places. */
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

/** So many letters in a longer word are likely the word itself with an ending; fewer stand in many. */
const ENDED = 4;

const startOf = (r: Rect | undefined): string => `${r?.x0},${r?.top}`;
const meet = (a: Rect, b: Rect): boolean => a.x0 < b.x1 && b.x0 < a.x1 && a.top < b.bottom && b.top < a.bottom;

/** `now`: where a page of the file given stands in this one, both from 0; null where it is out. `alone`: no other edit was made in it. */
export async function blackedOut(file: Uint8Array, last: Read, { asked }: Black, now: (page: number) => number | null, alone: boolean): Promise<BlackMade> {
  const none = { file, read: last, notes: [], black: [], words: [], otherwise: new Map<number, number>(), besides: false };
  // All pages are read, but where every edit names its own.
  const { engine } = last;
  const { only } = engine;
  const pages = asked.map((a) => (a.page === null ? null : now(a.page)));
  engine.only = pages.includes(null) && asked.some((a) => a.page === null) ? undefined : new Set(pages.flatMap((p) => p ?? []));
  const opened = await readOnce(last.doc, engine);
  if (!opened.ok) return { ...none, refused: [refuse(null, "check_failed", "The file does not read again")] };
  const { doc, model } = opened.state;
  const refused: Refusal[] = [];
  const black: { of: Asked; page: number; box: Box; rect: Rect }[] = [];
  const unsearched = new Set<Asked>();
  const [pictures, longer, blind] = [new Set<number>(), new Set<number>(), new Map<number, Blind>()];
  // The places on each page where the words have other accents, each by where it begins: two edits may find the same.
  const otherwise = new Map<number, Set<string>>();
  const others = (page: number): Set<string> => otherwise.get(page + 1) ?? otherwise.set(page + 1, new Set()).get(page + 1) ?? new Set();
  const bare = await engine.open(doc.plain, 20_000);
  if ("refused" in bare) return { ...none, refused: [refuse(null, "check_failed", "The file does not read again")] };
  try {
    for (const a of asked) {
      if ("boxes" in a) {
        const page = now(a.page);
        if (page !== null) black.push(...a.boxes.map((rect) => ({ of: a, page, box: boxOf(rect), rect })));
        continue;
      }
      const at = a.page === null ? model.pages.map((_, i) => i) : [now(a.page)].flatMap((p) => p ?? []);
      for (const page of at) {
        const p = model.pages[page];
        const chars = await bare.chars(page);
        if (p === undefined) continue;
        const why = p.text === "scanned" ? "scan" : UNTOLD.test(chars.map((c) => c.ch).join("")) ? "letters" : null;
        if (why !== null && a.page !== null) {
          // Once for an edit, however many texts it names.
          if (!refused.some((r) => r.edit === a.k)) refused.push(refuse(a.k, "page_unsearched", `${blindSaid(page, why)}, and \`{ blackOut: words }\`, with no \`page\`, the words wherever else the file has them`));
          unsearched.add(a);
        } else if (why !== null) blind.set(page, why);
        else if (p.images.length > 0 || (p.text === "none" && !p.blank)) pictures.add(page + 1);
        if (a.words.replace(/[^\p{L}]/gu, "").length >= ENDED && wordsAt(p, chars, a.words, true).length > 0) longer.add(page + 1);
        const spots = wordsAt(p, chars, a.words);
        for (const spot of spots) black.push(...spot.boxes.map((rect) => ({ of: a, page, box: boxOf(rect), rect })));
        // Another edit may ask for that very spelling.
        const ways = asked.flatMap((x) => ("words" in x && (x.page === null || now(x.page) === page) ? [spelt(x.words)] : []));
        for (const spot of spots) if (!ways.includes(spelt(spot.said))) others(page).add(startOf(spot.boxes[0]));
      }
    }
    for (const a of asked)
      if ("words" in a && a.page === null)
        for (const { said, on } of await overPages(readOf(opened.state, engine), a.words, (p) => bare.chars(p))) {
          black.push(...on.map(({ page, rect }) => ({ of: a, page, box: boxOf(rect), rect })));
          const [first] = on;
          if (first !== undefined && !asked.some((x) => "words" in x && x.page === null && spelt(x.words) === spelt(said))) others(first.page).add(startOf(first.rect));
        }
  } finally {
    bare.close();
  }
  // Words that are nowhere are more often written otherwise than gone already.
  for (const a of asked) {
    if ("boxes" in a || black.some((b) => b.of === a) || unsearched.has(a) || (a.page === null && saidBesides(doc, a.words))) continue;
    const [page] = blind.keys();
    if (page === undefined) refused.push(refuse(a.k, "words_not_found", `${a.page === null ? "The file" : `Page ${a.page + 1}`} does not have the words "${a.words}"${atSaid(a.at)}${longer.size === 0 ? "" : ` but in longer ones on page ${[...longer].join(", ")}, which are blacked out by all of their letters`}${pictures.size === 0 ? "" : `, and nobody looked for them in the pictures and drawings on page ${[...pictures].join(", ")}`}`));
    else refused.push(refuse(a.k, "page_unsearched", `Nothing that can be searched in the file has the words "${a.words}"${atSaid(a.at)}. ${blindSaid(page, blind.get(page) ?? "scan")}, and this edit is then left out${blind.size === 1 ? "" : `. The same holds for page ${[...blind.keys()].slice(1).map((p) => p + 1).join(", ")}`}`));
  }
  if (refused.length > 0) return { ...none, refused };
  const byPage = (all: typeof black): Map<number, Rect[]> => new Map([...Map.groupBy(all, (b) => b.page)].map(([page, on]) => [page, on.map((b) => b.rect)] as const));
  const [areas, boxed] = [byPage(black), byPage(black.filter((b) => "boxes" in b.of))];
  // Words that are asked for on one page alone may stand on others.
  const words = asked.flatMap((a) => ("words" in a ? [{ words: a.words, page: a.page === null ? null : now(a.page) }] : []));
  const onPages = new Map([...Map.groupBy(words.filter((w) => w.page !== null), (w) => w.page as number)].map(([page, all]) => [page, all.map((w) => w.words)] as const));
  const made = await blackOut(doc, model, engine, { areas, boxed, words: words.flatMap((w) => (w.page === null ? [w.words] : [])), onPages }).catch(() => null);
  // A file that PDFium gives up on, drawing a picture of it, is one that nothing can be shown of.
  if (made === null) return { ...none, refused: [refuse(asked[0]?.k ?? null, "not_provable", "The file cannot be drawn, so that nobody can tell what stands under the black")] };
  if (!made.ok) {
    const [first] = asked;
    return { ...none, refused: made.refused.map((r) => refuse(black.find((b) => "page" in r && b.page === r.page)?.of.k ?? first?.k ?? null, ...said(r))) };
  }
  // Every other page is drawn from what it was, and was searched.
  const [, written] = unlike(doc, made.doc, pairPages(facesOf(doc, []), facesOf(made.doc, [])));
  engine.only = alone && only === undefined ? written.union(made.pages) : only;
  const again = await readOnce(made.doc, engine);
  if (!again.ok) return { ...none, refused: [refuse(null, "check_failed", "The file does not read again")] };
  const still = await stillOn(readOf(again.state, engine), asked.flatMap((a) => ("words" in a && a.page === null ? [a] : [])), made.pages);
  if (still !== null) return { ...none, refused: [refuse(still.k, "not_provable", `Page ${still.page + 1} would still say some of it, so the file is not given back`)] };
  // Under a box on a picture nobody here reads what goes, so that a title or a bookmark that says it is not known either.
  const unread = words.some((w) => w.page === null) || (model.meta.title === null && model.outline.length === 0) ? [] : [...boxed].flatMap(([page, rects]) => {
    const p = model.pages[page];
    return p !== undefined && rects.some((r) => p.images.some((i) => meet(i.rect, r)) && !p.lines.some((l) => meet(l.rect, r))) ? [page] : [];
  });
  const notes = [
    ...[...blind].map(([page, why]): Note => ({ code: "page_unsearched", line: pageName(page + 1), said: `The words may still stand on page ${page + 1}. ${blindSaid(page, why)}.` })),
    ...unread.map((page): Note => ({ code: "picture_unread", line: pageName(page + 1), said: `What went black on page ${page + 1} is a part of a picture, whose words are not read here, so nobody looked whether the title or a bookmark says them too: \`{ blackOut: words }\` takes them out there.` })),
    ...[...made.copies].map((c): Note => ({ code: `${c}_out`, line: null, said: COPIES[c] })),
    ...(made.elsewhere ? [{ code: "words_elsewhere", line: null, said: "Other fields or marks of the file say what was blacked out too: only what was asked for is gone." }] : []),
    ...(made.numbered ? [{ code: "typeface_numbered", line: null, said: "A typeface in the file numbers its letters in the order in which they were first used, and that was in what went black: whoever takes the typeface apart may still make it out. A PDF made anew without these words has none of it." }] : []),
    ...(made.pictures ? [{ code: "picture_elsewhere", line: null, said: "A picture that is black in part now is drawn at another place of the file too, and is whole there." }] : []),
    ...[...longer].map((page): Note => ({ code: "longer_words", line: pageName(page), said: `Page ${page} has the words within longer ones too, as a name with an ending is: these stay, and are blacked out by all of their letters.` })),
    ...(pictures.size > 0 ? [{ code: "pictures_not_searched", line: null, said: `Nobody looked for the words in the pictures and drawings on page ${[...pictures].join(", ")}.` }] : []),
  ];
  return { file: made.bytes, read: readOf(again.state, engine), refused: [], notes, black: black.map(({ of, page, box }) => ({ k: of.k, page, box })), words: asked.flatMap((a) => ("words" in a ? [{ k: a.k, words: a.words }] : [])), otherwise: new Map([...otherwise].map(([page, at]) => [page, at.size] as const)), besides: made.copies.size > 0 || made.marks };
}

/** The first of the pages that were written that still has words asked for, searched again as whoever gets the file would; null where none has. */
async function stillOn({ doc, model, engine }: Read, all: readonly { readonly k: number; readonly words: string }[], pages: ReadonlySet<number>): Promise<{ readonly k: number; readonly page: number } | null> {
  const opened = all.length === 0 ? null : await engine.open(doc.plain, 20_000);
  if (opened === null) return null;
  if ("refused" in opened) return { k: all[0]?.k ?? 0, page: 0 };
  try {
    for (const [page, p] of model.pages.entries()) {
      if (!pages.has(page)) continue;
      const chars = await opened.chars(page);
      const a = all.find((w) => wordsAt(p, chars, w.words).length > 0);
      if (a !== undefined) return { k: a.k, page };
    }
    return null;
  } finally {
    opened.close();
  }
}

/** Words that begin at the end of what a page says and go on at the beginning of the next. */
async function overPages(read: Read, words: string, chars: (page: number) => Promise<Parameters<typeof wordsAt>[1]>): Promise<{ readonly said: string; readonly on: readonly { readonly page: number; readonly rect: Rect }[] }[]> {
  const parts = wordsOf(words);
  if (parts.length < 2) return [];
  const byPage = Map.groupBy(linesOf(read).filter((l) => l.part === "words"), (l) => l.page - 1);
  const out: { said: string; on: { page: number; rect: Rect }[] }[] = [];
  for (const [page, lines] of byPage) {
    const [last, first] = [lines.at(-1), byPage.get(page + 1)?.[0]];
    const [here, there] = [read.model.pages[page], read.model.pages[page + 1]];
    if (last === undefined || first === undefined || here === undefined || there === undefined) continue;
    for (let k = 1; k < parts.length; k++) {
      const [head, tail] = [parts.slice(0, k).join(" "), parts.slice(k).join(" ")];
      if (wordsOf(last.text).slice(-k).join(" ") !== head || wordsOf(first.text).slice(0, parts.length - k).join(" ") !== tail) continue;
      const on = (box: Box | null, spots: ReturnType<typeof wordsAt>): ReturnType<typeof wordsAt> => spots.filter((s) => s.boxes.every((b) => box !== null && b.top >= box[1] - 2 && b.bottom <= box[1] + box[3] + 2));
      const lowest = on(last.box, wordsAt(here, await chars(page), head)).at(-1);
      const highest = on(first.box, wordsAt(there, await chars(page + 1), tail))[0];
      out.push({ said: `${lowest?.said ?? ""}${highest?.said ?? ""}`, on: [...(lowest?.boxes ?? []).map((rect) => ({ page, rect })), ...(highest?.boxes ?? []).map((rect) => ({ page: page + 1, rect }))] });
    }
  }
  return out;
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
  const page = "page" in r ? r.page + 1 : 0;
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
      return ["not_provable", `The file would still say some of it, ${KEYS[r.key] ?? `under "${r.key}"`}, which is not changed here`];
    case "shown":
      return r.by === "drawing"
        ? ["not_provable", `Page ${page} would be drawn otherwise beside the black, as its letters are not as wide as the file says: boxes over the whole of the lines there leave none of them beside it`]
        : ["check_failed", "The file read anew did not show that all of it is gone, so it is not given back"];
  }
}
