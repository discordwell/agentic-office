// The edits of a call that black something out: words wherever the file has them, or what stands under boxes. They are
// made last, on the file as the other edits leave it, and either all of what they name is gone from it or nothing is done.
import { blackOut, wordsAt, type BlackRefusal, type Copy } from "@agentic-office/service/core/pdf/black";
import { forbiddenFor } from "@agentic-office/service/core/pdf/fill";
import { displaySize, pageTree } from "@agentic-office/service/core/pdf/read";
import { readOnce } from "@agentic-office/service/session/pdf";
import type { Rect } from "@agentic-office/types";
import type { Box, Note, Refusal } from "../types.ts";
import { boxOf } from "./lines.ts";
import { shown, type Raw } from "./marks.ts";
import { readOf, type Read } from "./open.ts";
import { namesOf, refusalOf, refuse } from "./said.ts";

/** What one edit blacks out; `page`: of the file given, from 0. */
type Asked = { readonly k: number } & ({ readonly words: string; readonly page: number | null } | { readonly boxes: readonly Rect[]; readonly page: number });

const isBox = (v: unknown): v is Box => Array.isArray(v) && v.length === 4 && v.every((n) => typeof n === "number" && Number.isFinite(n)) && (v[2] as number) > 0 && (v[3] as number) > 0;

export class Black {
  readonly asked: Asked[] = [];
  private readonly read: Read;
  constructor(read: Read) {
    this.read = read;
  }

  take(k: number, e: Raw): Refusal | null {
    const { model, doc } = this.read;
    const barred = forbiddenFor(model, "redact");
    if (barred !== null) return refusalOf(k, barred, namesOf([]));
    const { blackOut: what, page } = e;
    const count = model.pages.length;
    if (page !== undefined && !(Number.isInteger(page) && (page as number) >= 1 && (page as number) <= count))
      return refuse(k, "page_not_found", `The file has ${count} page${count === 1 ? "" : "s"}, and no page ${shown(page)}: a page is named by its number, from 1`);
    const on = page === undefined ? null : (page as number) - 1;
    if (typeof what === "string") {
      if (!/[\p{L}\p{N}]/u.test(what)) return refuse(k, "text_empty", "`blackOut` has no words in it");
      this.asked.push({ k, words: what, page: on });
      return null;
    }
    if (!Array.isArray(what) || what.length === 0 || !what.every(isBox)) return refuse(k, "box_unread", "`blackOut` is the words to black out, or a list of boxes, each `[x, y, width, height]` in points from the page's top left corner");
    const node = pageTree(doc)[on ?? -1];
    if (on === null || node === undefined) return refuse(k, "edit_unread", "Boxes to black out stand on a `page`");
    const { w, h } = displaySize(node);
    const boxes = what.map(([x, y, bw, bh]) => ({ x0: Math.max(0, x), top: Math.max(0, y), x1: Math.min(w, x + bw), bottom: Math.min(h, y + bh) }));
    const off = boxes.findIndex((b) => b.x1 - b.x0 < 0.5 || b.bottom - b.top < 0.5);
    if (off >= 0) return refuse(k, "place_outside", `The box ${shown(what[off])} is not on page ${on + 1}, which is ${Math.round(w)} points wide and ${Math.round(h)} high as it is shown`);
    this.asked.push({ k, boxes, page: on });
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
}

/** Characters that a typeface gives no meaning, so many together that they may be words. */
const UNTOLD = /[\u0000-\u0008\u000e-\u001f\ue000-\uf8ff\ufffd]{3}/u;

/** `now`: where a page of the file given stands in this one, both from 0; null where it is out. */
export async function blackedOut(file: Uint8Array, last: Read, { asked }: Black, now: (page: number) => number | null): Promise<BlackMade> {
  const none = { file, read: last, notes: [], black: [] };
  // All pages are read, but where every edit names its own.
  const { engine } = last;
  const { only } = engine;
  const pages = asked.map((a) => (a.page === null ? null : now(a.page)));
  engine.only = pages.includes(null) && asked.some((a) => a.page === null) ? undefined : new Set(pages.flatMap((p) => p ?? []));
  const opened = await readOnce(last.doc, engine);
  if (!opened.ok) return { ...none, refused: [refuse(null, "check_failed", "The file does not read again")] };
  const { doc, model } = opened.state;
  const refused: Refusal[] = [];
  const black: { k: number; page: number; box: Box; rect: Rect }[] = [];
  const unsearched = new Set<number>();
  const bare = await engine.open(doc.plain, 20_000);
  if ("refused" in bare) return { ...none, refused: [refuse(null, "check_failed", "The file does not read again")] };
  try {
    for (const a of asked) {
      if ("boxes" in a) {
        const page = now(a.page);
        if (page !== null) black.push(...a.boxes.map((rect) => ({ k: a.k, page, box: boxOf(rect), rect })));
        continue;
      }
      const at = a.page === null ? model.pages.map((_, i) => i) : [now(a.page)].flatMap((p) => p ?? []);
      for (const page of at) {
        const p = model.pages[page];
        const chars = await bare.chars(page);
        if (p === undefined) continue;
        if (p.text === "scanned" || UNTOLD.test(chars.map((c) => c.ch).join(""))) refused.push(refuse(a.k, "page_unsearched", `Page ${page + 1} ${p.text === "scanned" ? "is a scan, whose words cannot be searched" : "has letters that the file gives no meaning, so that nobody can tell whether the words are among them"}: \`{ blackOut: [box], page: ${page + 1} }\` blacks out what stands in a box on it, and \`{ blackOut: words, page }\` the words on another page alone`));
        else if (p.images.length > 0) unsearched.add(page + 1);
        for (const spot of wordsAt(p, chars, a.words)) black.push(...spot.boxes.map((rect) => ({ k: a.k, page, box: boxOf(rect), rect })));
      }
    }
  } finally {
    bare.close();
  }
  if (refused.length > 0) return { ...none, refused };
  const byPage = (all: typeof black): Map<number, Rect[]> => new Map([...Map.groupBy(all, (b) => b.page)].map(([page, on]) => [page, on.map((b) => b.rect)] as const));
  const boxes = new Set(asked.flatMap((a) => ("boxes" in a ? [a.k] : [])));
  const [areas, boxed] = [byPage(black), byPage(black.filter((b) => boxes.has(b.k)))];
  // Words that are asked for on one page alone may stand on others.
  const wordsOf = (everywhere: boolean): string[] => asked.flatMap((a) => ("words" in a && (a.page === null) === everywhere ? [a.words] : []));
  const missing = asked.find((a) => "words" in a && !black.some((b) => b.k === a.k));
  const made = await blackOut(doc, model, engine, { areas, boxed, words: wordsOf(true), onPages: wordsOf(false) }).catch(() => null);
  // A file that PDFium gives up on, drawing a picture of it, is one that nothing can be shown of.
  if (made === null) return { ...none, refused: [refuse(asked[0]?.k ?? null, "not_provable", "The file cannot be drawn, so that nobody can tell what stands under the black")] };
  if (missing !== undefined && "words" in missing && (missing.page !== null || (made.ok && made.copies.size === 0 && !made.marks)))
    return { ...none, refused: [refuse(missing.k, "words_not_found", `${missing.page === null ? "The file" : `Page ${missing.page + 1}`} does not have the words "${missing.words}"`)] };
  if (!made.ok) {
    const [first] = asked;
    return { ...none, refused: made.refused.map((r) => refuse(black.find((b) => "page" in r && b.page === r.page)?.k ?? first?.k ?? null, ...said(r))) };
  }
  engine.only = only;
  const again = await readOnce(made.doc, engine);
  if (!again.ok) return { ...none, refused: [refuse(null, "check_failed", "The file does not read again")] };
  const notes = [
    ...[...made.copies].map((c): Note => ({ code: `${c}_out`, line: null, said: COPIES[c] })),
    ...(made.elsewhere ? [{ code: "words_elsewhere", line: null, said: "Other fields or marks of the file say what was blacked out too: only what was asked for is gone." }] : []),
    ...(unsearched.size > 0 ? [{ code: "pictures_not_searched", line: null, said: `Nobody looked for the words in the pictures on page ${[...unsearched].join(", ")}.` }] : []),
  ];
  return { file: made.bytes, read: readOf(again.state, engine), refused: [], notes, black: black.map(({ k, page, box }) => ({ k, page, box })) };
}

const COPIES: Readonly<Record<Copy, string>> = {
  properties: "The properties of the file said some of it too, its title or its author among them, and do so no more.",
  bookmarks: "A bookmark said some of it too, and says \u201c\u2026\u201d now.",
  layers: "A layer's name said some of it too, and is \u201c\u2026\u201d now.",
  read_aloud: "What the file has read aloud said some of it too, and is out.",
  form_layer: "The form kept its values in a second layer (XFA) too: that layer is out, and every viewer shows the fields.",
  attached: "The files that were attached to it are out, as any of them may hold a copy.",
  programs: "What other programs kept in the file for themselves, small pictures of its pages among it, is out.",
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
    case "pattern":
      return ["not_provable", `Page ${page} is painted with a pattern under the box, which may hold words of its own`];
    case "unread":
      return ["not_provable", `A part of what page ${page} draws cannot be read, so that nobody can tell what is in it`];
    case "said":
      return ["not_provable", `The file would still say some of it, under "${r.key}", which is not changed here`];
    case "shown":
      return r.by === "drawing"
        ? ["not_provable", `Page ${page} would be drawn otherwise beside the black, as its letters are not as wide as the file says: boxes over the whole of the lines there leave none of them beside it`]
        : ["check_failed", "The file read anew did not show that all of it is gone, so it is not given back"];
  }
}
