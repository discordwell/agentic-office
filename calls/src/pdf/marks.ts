// The edits of a call that are of marks: put on a page where a person clicked or dragged, answered, changed, moved, taken
// off, or put back as another state of the file has them; each as the core's own operation, or why it cannot be one.
import type { NoteModel } from "@agentic-office/contracts";
import { readPicture, type PageImage } from "@agentic-office/service/core/pdf/pictures";
import type { BringFile } from "@agentic-office/service/core/pdf/bring";
import { packageFaces } from "@agentic-office/runtime/faces";
import { forbiddenFor, lacking } from "@agentic-office/service/core/pdf/fill";
import { SIGN } from "@agentic-office/service/core/pdf/laid";
import { quoted } from "@agentic-office/service/core/pdf/notes";
import { displaySize, OURS, pageTree } from "@agentic-office/service/core/pdf/read";
import type { LaidAt, LaidMark, PageKey, PdfOp, Rect, Rgb } from "@agentic-office/types";
import type { Box, Refusal } from "../types.ts";
import { MARK_KINDS, markName } from "./lines.ts";
import { stampKind } from "./look.ts";
import type { Read } from "./open.ts";
import { namesOf, refusalOf, refuse } from "./said.ts";
import { ENTROPY } from "../file.ts";
import { facesOf, pairPages } from "./same-pages.ts";
import type { PdfMark } from "./types.ts";

export type Raw = Readonly<Record<string, unknown>>;
export const has = (e: Raw, ...keys: readonly string[]): boolean => keys.every((k) => e[k] !== undefined);

/** Thrown by a reader of a part of an edit, and caught where the edit is read. */
export class Unread extends Error {
  readonly code: string;
  constructor(code: string, said: string) {
    super(said);
    this.code = code;
  }
}

/** A name of its own for a new mark, which every copy of the file keeps. */
const newName = (): string => `${OURS}${[...ENTROPY.bytes(9)].map((b) => b.toString(36).padStart(2, "0")).join("")}`;

const isNumber = (v: unknown): v is number => typeof v === "number" && Number.isFinite(v);
/** A value of an edit as a refusal names it, whatever it is. */
export const shown = (v: unknown): string => {
  try {
    return JSON.stringify(v)?.slice(0, 80) ?? typeof v;
  } catch {
    return typeof v;
  }
};
/** The name of a line as an edit gives it: only a text is one. */
export const lineIn = (v: unknown): string => (typeof v === "string" ? v : shown(v));
/** A mark is no larger than the largest page there is. */
const LARGEST = 14_400;

/** A page as it is shown. */
interface Shown {
  readonly key: PageKey;
  readonly number: number;
  readonly w: number;
  readonly h: number;
}

/** The marks' share of what a call asks, gathered edit by edit. */
export class Marks {
  readonly ops: { readonly k: number; readonly op: PdfOp }[] = [];
  readonly pictures: Map<string, PageImage> = new Map();
  readonly files: Map<string, BringFile> = new Map();
  /** The edit that names each line of the file. */
  readonly of: Map<string, number> = new Map();
  /** Edits of a mark that another edit of the call names too, each with that one. */
  readonly joined: Map<number, number> = new Map();
  private readonly read: Read;
  /** The edit that answers a mark, takes it off, or puts it back, which no other edit of the call may do otherwise. */
  private readonly answered = new Map<string, number>();
  private readonly gone = new Map<string, number>();
  private readonly backs = new Map<string, number>();
  private readonly byLine: ReadonlyMap<string, NoteModel>;
  private readonly from: ReadonlyMap<number, Read>;
  /** `from`: the other files that edits name, opened, by the edit's place. */
  constructor(read: Read, from: ReadonlyMap<number, Read>) {
    [this.read, this.from] = [read, from];
    this.byLine = new Map(read.model.notes.map((n) => [markName(n.ref), n] as const));
  }

  /** Why the edit is refused; null once it is taken. */
  take(k: number, e: Raw): Refusal | null {
    const { model } = this.read;
    const barred = forbiddenFor(model, "annotate");
    if (barred !== null) return refusalOf(k, barred, namesOf([]));
    try {
      if (has(e, "back")) this.back(k, e);
      else if (has(e, "answer")) this.answer(k, e);
      else if (has(e, "remove")) this.remove(k, lineIn(e["remove"]));
      else if (has(e, "line")) this.change(k, e);
      else this.lay(k, e);
      return null;
    } catch (error) {
      if (error instanceof Unread) return refuse(k, error.code, error.message);
      throw error;
    }
  }

  private page(e: Raw): Shown {
    const { model, doc } = this.read;
    const n = e["page"];
    const page = isNumber(n) ? model.pages[n - 1] : undefined;
    const node = isNumber(n) ? pageTree(doc)[n - 1] : undefined;
    if (page === undefined || node === undefined)
      throw new Unread("page_not_found", `The file has ${model.pages.length} page${model.pages.length === 1 ? "" : "s"}, and no page ${shown(n)}: a page is named by its number, from 1`);
    return { key: page.key, number: n as number, ...displaySize(node) };
  }

  private point(e: Raw, page: Shown): LaidAt {
    const at = e["at"];
    if (!Array.isArray(at) || at.length !== 2 || !at.every(isNumber)) throw new Unread("place_unread", "`at` is a place as `[x, y]`, in points from the page's top left corner");
    const [x, y] = at as [number, number];
    if (x < 0 || y < 0 || x > page.w || y > page.h)
      throw new Unread("place_outside", `[${x}, ${y}] is not on page ${page.number}, which is ${Math.round(page.w)} points wide and ${Math.round(page.h)} high as it is shown`);
    return { x, top: y };
  }

  private colour(e: Raw): Rgb | null {
    const c = e["colour"];
    if (c === undefined) return null;
    const m = typeof c === "string" ? /^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/iu.exec(c) : null;
    if (m === null) throw new Unread("colour_unread", `${shown(c)} is no colour as "#rrggbb"`);
    return [1, 2, 3].map((i) => Number.parseInt(m[i] ?? "0", 16) / 255) as unknown as Rgb;
  }

  private words(e: Raw, key: "words" | "text", needed: boolean): string {
    const w = e[key];
    if (w === undefined && !needed) return "";
    if (typeof w !== "string") throw new Unread("text_unread", `\`${key}\` is a text`);
    if (needed && w.trim() === "") throw new Unread("text_empty", `\`${key}\` has no words in it`);
    return w;
  }

  private length(e: Raw, key: "size" | "width"): number | null {
    const v = e[key];
    if (v === undefined) return null;
    if (!isNumber(v) || v <= 0 || v > 2000) throw new Unread(`${key}_unread`, `\`${key}\` is a length in points, more than 0`);
    return v;
  }

  private box(v: unknown): Rect {
    if (!Array.isArray(v) || v.length !== 4 || !v.every(isNumber) || v.slice(2).some((n) => n < 1 || n > LARGEST))
      throw new Unread("box_unread", "A box is `[x, y, width, height]`, in points from the page's top left corner, at least 1 wide and 1 high");
    const [x, y, w, h] = v as unknown as Box;
    return { x0: x, top: y, x1: x + w, bottom: y + h };
  }

  /** The box, some of which lies on the page. */
  private onPage(r: Rect, page: Shown): Rect {
    if (r.x0 > page.w - 1 || r.top > page.h - 1 || r.x1 < 1 || r.bottom < 1)
      throw new Unread("place_outside", `A box from ${Math.round(r.x0)}, ${Math.round(r.top)} to ${Math.round(r.x1)}, ${Math.round(r.bottom)} is not on page ${page.number}, which is ${Math.round(page.w)} points wide and ${Math.round(page.h)} high as it is shown: \`box\` gives a place on it`);
    return r;
  }

  /** The text, all of whose letters can be drawn. */
  private drawable(text: string): string {
    const none = lacking(this.read.doc, text, packageFaces());
    if (none.length > 0) throw new Unread("letters_missing", `The typefaces at hand do not draw ${none.slice(0, 8).map((c) => `"${c}"`).join(", ")}: give the words without ${none.length === 1 ? "it" : "them"}, or as a picture`);
    return text;
  }

  /** The places an edit's `on` names on its page: its own boxes, or those of the words it quotes. */
  private places(e: Raw, page: Shown): Rect[] {
    const on = e["on"];
    if (Array.isArray(on)) {
      if (on.length === 0) throw new Unread("box_unread", "`on` has no box in it");
      return on.map((b) => this.onPage(this.box(b), page));
    }
    if (typeof on !== "string" || on.trim() === "") throw new Unread("edit_unread", "`on` is the page's words to mark, or a list of boxes");
    const nth = e["nth"];
    const find = (occurrence?: number): ReturnType<typeof quoted> => quoted(this.read.model, { text: on, page: String(page.number), ...(occurrence === undefined ? {} : { occurrence }) });
    const all = find();
    const times = !("code" in all) ? 1 : all.code === "quote_ambiguous" ? all.matches.length : 0;
    if (times === 0) throw new Unread("words_not_found", `Page ${page.number} does not have the words "${on}"`);
    if (nth === undefined && times > 1) throw new Unread("words_ambiguous", `Page ${page.number} has "${on}" ${times} times: \`nth\` says which, from 1`);
    if (nth !== undefined && !(isNumber(nth) && Number.isInteger(nth) && nth >= 1 && nth <= times)) throw new Unread("words_not_found", `Page ${page.number} has "${on}" ${times === 1 ? "once" : `${times} times`}, and \`nth\` is a number from 1 to ${times}`);
    const hit = find(times === 1 ? undefined : (nth as number));
    return "code" in hit ? [] : [...hit.words];
  }

  private mark(e: Raw, page: Shown): LaidMark {
    const colour = this.colour(e);
    const kind = e["mark"];
    if (kind === "highlight" || kind === "underline" || kind === "strikeout" || kind === "squiggly")
      return { kind, quads: this.places(e, page), text: this.words(e, "words", false), colour };
    if (kind !== undefined && kind !== "note" && kind !== "stamp")
      throw new Unread("edit_unread", `${shown(kind)} is no mark that is put on a page: note, stamp, highlight, underline, strikeout or squiggly`);
    const at = this.point(e, page);
    if (kind === "note") return { kind, at, text: this.words(e, "words", true), colour };
    if (kind === "stamp") return { kind, at, text: this.drawable(this.words(e, "words", true)), width: this.length(e, "width"), colour };
    if (has(e, "tick")) {
      const sign = e["tick"];
      if (sign !== "tick" && sign !== "cross") throw new Unread("edit_unread", '`tick` is "tick" or "cross"');
      return { kind: "tick", sign, at, size: this.length(e, "size"), colour };
    }
    if (has(e, "picture")) {
      const width = this.length(e, "width");
      if (width === null) throw new Unread("width_unread", "A picture takes a `width`, in points; its height follows");
      return { kind: "picture", at, width, picture: this.picture(e["picture"]) };
    }
    return { kind: "words", at, text: this.drawable(this.words(e, "text", true)), size: this.length(e, "size"), width: this.length(e, "width"), colour };
  }

  private picture(bytes: unknown): string {
    if (!(bytes instanceof Uint8Array)) throw new Unread("picture_unread", "`picture` is the bytes of a PNG or a JPEG");
    const read = readPicture(bytes, true);
    if (!read.ok) throw new Unread("picture_unread", `The picture ${read.why}: give a PNG or a JPEG`);
    const [image] = read.pages;
    if (image === undefined) throw new Unread("picture_unread", "The picture has no page");
    if (image.cut) throw new Unread("picture_unread", "The picture ends before all of it is there: give the whole file");
    const name = `picture ${this.pictures.size + 1}`;
    this.pictures.set(name, image);
    return name;
  }

  private lay(k: number, e: Raw): void {
    const page = this.page(e);
    this.ops.push({ k, op: { op: "lay", page: page.key, nm: newName(), mark: this.mark(e, page) } });
  }

  /** The mark an edit names, which this edit alone may change. */
  private named(k: number, line: string): NoteModel {
    const n = this.byLine.get(line);
    if (n === undefined) throw new Unread("line_not_found", `The file has no mark "${line}". The names are those that \`read\` gives of these same bytes`);
    const other = this.of.get(line) ?? this.gone.get(line);
    if (other !== undefined) throw new Unread("edits_overlap", `Edit ${other} of the call is of the same mark`);
    this.of.set(line, k);
    return n;
  }

  private answer(k: number, e: Raw): void {
    const line = lineIn(e["answer"]);
    const n = this.byLine.get(line);
    if (n === undefined) throw new Unread("line_not_found", `The file has no mark "${line}" to answer`);
    if (this.gone.has(line)) throw new Unread("edits_overlap", `Edit ${this.gone.get(line)} of the call takes the mark off that this one answers`);
    this.answered.set(line, k);
    this.ops.push({ k, op: { op: "reply", to: n.anchor, text: this.words(e, "words", true), expect: n.text ?? "" } });
  }

  /** The answers to a mark, and those to them. */
  private answersTo(n: NoteModel, notes: readonly NoteModel[]): NoteModel[] {
    const all = [n];
    for (const g of all) all.push(...notes.filter((x) => x.replyTo === g.anchor && !all.includes(x)));
    return all.slice(1);
  }

  /** The mark goes, and with it the answers to it, which would answer nothing. */
  private remove(k: number, line: string): void {
    // One that goes with the mark it answers may be named as well.
    if (this.gone.has(line)) return void (this.of.has(line) ? this.joined.set(k, this.of.get(line) ?? k) : this.of.set(line, k));
    const n = this.named(k, line);
    for (const g of [n, ...this.answersTo(n, this.read.model.notes)]) {
      const name = markName(g.ref);
      if (this.gone.has(name)) continue;
      const other = this.answered.get(name) ?? (g === n ? undefined : this.of.get(name));
      if (other !== undefined) throw new Unread("edits_overlap", `Edit ${other} of the call is of a mark that goes with this one`);
      this.gone.set(name, k);
      this.ops.push({ k, op: { op: "remove_note", note: g.anchor, expect: g.text ?? "" } });
    }
  }

  private change(k: number, e: Raw): void {
    const line = lineIn(e["line"]);
    const had = this.of.get(line);
    const at = had === undefined ? -1 : this.ops.findIndex((o) => o.k === had && o.op.op === "relay");
    const before = this.ops[at]?.op;
    const n = this.byLine.get(line);
    if (n === undefined) throw new Unread("line_not_found", `The file has no mark "${line}". The names are those that \`read\` gives of these same bytes`);
    const colour = this.colour(e);
    const page = has(e, "page") ? this.page(e) : null;
    const given = {
      ...(has(e, "words") ? { text: this.reworded(n, this.words(e, "words", false)) } : {}),
      ...(colour === null ? {} : { colour }),
      ...(page === null ? {} : { page: page.key }),
      ...(has(e, "box") ? { rect: this.box(e["box"]) } : {}),
    };
    if (Object.keys(given).length === 0) throw new Unread("edit_unread", "An edit of a mark gives its `words`, `colour`, `page` or `box`");
    // Two edits of one mark that ask different things of it are one.
    const joins = before?.op === "relay" && Object.keys(given).every((key) => !(key in before));
    const op = { op: "relay" as const, note: n.anchor, ...(joins ? before : {}), ...given };
    const [there] = this.read.model.pages.flatMap((p, i) => (p.key === (op.page ?? n.page) ? [this.page({ page: i + 1 })] : []));
    if (there !== undefined && (op.rect !== undefined || op.page !== undefined)) this.onPage(op.rect ?? n.rect, there);
    if (joins && had !== undefined) {
      this.ops[at] = { k: had, op };
      this.joined.set(k, had);
    } else {
      this.named(k, line);
      this.ops.push({ k, op });
    }
    // Its answers stand on the page that it stands on.
    if (page === null || page.key === n.page) return;
    for (const a of this.answersTo(n, this.read.model.notes)) if (!this.of.has(markName(a.ref))) this.ops.push({ k: had ?? k, op: { op: "relay", note: this.named(had ?? k, markName(a.ref)).anchor, page: page.key } });
  }

  /** The new words of a mark, where it can show them. */
  private reworded(n: NoteModel, words: string): string {
    const kind = MARK_KINDS[n.kind] === "stamp" ? stampKind(this.read.doc, n.ref) : MARK_KINDS[n.kind];
    if (kind === "tick" && words !== SIGN.tick && words !== SIGN.cross) throw new Unread("text_unread", `A tick says "${SIGN.tick}", and a cross "${SIGN.cross}"`);
    if ((kind === "words" || (kind === "stamp" && n.ours)) && words.trim() === "") throw new Unread("text_empty", "Words on a page say something: `{ remove: line }` takes them off");
    return kind === "words" || (kind === "stamp" && n.ours) ? this.drawable(words) : words;
  }

  private back(k: number, e: Raw): void {
    const from = this.from.get(k);
    if (from === undefined) throw new Unread("file_unreadable", "`from` is the bytes of another state of the file, a PDF that opens");
    const line = lineIn(e["back"]);
    const theirs = from.model.notes.find((n) => markName(n.ref) === line);
    if (theirs === undefined) throw new Unread("line_not_found", `The file in \`from\` has no mark "${line}"`);
    const page = pagesHere(from, this.read);
    const here = twinOf(theirs, from, this.read, page);
    // One that was taken off comes back with the answers that went with it, where it is not to come alone.
    const all = here === undefined && e["alone"] !== true ? [theirs, ...this.answersTo(theirs, from.model.notes).filter((a) => twinOf(a, from, this.read, page) === undefined)] : [theirs];
    for (const mark of all) {
      const name = markName(mark.ref);
      const other = this.backs.get(name);
      if (other !== undefined && mark === theirs) return void this.joined.set(k, other);
      if (other === undefined) this.putBack(k, mark, from, page, mark === theirs ? here : undefined);
    }
  }

  private putBack(k: number, mark: NoteModel, from: Read, pages: ReadonlyMap<PageKey, PageKey>, here: NoteModel | undefined): void {
    const page = pages.get(mark.page);
    if (page === undefined) throw new Unread("page_not_found", "The page that the mark stood on is not in the file any more");
    if (here !== undefined) this.named(k, markName(here.ref));
    this.backs.set(markName(mark.ref), k);
    const name = `file ${[...this.from.values()].indexOf(from)}`;
    this.files.set(name, { name, doc: from.doc, model: from.model });
    this.ops.push({ k, op: { op: "put_back", from: name, ref: mark.ref, page, note: here?.anchor ?? null } });
  }
}

/** The pages of another state of a file, each with the one it is here. */
function pagesHere(from: Read, read: Read): Map<PageKey, PageKey> {
  const { was } = pairPages(facesOf(from.doc, []), facesOf(read.doc, []));
  return new Map(was.flatMap((i, j) => {
    const [a, b] = [from.model.pages[i ?? -1], read.model.pages[j]];
    return a === undefined || b === undefined ? [] : [[a.key, b.key] as const];
  }));
}

/**
 * The mark of the file that a mark of another state of it is. Two may have one name, as those of a copied page do: then
 * it is the one of the same object, else the one on the same page, and else the one that no other mark is.
 */
function twinOf(mark: NoteModel, from: Read, { model }: Read, page: ReadonlyMap<PageKey, PageKey>): NoteModel | undefined {
  const like = (a: NoteModel, b: NoteModel): boolean => (a.nm === null || b.nm === null ? a.ref === b.ref && a.kind === b.kind : a.nm === b.nm);
  let [theirs, here] = [from.model.notes.filter((n) => like(mark, n)), model.notes.filter((n) => like(mark, n))];
  for (const same of [(a: NoteModel, b: NoteModel): boolean => a.ref === b.ref, (a: NoteModel, b: NoteModel): boolean => page.get(a.page) === b.page, (): boolean => true])
    for (const t of theirs) {
      const hit = here.find((h) => same(t, h));
      if (hit === undefined) continue;
      if (t === mark) return hit;
      [theirs, here] = [theirs.filter((x) => x !== t), here.filter((x) => x !== hit)];
    }
  return undefined;
}

/** What a mark's line says after its colon, taken from a new text of the line; null where the words before it changed. */
export function wordsIn(line: PdfMark, given: string): string | null {
  const flat = line.words.replace(/\r\n?|\n/gu, " ");
  const head = line.text.slice(0, line.text.length - flat.trimEnd().length).trimEnd();
  return given.startsWith(head) ? given.slice(head.length).trim() : null;
}
