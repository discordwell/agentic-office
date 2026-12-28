// The edits of a call that are of marks: put on a page where a person clicked or dragged, answered, changed, moved, taken
// off, or put back as another state of the file has them; each as the core's own operation, or why it cannot be one.
import type { NoteModel } from "@agentic-office/contracts";
import { readPicture, type PageImage } from "@agentic-office/service/core/pdf/pictures";
import type { BringFile } from "@agentic-office/service/core/pdf/bring";
import { forbiddenFor } from "@agentic-office/service/core/pdf/fill";
import { quoted } from "@agentic-office/service/core/pdf/notes";
import { displaySize, OURS, pageTree } from "@agentic-office/service/core/pdf/read";
import type { LaidAt, LaidMark, PageKey, PdfOp, Rect, Rgb } from "@agentic-office/types";
import type { Box, Refusal } from "../types.ts";
import { markName } from "./lines.ts";
import type { Read } from "./open.ts";
import { namesOf, refusalOf, refuse } from "./said.ts";
import { ENTROPY } from "./session.ts";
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
const said = (v: unknown): string => JSON.stringify(v) ?? "nothing";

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
      else if (has(e, "remove")) this.remove(k, String(e["remove"]));
      else if (has(e, "line")) this.change(k, e);
      else this.lay(k, e);
      return null;
    } catch (error) {
      if (error instanceof Unread) return refuse(k, error.code, error.message);
      throw error;
    }
  }

  private page(e: Raw): { readonly key: PageKey; readonly w: number; readonly h: number } {
    const { model, doc } = this.read;
    const n = e["page"];
    const page = isNumber(n) ? model.pages[n - 1] : undefined;
    const node = isNumber(n) ? pageTree(doc)[n - 1] : undefined;
    if (page === undefined || node === undefined)
      throw new Unread("page_not_found", `The file has ${model.pages.length} page${model.pages.length === 1 ? "" : "s"}, and no page ${said(n)}: a page is named by its number, from 1`);
    return { key: page.key, ...displaySize(node) };
  }

  private point(e: Raw, page: { readonly w: number; readonly h: number }): LaidAt {
    const at = e["at"];
    if (!Array.isArray(at) || at.length !== 2 || !at.every(isNumber)) throw new Unread("place_unread", "`at` is a place as `[x, y]`, in points from the page's top left corner");
    const [x, y] = at as [number, number];
    if (x < 0 || y < 0 || x > page.w || y > page.h)
      throw new Unread("place_outside", `[${x}, ${y}] is not on page ${String(e["page"])}, which is ${Math.round(page.w)} points wide and ${Math.round(page.h)} high as it is shown`);
    return { x, top: y };
  }

  private colour(e: Raw): Rgb | null {
    const c = e["colour"];
    if (c === undefined) return null;
    const m = typeof c === "string" ? /^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/iu.exec(c) : null;
    if (m === null) throw new Unread("colour_unread", `${said(c)} is no colour as "#rrggbb"`);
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
    if (!Array.isArray(v) || v.length !== 4 || !v.every(isNumber) || (v[2] as number) < 0 || (v[3] as number) < 0)
      throw new Unread("box_unread", "A box is `[x, y, width, height]`, in points from the page's top left corner");
    const [x, y, w, h] = v as unknown as Box;
    return { x0: x, top: y, x1: x + w, bottom: y + h };
  }

  /** The places an edit's `on` names on its page: its own boxes, or those of the words it quotes. */
  private places(e: Raw): Rect[] {
    const on = e["on"];
    if (Array.isArray(on)) {
      if (on.length === 0) throw new Unread("box_unread", "`on` has no box in it");
      return on.map((b) => this.box(b));
    }
    if (typeof on !== "string" || on.trim() === "") throw new Unread("edit_unread", "`on` is the page's words to mark, or a list of boxes");
    const nth = e["nth"];
    const hit = quoted(this.read.model, { text: on, page: String(e["page"]), ...(isNumber(nth) ? { occurrence: nth } : {}) });
    if (!("code" in hit)) return [...hit.words];
    if (hit.code === "quote_ambiguous") throw new Unread("words_ambiguous", `Page ${String(e["page"])} has "${on}" ${hit.matches.length} times${isNumber(nth) ? `, and no ${nth}th` : ""}: \`nth\` says which, from 1`);
    throw new Unread("words_not_found", `Page ${String(e["page"])} does not have the words "${on}"`);
  }

  private mark(e: Raw, page: { readonly w: number; readonly h: number }): LaidMark {
    const colour = this.colour(e);
    const kind = e["mark"];
    if (kind === "highlight" || kind === "underline" || kind === "strikeout" || kind === "squiggly")
      return { kind, quads: this.places(e), text: this.words(e, "words", false), colour };
    if (kind !== undefined && kind !== "note" && kind !== "stamp")
      throw new Unread("edit_unread", `${said(kind)} is no mark that is put on a page: note, stamp, highlight, underline, strikeout or squiggly`);
    const at = this.point(e, page);
    if (kind === "note") return { kind, at, text: this.words(e, "words", true), colour };
    if (kind === "stamp") return { kind, at, text: this.words(e, "words", true), width: this.length(e, "width"), colour };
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
    return { kind: "words", at, text: this.words(e, "text", true), size: this.length(e, "size"), width: this.length(e, "width"), colour };
  }

  private picture(bytes: unknown): string {
    if (!(bytes instanceof Uint8Array)) throw new Unread("picture_unread", "`picture` is the bytes of a PNG or a JPEG");
    const read = readPicture(bytes, true);
    if (!read.ok) throw new Unread("picture_unread", `The picture ${read.why}: give a PNG or a JPEG`);
    const [image] = read.pages;
    if (image === undefined) throw new Unread("picture_unread", "The picture has no page");
    const name = `picture ${this.pictures.size + 1}`;
    this.pictures.set(name, image);
    return name;
  }

  private lay(k: number, e: Raw): void {
    const page = this.page(e);
    this.ops.push({ k, op: { op: "lay", page: page.key, nm: newName(), mark: this.mark(e, page) } });
  }

  /** The mark an edit names, which this edit alone may change unless `shared`. */
  private named(k: number, line: string): NoteModel {
    const n = this.byLine.get(line);
    if (n === undefined) throw new Unread("line_not_found", `The file has no mark "${line}". The names are those that \`read\` gives of these same bytes`);
    const other = this.of.get(line);
    if (other !== undefined) throw new Unread("edits_overlap", `Edit ${other} of the call is of the same mark`);
    this.of.set(line, k);
    return n;
  }

  private answer(k: number, e: Raw): void {
    const line = String(e["answer"]);
    const n = this.byLine.get(line);
    if (n === undefined) throw new Unread("line_not_found", `The file has no mark "${line}" to answer`);
    this.ops.push({ k, op: { op: "reply", to: n.anchor, text: this.words(e, "words", true), expect: n.text ?? "" } });
  }

  /** The mark goes, and with it the answers to it, which would answer nothing. */
  private remove(k: number, line: string): void {
    const n = this.named(k, line);
    const gone = [n];
    for (const g of gone) gone.push(...this.read.model.notes.filter((x) => x.replyTo === g.anchor && !gone.includes(x)));
    for (const g of gone) this.ops.push({ k, op: { op: "remove_note", note: g.anchor, expect: g.text ?? "" } });
  }

  private change(k: number, e: Raw): void {
    const line = String(e["line"]);
    const had = this.of.get(line);
    const at = had === undefined ? -1 : this.ops.findIndex((o) => o.k === had && o.op.op === "relay");
    const before = this.ops[at]?.op;
    const n = this.byLine.get(line);
    const colour = this.colour(e);
    const given = {
      ...(has(e, "words") ? { text: this.words(e, "words", false) } : {}),
      ...(colour === null ? {} : { colour }),
      ...(has(e, "page") ? { page: this.page(e).key } : {}),
      ...(has(e, "box") ? { rect: this.box(e["box"]) } : {}),
    };
    if (Object.keys(given).length === 0) throw new Unread("edit_unread", "An edit of a mark gives its `words`, `colour`, `page` or `box`");
    // Two edits of one mark that ask different things of it are one.
    if (n !== undefined && had !== undefined && before?.op === "relay" && Object.keys(given).every((key) => !(key in before))) {
      this.ops[at] = { k: had, op: { ...before, ...given } };
      this.joined.set(k, had);
      return;
    }
    this.ops.push({ k, op: { op: "relay", note: this.named(k, line).anchor, ...given } });
  }

  private back(k: number, e: Raw): void {
    const from = this.from.get(k);
    if (from === undefined) throw new Unread("file_unreadable", "`from` is the bytes of another state of the file, a PDF that opens");
    const line = String(e["back"]);
    const theirs = from.model.notes.find((n) => markName(n.ref) === line);
    if (theirs === undefined) throw new Unread("line_not_found", `The file in \`from\` has no mark "${line}"`);
    const { model } = this.read;
    const here = model.notes.find((n) => n.nm !== null && n.nm === theirs.nm) ?? model.notes.find((n) => n.ref === theirs.ref && n.kind === theirs.kind && (n.nm === null || theirs.nm === null));
    const index = from.model.pages.findIndex((p) => p.key === theirs.page);
    const page = model.pages.find((p) => p.key === theirs.page) ?? model.pages[index];
    if (page === undefined) throw new Unread("page_not_found", `The mark stood on page ${index + 1}, which the file has no more`);
    if (here !== undefined) this.named(k, markName(here.ref));
    const name = `file ${k}`;
    this.files.set(name, { name, doc: from.doc, model: from.model });
    this.ops.push({ k, op: { op: "put_back", from: name, ref: theirs.ref, page: page.key, note: here?.anchor ?? null } });
  }
}

/** What a mark's line says after its colon, taken from a new text of the line; null where the words before it changed. */
export function wordsIn(line: PdfMark, given: string): string | null {
  const flat = line.words.replace(/\r\n?|\n/gu, " ");
  const head = line.text.slice(0, line.text.length - flat.trimEnd().length).trimEnd();
  return given.startsWith(head) ? given.slice(head.length).trim() : null;
}
