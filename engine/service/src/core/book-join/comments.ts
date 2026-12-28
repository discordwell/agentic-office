// Comments taken from `theirs`: a note with its author, and a thread as the thread it is, with the people of it and the
// note that Excel keeps under it for older programs.
import type { PartName, SheetKey } from "@agentic-office/types";
import { itemOf } from "../book-pairs/index.ts";
import type { PartPlan } from "../deck-write/parts.ts";
import { contentTypeOf, nextPartName, relationshipsOf, XML_DECLARATION } from "../opc/index.ts";
import type { HolderBook } from "../refs/index.ts";
import { cellText, childrenNamed, removal, tokensOf } from "../refs/sheet-xml.ts";
import { writeNotes, type NoteWrite } from "../sheet-write/notes.ts";
import type { Note, SheetModel } from "../sml/index.ts";
import { relOfType } from "../sml/book-parts.ts";
import { readComments, THREADED } from "../sml/notes.ts";
import { attribute, escapeAttribute, lastChild } from "../xml/index.ts";
import { ledAreas, type Onto } from "./asks.ts";
import { typesOf } from "./carry.ts";
import { grafted } from "./graft.ts";

interface Put {
  readonly notes: readonly Note[];
  readonly from: SheetModel;
  readonly row: number;
  readonly col: number;
}
/** What is to be done to the comments of one sheet of the file made: cells that lose theirs, then those that get one. */
export interface CommentWork {
  readonly key: SheetKey;
  readonly gone: { readonly row: number; readonly col: number }[];
  readonly puts: Put[];
}

type Clashed = (item: string, its: string | null, over: readonly { readonly top: number; readonly left: number; readonly bottom: number; readonly right: number }[]) => "now" | "theirs";

const words = (notes: readonly Note[]): string => notes.map((n) => n.text.replace(/\s+/gu, " ").trim()).join("\n");
const cellOf = (n: readonly Note[]): { readonly row: number; readonly col: number } | undefined => n[0]?.at;

export function commentsOf(o: Onto, book: HolderBook, clashed: Clashed): CommentWork {
  const work: CommentWork = { key: o.key, gone: [], puts: [] };
  const made = book.model.sheets.find((s) => s.key === o.key);
  const at = (row: number, col: number): { row: number; col: number } | null => {
    const [a] = ledAreas(o.routes.theirs, o.sheet.key, [{ top: row, bottom: row, left: col, right: col }]);
    return a === undefined ? null : { row: a.top, col: a.left };
  };
  const on = (row: number, col: number): readonly Note[] => made?.notes.filter((n) => n.at.row === row && n.at.col === col) ?? [];
  const put = (notes: readonly Note[], item: string, its: string | null): void => {
    const cell = cellOf(notes);
    const to = cell === undefined ? null : at(cell.row, cell.col);
    if (to === null) return;
    const has = on(to.row, to.col);
    if (words(has) === words(notes)) return;
    if (its !== null && clashed(item, its, [{ top: to.row, bottom: to.row, left: to.col, right: to.col }]) === "now") return;
    // One on a line that both sides put in, where the other wrote another.
    if (its === null && has.length > 0 && item.startsWith("added ") && clashed(item, null, [{ top: to.row, bottom: to.row, left: to.col, right: to.col }]) === "now") return;
    // A cell has one: another's own that stands there without a change of its own is what the change was made to.
    if (has.length > 0) work.gone.push(to);
    work.puts.push({ notes, from: o.sheet, ...to });
  };
  const own = o.meanwhile;
  const itsAt = (row: number, col: number): string | null => {
    if (own === null) return null;
    const k = own.did.notes.findIndex((n) => {
      const [was, is] = [cellOf(n.old), cellOf(n.now)];
      const base = was ?? (is === undefined ? undefined : { row: own.s.map.rows.from(is.row), col: own.s.map.cols.from(is.col) });
      return base?.row === row && base.col === col;
    });
    return k < 0 ? null : itemOf.thing(own.s, "notes", k);
  };
  for (const [k, c] of o.did.notes.entries()) {
    const item = o.item("notes", k);
    if (item === null) continue;
    const was = cellOf(c.old) ?? baseOf(o, cellOf(c.now));
    const its = was === undefined ? null : itsAt(was.row, was.col);
    if (c.now.length > 0) {
      put(c.now, item, its);
      continue;
    }
    const [row, col] = was === undefined || own === null ? [null, null] : [own.s.map.rows.to(was.row), own.s.map.cols.to(was.col)];
    const [there] = row === null || col === null || own === null ? [] : ledAreas(o.routes.now, own.s.now.key, [{ top: row, bottom: row, left: col, right: col }]);
    if (there === undefined || on(there.top, there.left).length === 0) continue;
    if (its !== null && clashed(item, its, [there]) === "now") continue;
    work.gone.push({ row: there.top, col: there.left });
  }
  // Those on lines that are new come with them.
  const told = new Set(o.did.notes.flatMap((n) => n.now));
  for (const notes of Map.groupBy(o.sheet.notes, (n) => `${n.at.row},${n.at.col}`).values()) {
    const cell = cellOf(notes);
    if (cell === undefined || told.has(notes[0] as Note)) continue;
    const line = o.newLine(cell.row, cell.col);
    if (line !== null || o.isNew(cell.row, cell.col)) put(notes, line ?? "", null);
  }
  return work;
}

const baseOf = (o: Onto, at: { readonly row: number; readonly col: number } | undefined): { readonly row: number; readonly col: number } | undefined => {
  if (at === undefined || o.lines === null) return undefined;
  const [row, col] = [o.lines.rows.from(at.row), o.lines.cols.from(at.col)];
  return row === null || col === null ? undefined : { row, col };
};

export const hasWork = (w: CommentWork): boolean => w.gone.length + w.puts.length > 0;

/** Takes off the comments that go, threads with their notes. */
export function takeOff(plan: PartPlan, book: HolderBook, work: readonly CommentWork[]): void {
  for (const w of work) {
    const s = book.model.sheets.find((x) => x.key === w.key);
    if (s?.part == null || w.gone.length === 0) continue;
    const cells = new Set(w.gone.map((c) => `${c.row},${c.col}`));
    writeNotes(plan, s, w.gone.map((c) => ({ ...c, text: null, author: "" })), cells, []);
    const thread = relOfType(relationshipsOf(plan.doc, s.part), "threadedComment")?.part;
    if (thread == null) continue;
    const t = plan.tokens(thread);
    const refs = new Set(w.gone.map((c) => cellText(c.row, c.col)));
    for (const el of childrenNamed(t, t.root, "threadedComment")) if (refs.has(attribute(t, el, "ref") ?? "")) plan.splice(thread, removal(t, el));
  }
}

/** Puts on those that come, on a package that has none on their cells. */
export function putOn(plan: PartPlan, book: HolderBook, theirs: HolderBook, work: readonly CommentWork[]): void {
  const used: string[] = [];
  const people = new People(plan, book, theirs, used);
  for (const w of work) {
    const s = book.model.sheets.find((x) => x.key === w.key);
    if (s?.part == null || w.puts.length === 0) continue;
    const writes: NoteWrite[] = [];
    let threads = "";
    for (const p of w.puts) {
      const [first] = p.notes;
      if (first === undefined) continue;
      if (!first.threaded) {
        writes.push({ row: p.row, col: p.col, text: first.text, author: first.author });
        continue;
      }
      const t = tokensOf(theirs.doc, first.part);
      const own = childrenNamed(t, t.root, "threadedComment").filter((el) => attribute(t, el, "ref") === cellText(first.at.row, first.at.col));
      threads += own.map((el) => grafted(t, el, { prefix: "", attr: (_, name, value) => (name === "ref" ? cellText(p.row, p.col) : name === "personId" ? people.id(value) : value) })).join("");
      const id = own[0] === undefined ? undefined : attribute(t, own[0], "id");
      writes.push({ row: p.row, col: p.col, text: underThread(theirs, p.from, first) ?? words(p.notes), author: id === undefined ? first.author : `tc=${id}` });
    }
    writeNotes(plan, s, writes, new Set(), used);
    if (threads !== "") putThreads(plan, theirs, s.part, w.puts, threads, used);
  }
  people.finish();
}

/** The words of the note that `theirs` keeps under a thread. */
function underThread(theirs: HolderBook, s: SheetModel, first: Note): string | null {
  const part = relOfType(relationshipsOf(theirs.doc, s.part), "comments")?.part;
  if (part == null) return null;
  return readComments(tokensOf(theirs.doc, part), part, s.key).find((n) => n.at.row === first.at.row && n.at.col === first.at.col)?.text ?? null;
}

function putThreads(plan: PartPlan, theirs: HolderBook, sheet: PartName, puts: readonly Put[], xml: string, used: string[]): void {
  const has = relOfType(relationshipsOf(plan.doc, sheet), "threadedComment")?.part;
  if (has != null) {
    const t = plan.tokens(has);
    plan.splice(has, lastChild(t, t.root, xml));
    return;
  }
  const from = puts.find((p) => p.notes[0]?.threaded === true);
  const rel = from === undefined ? undefined : relOfType(relationshipsOf(theirs.doc, from.from.part), "threadedComment");
  if (rel?.part == null) return;
  const part = nextPartName(plan.doc, "/xl/threadedComments/", "threadedComment", "xml", used);
  used.push(part);
  plan.add(part, `${XML_DECLARATION}<ThreadedComments xmlns="${THREADED}">${xml}</ThreadedComments>`, contentTypeOf(typesOf(theirs.doc), rel.part));
  plan.relate(sheet, rel.type, { part });
}

/** The people that threads name, each once in the file. */
class People {
  readonly #plan: PartPlan;
  readonly #book: HolderBook;
  readonly #theirs: HolderBook;
  readonly #used: string[];
  readonly #ids = new Map<string, string>();
  #fresh = "";

  constructor(plan: PartPlan, book: HolderBook, theirs: HolderBook, used: string[]) {
    [this.#plan, this.#book, this.#theirs, this.#used] = [plan, book, theirs, used];
  }

  #list(of: HolderBook): PartName | null {
    return relOfType(relationshipsOf(of.doc, of.model.part), "person")?.part ?? null;
  }

  /** The id here of a person of the other file. */
  id(theirs: string): string {
    const had = this.#ids.get(theirs);
    if (had !== undefined) return had;
    this.#ids.set(theirs, theirs);
    const [list, own] = [this.#list(this.#theirs), this.#list(this.#book)];
    if (list === null) return theirs;
    const t = tokensOf(this.#theirs.doc, list);
    const el = childrenNamed(t, t.root, "person").find((p) => attribute(t, p, "id") === theirs);
    const [o, has] = own === null ? [null, []] : ((x) => [x, childrenNamed(x, x.root, "person")] as const)(tokensOf(this.#book.doc, own));
    if (el === undefined || (o !== null && has.some((p) => attribute(o, p, "id") === theirs))) return theirs;
    const same = o === null ? undefined : has.find((p) => ["displayName", "userId", "providerId"].every((a) => attribute(o, p, a) === attribute(t, el, a)));
    if (o !== null && same !== undefined) {
      const id = attribute(o, same, "id") ?? theirs;
      this.#ids.set(theirs, id);
      return id;
    }
    this.#fresh += grafted(t, el, { prefix: "" });
    return theirs;
  }

  finish(): void {
    if (this.#fresh === "") return;
    const own = this.#list(this.#book);
    if (own !== null) {
      const t = this.#plan.tokens(own);
      this.#plan.splice(own, lastChild(t, t.root, this.#fresh));
      return;
    }
    const list = this.#list(this.#theirs);
    const rel = relationshipsOf(this.#theirs.doc, this.#theirs.model.part).find((r) => r.part === list);
    if (list === null || rel === undefined) return;
    const part = nextPartName(this.#plan.doc, "/xl/persons/", "person", "xml", this.#used);
    this.#used.push(part);
    this.#plan.add(part, `${XML_DECLARATION}<personList xmlns="${escapeAttribute(THREADED)}">${this.#fresh}</personList>`, contentTypeOf(typesOf(this.#theirs.doc), list));
    this.#plan.relate(this.#book.model.part, rel.type, { part });
  }
}
