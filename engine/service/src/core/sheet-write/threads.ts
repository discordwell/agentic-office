// Threaded comments written ([MS-XLSX] 2.6.207): a comment of a cell with its answers, each by a person of the
// workbook's list, and the words of the note that Excel keeps under a thread for programs that do not know threads.
import { digest } from "@agentic-office/crypto/keyless";
import type { PartName } from "@agentic-office/types";
import { xstring } from "../calc/cells.ts";
import type { PartPlan } from "../deck-write/parts.ts";
import { nextPartName, XML_DECLARATION } from "../opc/edits.ts";
import { relationshipsOf } from "../opc/index.ts";
import { cellText, childNamed, childrenNamed, removal } from "../refs/sheet-xml.ts";
import { relOfType } from "../sml/book-parts.ts";
import type { SheetModel, WorkbookModel } from "../sml/index.ts";
import { THREADED } from "../sml/notes.ts";
import { attribute, elementRange, escapeAttribute, lastChild, tagName } from "../xml/index.ts";
import type { XmlTokens } from "../xml/tokenize.ts";

const PERSON_REL = "http://schemas.microsoft.com/office/2017/10/relationships/person";
const PERSON_TYPE = "application/vnd.ms-excel.person+xml";
const Q = (value: string): string => `"${escapeAttribute(value, '"')}"`;

/** Who writes, and when: "2027-04-03T09:00:00.00", as Excel writes the time of a comment. */
export interface WrittenBy {
  readonly author: string;
  readonly date: string;
}

/** An id in braces for `seed` that `text` does not hold yet. */
function guid(seed: string, text: string): string {
  for (let n = 0; ; n++) {
    const h = digest("sha256", new TextEncoder().encode(`${seed} ${n}`)).slice("sha256:".length).toUpperCase();
    const id = `{${h.slice(0, 8)}-${h.slice(8, 12)}-4${h.slice(13, 16)}-8${h.slice(17, 20)}-${h.slice(20, 32)}}`;
    if (!text.includes(id)) return id;
  }
}

/** The prefix the elements of a part go by, "" or "x:". */
const prefixIn = (t: XmlTokens): string => /^[^:]*:/u.exec(tagName(t, t.root))?.[0] ?? "";

/** The people of a workbook, who write in its threads: each once, whichever sheets they write on. */
export class People {
  readonly #plan: PartPlan;
  readonly #book: WorkbookModel;
  readonly #used: string[];
  readonly #list: PartName | null;
  readonly #t: XmlTokens | null;
  readonly #ids = new Map<string, string>();
  #fresh = "";

  constructor(plan: PartPlan, book: WorkbookModel, used: string[]) {
    [this.#plan, this.#book, this.#used] = [plan, book, used];
    this.#list = relOfType(relationshipsOf(plan.doc, book.part), "person")?.part ?? null;
    this.#t = this.#list === null ? null : plan.tokens(this.#list);
  }

  /** The id of a person, who is put on the list where nobody of that name is. */
  id(author: string): string {
    const t = this.#t;
    const known = t === null ? undefined : childrenNamed(t, t.root, "person").find((p) => attribute(t, p, "displayName") === author);
    const id = (t === null || known === undefined ? undefined : attribute(t, known, "id")) ?? this.#ids.get(author);
    if (id !== undefined) return id;
    const own = guid(`person ${author}`, (t?.source ?? "") + this.#fresh);
    this.#ids.set(author, own);
    this.#fresh += `<${t === null ? "" : prefixIn(t)}person displayName=${Q(author)} id="${own}" userId=${Q(author)} providerId="None"/>`;
    return own;
  }

  finish(): void {
    if (this.#fresh === "") return;
    if (this.#t !== null && this.#list !== null) return this.#plan.splice(this.#list, lastChild(this.#t, this.#t.root, this.#fresh));
    const part = nextPartName(this.#plan.doc, "/xl/persons/", "person", "xml", this.#used);
    this.#used.push(part);
    this.#plan.add(part, `${XML_DECLARATION}<personList xmlns="${THREADED}">${this.#fresh}</personList>`, PERSON_TYPE);
    this.#plan.relate(this.#book.part, PERSON_REL, { part });
  }
}

/** The threads of a sheet that has some. */
export class Threads {
  readonly #plan: PartPlan;
  readonly #part: PartName;
  readonly #t: XmlTokens;
  readonly #people: People;
  #fresh = "";

  constructor(plan: PartPlan, sheet: SheetModel, people: People) {
    const part = relOfType(relationshipsOf(plan.doc, sheet.part), "threadedComment")?.part;
    if (part == null) throw new RangeError(`${sheet.name} has no threads`);
    [this.#plan, this.#part, this.#t, this.#people] = [plan, part, plan.tokens(part), people];
  }

  /** A cell's comments, the first one first. */
  #on(row: number, col: number): number[] {
    const all = childrenNamed(this.#t, this.#t.root, "threadedComment").filter((el) => attribute(this.#t, el, "ref") === cellText(row, col));
    const isAnswer = (el: number): boolean => attribute(this.#t, el, "parentId") !== undefined;
    return [...all.filter((el) => !isAnswer(el)), ...all.filter(isAnswer)];
  }

  #put(row: number, col: number, text: string, by: WrittenBy, parent?: string): string {
    const person = this.#people.id(by.author);
    const [ref, p] = [cellText(row, col), prefixIn(this.#t)];
    const id = guid(`comment ${ref} ${parent ?? ""} ${by.author} ${by.date} ${text}`, this.#t.source + this.#fresh);
    this.#fresh += `<${p}threadedComment ref="${ref}" dT="${by.date}" personId="${person}" id="${id}"${parent === undefined ? "" : ` parentId="${parent}"`}>${this.#words(text)}</${p}threadedComment>`;
    return id;
  }

  #words(text: string): string {
    const p = prefixIn(this.#t);
    return `<${p}text xml:space="preserve">${xstring(text)}</${p}text>`;
  }

  /** The id of a cell's comment, by which its answers and its note name it. */
  idOn(row: number, col: number): string | undefined {
    const [first] = this.#on(row, col);
    return first === undefined ? undefined : attribute(this.#t, first, "id");
  }

  /** An answer under a cell's comment; false where that has no id to answer to. */
  answer(row: number, col: number, text: string, by: WrittenBy): boolean {
    const id = this.idOn(row, col);
    if (id === undefined) return false;
    this.#put(row, col, text, by, id);
    return true;
  }

  /** Other words for the comment itself; whom it named stand in the old ones. */
  reword(row: number, col: number, text: string): void {
    const t = this.#t;
    const [first] = this.#on(row, col);
    if (first === undefined) return;
    for (const name of ["text", "mentions"]) {
      const el = childNamed(t, first, name);
      if (el !== undefined) this.#plan.splice(this.#part, name === "text" ? { ...elementRange(t, el), text: this.#words(text) } : removal(t, el));
    }
  }

  /** Takes a cell's comment out with its answers. */
  remove(row: number, col: number): void {
    for (const el of this.#on(row, col)) this.#plan.splice(this.#part, removal(this.#t, el));
  }

  /** A comment of its own on a cell, whose id its note's author names. */
  start(row: number, col: number, text: string, by: WrittenBy): string {
    return this.#put(row, col, text, by);
  }

  finish(): void {
    if (this.#fresh !== "") this.#plan.splice(this.#part, lastChild(this.#t, this.#t.root, this.#fresh));
  }
}

const OLDER = "[Threaded comment]\n\nYour version of Excel allows you to read this threaded comment; however, any edits to it will get removed if the file is opened in a newer version of Excel. Learn more: https://go.microsoft.com/fwlink/?linkid=870924";

/** What the note under a thread says: Excel's words to its reader, in the language `was` has them in, then each comment under what it is. */
export function noteUnder(was: string | null, comments: readonly string[]): string {
  const [head = "", ...parts] = (was ?? "").split(/\n+(?=[^\n]*:\n {4})/u);
  const word = (k: number, or: string): string => /^[^\n]*:(?=\n)/u.exec(parts[k] ?? "")?.[0] ?? or;
  const [first, other] = [word(0, "Comment:"), word(1, "Reply:")];
  return `${/^\[/u.test(head) ? head : OLDER}\n\n${comments.map((c, k) => `${k === 0 ? first : other}\n    ${c}`).join("\n")}`;
}
