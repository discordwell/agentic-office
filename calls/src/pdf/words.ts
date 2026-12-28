// The edits of a call that are of printed words: a line worded otherwise or taken out, and new lines under one; and what
// the core answers to them, each with the edit it is of.
import { fileLine } from "@agentic-office/contracts/pdf-view";
import { packageFaces } from "@agentic-office/runtime/faces";
import { SideStore } from "@agentic-office/runtime/ao";
import { newLineOf } from "@agentic-office/service/ao/pdf";
import { drawnLetters } from "@agentic-office/service/core/pdf/fill";
import { blackDrawn } from "@agentic-office/service/core/pdf/black";
import { forbiddenFor } from "@agentic-office/service/core/pdf/fill";
import type { NewAnswer, NewLine } from "@agentic-office/service/core/pdf/print";
import { pageView } from "@agentic-office/service/core/pdf/projection";
import { pageTree } from "@agentic-office/service/core/pdf/read";
import type { AskedAnswer, AskedLine } from "@agentic-office/service/core/pdf/words";
import { changePdfWords } from "@agentic-office/service/session/pdf";
import type { Rect, VersionId } from "@agentic-office/types";
import type { Note, Refusal } from "../types.ts";
import { PLAIN, printedOn } from "./lines.ts";
import { readOf, type Read } from "./open.ts";
import { namesOf, newLineSaid, refusalOf, refuse, wordsSaid } from "./said.ts";
import { ENTROPY } from "../file.ts";
import type { By } from "./session.ts";
import type { PdfLine, PdfPage, PdfWords } from "./types.ts";

const plain = (text: string): string => text.replace(/^#+ /u, "").replace(/\s+/gu, " ").trim();

export class Words {
  /** The edit that names each printed line of the file. */
  readonly of: Map<string, number> = new Map();
  readonly changed: { readonly k: number; readonly asked: AskedLine }[] = [];
  readonly fresh: { readonly k: number; readonly asked: NewLine }[] = [];
  private readonly read: Read;
  constructor(read: Read) {
    this.read = read;
  }

  /** The edit whose new line a printed line of the changed file holds; `page`: the one it stands on as the file was given. */
  by(line: PdfWords, page: number): number | undefined {
    return this.fresh.find(({ asked }) => asked.page === page && plain(line.text).includes(plain(asked.text)))?.k;
  }

  /** The place of a printed line among those of its page, and the line as the core writes it; null for one it does not take as it is read. */
  private at(line: PdfWords): { readonly block: number; readonly was: string } | null {
    const block = printedOn(this.read, line.page - 1).find((p) => p.line.line === line.line)?.block;
    const view = pageView(this.read.model, line.page - 1, PLAIN, true).blocks;
    const at = view.findIndex((b) => b.anchor === block);
    const was = view[at] === undefined ? "" : fileLine(view[at]);
    return was === "" ? null : { block: at, was };
  }

  private barred(k: number): Refusal | null {
    const no = forbiddenFor(this.read.model, "text");
    return no === null ? null : refusalOf(k, no, namesOf([]));
  }

  /** The line worded otherwise; "" takes it out. */
  text(k: number, line: PdfWords, given: string): Refusal | null {
    const barred = this.barred(k);
    if (barred !== null) return barred;
    // Letters that the line has already stay as it writes them.
    const now = [...given.replace(/\s*[\r\n]+\s*/gu, " ").normalize("NFC")].map((c) => (line.text.includes(c) ? c : drawnLetters(c))).join("").trim();
    if (this.of.has(line.line)) return refuse(k, "edits_overlap", `Edit ${this.of.get(line.line)} of the call is of the same line`);
    this.of.set(line.line, k);
    if (now === line.text) return null;
    if (now.replace(/\s+/gu, "") === line.text.replace(/\s+/gu, "")) return refuse(k, "line_unread", "Only the blanks between the words are other ones, and those are as wide as the page sets its lines");
    const at = this.at(line);
    if (at === null || at.was !== line.text) return refuse(k, "line_fixed", "The line has letters that the file gives no meaning, or that run to the left, and is not written: `{ page, at, text }` puts words on the page");
    if (now.startsWith("# ") !== line.text.startsWith("# ") && now !== "") return refuse(k, "line_unread", "A printed line stays a heading, with `# ` before it, or stays none: remove it, and put the new one `after` another");
    this.changed.push({ k, asked: { page: line.page, block: at.block, was: at.was, now } });
    return null;
  }

  /** New lines under a printed one, or at the head of a page. */
  after(k: number, line: PdfWords | PdfPage, text: unknown): Refusal | null {
    const barred = this.barred(k);
    if (barred !== null) return barred;
    if (typeof text !== "string" || text.trim() === "") return refuse(k, "text_empty", "`text` has the words of the new line, a line for each");
    const at = line.part === "pages" ? null : this.at(line);
    if (line.part !== "pages" && at === null) return refuse(k, "line_fixed", "The line has letters that the file gives no meaning, so that none is put under it");
    // Lines that several edits put under one line stand in the order of the edits.
    const under = at?.block ?? null;
    let after = this.fresh.findLast((f) => f.asked.page === line.page && f.asked.under === under)?.asked ?? null;
    for (const said of text.split(/\r\n?|\n/u).filter((l) => l.trim() !== "")) {
      const read = newLineOf(drawnLetters(said));
      if ("unread" in read) return refuse(k, "text_unread", `"${said.slice(0, 60)}" cannot be read as a line: what stands in braces before its words is its place and look, as \`{40% down, 14 pt, bold}\``);
      const asked: NewLine = { page: line.page, under, after, row: null, ...read };
      this.fresh.push({ k, asked });
      after = asked;
    }
    return null;
  }

  get any(): boolean {
    return this.changed.length + this.fresh.length > 0;
  }
}

export interface WordsMade {
  readonly file: Uint8Array;
  readonly read: Read;
  readonly refused: readonly Refusal[];
  readonly notes: readonly Note[];
}

/** The words written into the file, which is written whole; or why any of them is not. */
export async function wordsWritten(read: Read, { changed, fresh }: Words, by: By): Promise<WordsMade> {
  const none = { file: read.doc.bytes, read, notes: [] };
  const r = await changePdfWords(
    { bytes: read.doc.bytes, version: "call" as VersionId },
    { changed: changed.map((c) => c.asked), fresh: fresh.map((f) => f.asked), plain: true },
    {
      engine: read.engine,
      second: null,
      sidecar: new SideStore({ load: () => Promise.resolve(null), save: () => Promise.resolve() }, by.now),
      entropy: ENTROPY,
      fonts: packageFaces(),
      held: read.draft,
    },
  );
  const on = (page: number | undefined): (number | null)[] => {
    const ks = [...new Set([...changed, ...fresh].filter((x) => page === undefined || x.asked.page === page).map((x) => x.k))];
    return page === undefined && ks.length > 1 ? [null] : ks;
  };
  if (r.k === "refused") return { ...none, refused: [refusalOf(null, r.reason, namesOf([]))] };
  if (r.k === "failed") return { ...none, refused: on(r.page).map((k) => refuse(k, "check_failed", "The page did not show these words as asked once they were written, or something beside them changed, so nothing is written: `{ page, at, text }` puts words on a page")) };
  const kOf = (a: AskedAnswer): number => changed.find((c) => c.asked === a.asked)?.k ?? 0;
  const kOfNew = (a: NewAnswer): number => {
    const own = fresh.find((f) => f.asked === a.line);
    // A row put into a line that is worded otherwise is of that line's edit.
    return own?.k ?? changed.find((c) => c.asked.page === a.line.page && c.asked.block === a.line.under)?.k ?? 0;
  };
  const refused = [
    ...r.answers.flatMap((a) => ("refused" in a ? [refuse(kOf(a), ...wordsSaid(a.refused, a.asked.now === ""))] : [])),
    ...r.printed.flatMap((a) => ("refused" in a ? [refuse(kOfNew(a), ...newLineSaid(a.refused))] : [])),
  ];
  if (refused.length > 0) return { ...none, refused };
  if (r.k === "nothing") return { ...none, refused: [] };
  const hides = await underBlack(read, readOf(r.draft, read.engine), new Set([...changed, ...fresh].map((x) => x.asked.page - 1)));
  if (hides !== null) return { ...none, refused: on(hides + 1).map((k) => refuse(k, "no_room", "The line has black in it, and words beside it would go under that: give fewer letters before it, or as many as there were")) };
  const notes = r.answers.flatMap((a) => ("refused" in a ? [] : a.standIns)).map((s): Note => ({
    code: "other_typeface",
    line: null,
    said: `"${s.text}" is in ${s.used}, as the part of ${s.wanted} in the file has no ${s.lacks.map((c) => `"${c}"`).join(", ")}.`,
  }));
  return { file: r.bytes, read: readOf(r.draft, read.engine), refused: [], notes };
}

/** The first of the pages, from 0, on which words stand under black now where none did before; null where none does. */
async function underBlack(was: Read, now: Read, pages: ReadonlySet<number>): Promise<number | null> {
  const nodes = pageTree(was.doc);
  const black = new Map([...pages].map((p) => [p, [...(nodes[p] === undefined ? [] : blackDrawn(was.doc, nodes[p])), ...(was.model.pages[p]?.darkBoxes ?? []).map((b) => b.rect)]] as const).filter(([, boxes]) => boxes.length > 0));
  if (black.size === 0) return null;
  const [before, after] = [await was.engine.open(was.doc.plain, 20_000), await was.engine.open(now.doc.plain, 20_000)];
  if ("refused" in before || "refused" in after) return null;
  try {
    for (const [page, boxes] of black) {
      const [had, has] = [await before.chars(page), await after.chars(page)];
      const under = (chars: typeof had, b: Rect): boolean => chars.some((c) => c.ch.trim() !== "" && (c.rect.x0 + c.rect.x1) / 2 > b.x0 && (c.rect.x0 + c.rect.x1) / 2 < b.x1 && (c.rect.top + c.rect.bottom) / 2 > b.top && (c.rect.top + c.rect.bottom) / 2 < b.bottom);
      if (boxes.some((b) => !under(had, b) && under(has, b))) return page;
    }
    return null;
  } finally {
    before.close();
    after.close();
  }
}

/** Whether a line is one that new lines can stand under. */
export const isUnder = (l: PdfLine): l is PdfWords | PdfPage => l.part === "words" || l.part === "pages";
