// The edits of a call that are of running lines: a line of text put on many pages as a part of them, worded otherwise, or
// taken off them.
import { endingNumber, STAMP_SIZE, stampTexts } from "@agentic-office/contracts";
import { forbiddenFor } from "@agentic-office/service/core/pdf/fill";
import { stampRefused, unprintable } from "@agentic-office/service/core/pdf/notes";
import { STAMP_PLACES, type PdfOp, type StampAt, type StampSpec } from "@agentic-office/types";
import type { Refusal } from "../types.ts";
import { shown, type Raw } from "./marks.ts";
import type { Read } from "./open.ts";
import { namesOf, refusalOf, refuse } from "./said.ts";
import type { PdfRunning } from "./types.ts";

const isPlace = (v: unknown): v is StampAt => (STAMP_PLACES as readonly unknown[]).includes(v);

export class Running {
  readonly ops: { readonly k: number; readonly op: PdfOp }[] = [];
  /** The edit that names each running line of the file. */
  readonly of: Map<string, number> = new Map();
  private readonly read: Read;
  constructor(read: Read) {
    this.read = read;
  }

  /** The edit that put a running line there; one that is numbered may begin with another number once the pages are other ones. */
  by(line: PdfRunning): number | undefined {
    const stem = (words: string, numbered: boolean): string => (numbered ? words.replace(/\d+$/u, "") : words);
    return this.ops.find(({ op }) => op.op === "stamp" && op.stamp.at === line.at && stem(op.stamp.text, op.stamp.numbered) === stem(line.words, op.stamp.numbered))?.k;
  }

  /** Why the line is not put on the pages; null once it is asked. */
  put(k: number, e: Raw): Refusal | null {
    const { pages, at, numbered = false, size = STAMP_SIZE } = e;
    const count = this.read.model.pages.length;
    if (!Array.isArray(pages) || pages.length === 0) return refuse(k, "edit_unread", "`pages` is the list of the pages that the line stands on, as `[1, 2, 3]`");
    const wrong = Array.from(pages as unknown[]).findIndex((n) => !(Number.isInteger(n) && (n as number) >= 1 && (n as number) <= count));
    const none: unknown = pages[wrong];
    if (wrong >= 0) return refuse(k, "page_not_found", `The file has ${count} page${count === 1 ? "" : "s"}, and no page ${shown(none)}: a page is named by its number, from 1`);
    if (!isPlace(at)) return refuse(k, "place_unread", `\`at\` is one of ${STAMP_PLACES.map((p) => `"${p}"`).join(", ")}`);
    if (typeof numbered !== "boolean") return refuse(k, "edit_unread", "`numbered` is true or false");
    if (typeof size !== "number" || !(size >= 4 && size <= 72)) return refuse(k, "size_unread", "`size` is a length from 4 to 72 points");
    return this.stamp(k, [...new Set(pages as number[])].sort((a, b) => a - b), { at, numbered, size }, e["running"]);
  }

  remove(k: number, line: PdfRunning): Refusal | null {
    const why = this.barred(k) ?? this.cut(k, line);
    if (why === null) this.off(k, line);
    return why;
  }

  /** The line's words after the colon given anew. */
  text(k: number, line: PdfRunning, text: string): Refusal | null {
    const head = line.text.slice(0, line.text.length - line.words.length);
    if (!text.startsWith(head)) return refuse(k, "line_unread", `A running line keeps its words up to the colon, "${head.trimEnd()}", and only what follows them changes: its place and its pages are those of a new one, with the old one removed`);
    const words = text.slice(head.length).trim();
    if (words === line.words) return null;
    if (words === "") return this.remove(k, line);
    const why = this.barred(k) ?? this.cut(k, line);
    if (why !== null) return why;
    const from = this.ops.length;
    this.off(k, line);
    const no = this.stamp(k, line.pages, { at: line.at, numbered: line.numbered, size: line.size }, words);
    if (no !== null) this.ops.splice(from);
    return no;
  }

  private off(k: number, line: PdfRunning): void {
    if (!this.of.has(line.line)) this.of.set(line.line, k);
    this.ops.push({ k, op: { op: "unstamp", stamp: this.spec(line.pages, line, line.words) } });
  }

  private barred(k: number): Refusal | null {
    const no = forbiddenFor(this.read.model, "text");
    return no === null ? null : refusalOf(k, no, namesOf([]));
  }

  private spec(pages: readonly number[], o: Pick<StampSpec, "at" | "numbered" | "size">, text: string): StampSpec {
    return { pages: pages.flatMap((n) => this.read.model.pages[n - 1]?.key ?? []), at: o.at, text, numbered: o.numbered, size: o.size };
  }

  /** A line that another program split over two parts of its page is not taken out of either. */
  private cut(k: number, line: PdfRunning): Refusal | null {
    const texts = stampTexts(line.words, line.numbered, line.pages.length);
    const split = line.pages.find((n, i) => this.read.model.pages[n - 1]?.stamps.find((s) => s.at === line.at && s.text === texts[i])?.in === null);
    return split === undefined ? null : refuse(k, "line_fixed", `The running line stands on page ${split} in two parts of what the page draws, and is not taken apart`);
  }

  private stamp(k: number, pages: readonly number[], o: Pick<StampSpec, "at" | "numbered" | "size">, text: unknown): Refusal | null {
    const { doc, model } = this.read;
    const barred = this.barred(k);
    if (barred !== null) return barred;
    if (typeof text !== "string" || text.trim() === "") return refuse(k, "text_empty", "A running line has words in it");
    if (/[\r\n]/u.test(text)) return refuse(k, "text_unread", "A running line is one line of text: a second one is another edit, at another place");
    if (o.numbered && endingNumber(text) === null) return refuse(k, "text_unread", `"${text}" is numbered and does not end with a number: write the first page's, as "Page 1"`);
    const lacks = unprintable(text, false);
    if (lacks.length > 0) return refuse(k, "letters_missing", `A running line is printed in Helvetica, which has no ${lacks.map((c) => `"${c}"`).join(", ")}: \`{ page, at, text }\` puts words with them on one page`);
    if (model.meta.pdfa !== null) return refuse(k, "file_fixed", `The file says that it is PDF/A-${model.meta.pdfa}, which wants every typeface in the file, and a running line's is not: \`{ page, at, text }\` puts words on one page`);
    const op: PdfOp = { op: "stamp", stamp: this.spec(pages, o, text.trim()) };
    if (stampRefused(doc, model, [op]) !== null) {
      const bad = pages.find((n) => stampRefused(doc, model, [{ op: "stamp", stamp: this.spec([n], o, text) }]) !== null);
      return refuse(k, "page_fixed", `Page ${bad ?? ""} is drawn in a way that a line printed on it would change: leave it out of \`pages\``);
    }
    // The page has it already, or another edit of the call puts it there.
    const texts = stampTexts(text.trim(), o.numbered, pages.length);
    const there = pages.every((n, i) => model.pages[n - 1]?.stamps.some((s) => s.at === o.at && s.text === texts[i]));
    if (!(there && !this.ops.some((x) => x.k === k)) && !this.ops.some((x) => JSON.stringify(x.op) === JSON.stringify(op))) this.ops.push({ k, op });
    return null;
  }
}
