// One --from of a new PDF: a file, which pages of it, turned or not, and how one that is no PDF is drawn, as
// `form.pdf · pages 1-2, 5`, `scan.pdf · turn right` or `talk.pptx · 3 slides a page · pages 2-4`.
import { existsSync, readFileSync } from "node:fs";
import { basename } from "node:path";
import type { PageTurn, PrintSettings } from "@agentic-office/types";
import { turnOf } from "@agentic-office/service/ao/pdf";
import { spansOf, type PageSpan } from "@agentic-office/service/core/pdf/pages";
import { printKind, readPrint } from "@agentic-office/service/print";
import { splitFrom } from "../from-arg.ts";
import { MADE, makeLine, oldFile } from "../old-forms.ts";

export interface Source {
  readonly path: string;
  readonly name: string;
  readonly bytes: Uint8Array;
  /** The print settings of a Word file, workbook, deck or picture; null for a PDF. */
  readonly print: PrintSettings | null;
  /** The pages asked, null for every one. */
  readonly pages: readonly PageSpan[] | null;
  readonly turn: PageTurn;
}

const isPdfBytes = (bytes: Uint8Array): boolean =>
  Buffer.from(bytes.subarray(0, 1024)).toString("latin1").includes("%PDF-");

/** The pages and the turn the words after a file's name ask for, and the other words; or the words not read. */
function askedOf(words: string): (Pick<Source, "pages" | "turn"> & { readonly rest: string }) | { readonly unread: string } {
  const parts = words.split("·").map((p) => p.trim()).filter((p) => p !== "");
  const pages: PageSpan[] = [];
  const rest: string[] = [];
  let turn: PageTurn = 0;
  for (const part of parts) {
    const said = /^pages?\s+(.+)$/isu.exec(part)?.[1];
    const spans = said === undefined ? [] : spansOf(said);
    if (spans === null) return { unread: part };
    pages.push(...spans);
    const turned = turnOf(part);
    if (said === undefined && turned === null) rest.push(part);
    turn = turned ?? turn;
  }
  return { pages: pages.length === 0 ? null : pages, turn, rest: rest.join(" · ") };
}

/** Why a source cannot give its pages, or the source. */
export function sourceOf(arg: string): Source | string {
  const { path, words } = splitFrom(arg);
  const name = basename(path);
  if (!existsSync(path)) return `ao: no file ${path}: nothing was made`;
  const old = oldFile(path);
  if (old !== null)
    return `ao: ${name} is ${old.what}, which ao does not draw as pages: nothing was made. Make ${MADE[old.to]} from it first, ${makeLine(path, old)}, and give that file.`;
  const asked = askedOf(words);
  if ("unread" in asked)
    return `ao: "${asked.unread}" names no pages ao reads: nothing was made. Write them by number, as "${name} · pages 1-2, 5".`;
  const { pages, turn, rest } = asked;
  const bytes = new Uint8Array(readFileSync(path));
  const kind = printKind(name);
  if (kind !== null) {
    const read = readPrint(kind, rest);
    return read.ok ? { path, name, bytes, print: read.settings, pages, turn } : `ao: ${name}: ${read.why}. Nothing was made.`;
  }
  if (rest !== "")
    return `ao: print settings are for a Word file, workbook or deck, and ${name} is not one: nothing was made. In place of "${rest}" a PDF takes its pages by number, "${name} · pages 1-2, 5", or a turn, "${name} · turn right".`;
  return isPdfBytes(bytes)
    ? { path, name, bytes, print: null, pages, turn }
    : `ao: ${name} is not a PDF, Word file, workbook, deck or picture: nothing was made. Give the files whose pages the new file takes.`;
}
