// A save's page list: page-order.md read back against its layout, each PDF a line brings pages in from read beside the
// file, and the list sent as one pdf.pages, in a turn of its own after the turn that writes the fields and notes, as
// a page list writes the file whole. Its receipt starts with the page count, then says where each run of pages came
// from, what was taken out with ao's finding, what was turned, what went with the pages and what did not.
import { existsSync, readFileSync } from "node:fs";
import { basename, dirname, join } from "node:path";
import type { PdfApplied, RefusalReason } from "@agentic-office/contracts";
import {
  namedFiles,
  pageOrderDiff,
  type Brought,
  type ListedLine,
  type PageEntry,
  type PageOrder,
  type SourceRead,
} from "@agentic-office/service/ao/pdf";
import { pageCountOf } from "@agentic-office/service/core/pdf/pages";
import type { HostRecord, Paths } from "@agentic-office/host/state";
import { textIn } from "../laid.ts";
import { spans } from "../limit.ts";
import type { Ports } from "../ports.ts";
import { openPdfTurn, type PdfTurn } from "./engine.ts";
import type { PdfBase } from "./folder.ts";
import { carriedLines, countLine, listed, span } from "./pages-receipt.ts";
import { engineLine } from "./send.ts";

async function sourceRead(dir: string, name: string): Promise<SourceRead> {
  const path = join(dir, name);
  if (basename(name) !== name || !existsSync(path)) return "missing";
  return pageCountOf(new Uint8Array(readFileSync(path)));
}

/** page-order.md as the agent left it, read back; null when it is as laid out, or the folder has none. */
export async function pageOrderNow(p: Paths, base: PdfBase): Promise<PageOrder | null> {
  const laid = base.files["page-order.md"];
  const now = textIn(p.folder, "page-order.md") ?? laid;
  if (base.pages === undefined || laid === undefined || now === undefined || now === laid)
    return null;
  const reads = new Map<string, SourceRead>();
  for (const name of namedFiles(now)) reads.set(name, await sourceRead(dirname(p.file), name));
  return pageOrderDiff(now, base.pages, (name) => reads.get(name) ?? "missing");
}

/** Whether the list goes to the file: it changes the pages, and no line of it holds the whole list. */
export const toSend = (order: PageOrder | null): order is PageOrder =>
  order !== null && order.changed && !order.problems.some((x) => x.whole);

export interface PagesSent {
  readonly applied: PdfApplied | null;
  readonly refused: { readonly reason: RefusalReason; readonly engine: string } | null;
}

/** The list sent in a turn of its own on the file as the first turn left it, and that turn, closed. */
export async function pagesTurn(
  p: Paths,
  host: HostRecord,
  ports: Ports,
  order: PageOrder,
): Promise<{ readonly t: PdfTurn; readonly sent: PagesSent }> {
  const t = openPdfTurn(p, host, ports);
  const read = await t.s.read({ part: "facts" }, t.call(), t.render);
  if ("outcome" in read) throw new Error(`the save could not read ${p.name}: ${read.reason.code}`);
  const sent = await sendPages(t, order, read.projection.facts.draft);
  await t.s.closeTurn("end_of_turn");
  return { t, sent };
}

async function sendPages(t: PdfTurn, order: PageOrder, draft: number): Promise<PagesSent> {
  const pages = order.list.map((l) => ({
    page: l.page,
    ...(l.file === null ? {} : { file: l.file }),
    ...(l.turn === 0 ? {} : { turn: l.turn }),
  }));
  const out = await t.s.write("pdf.pages", { base: draft, pages }, t.call());
  return out.outcome === "applied"
    ? { applied: out, refused: null }
    : { applied: null, refused: { reason: out.reason, engine: engineLine(t, "pdf.pages", out) } };
}

/** Where each page of the written list came from while the folder lives: a page of its own keeps what it had. */
export const broughtAfter = (order: PageOrder, entries: readonly PageEntry[]): (Brought | null)[] =>
  order.list.map((l) =>
    l.file === null ? (entries[l.page - 1]?.from ?? null) : { file: l.file, page: l.page },
  );

const sourceOf = (l: ListedLine): string => (l.file === null ? "its" : `"${l.file}"`);

/** The written list in runs: "pages 1-3 were its pages 2-4", "page 5 is page 1 of "x.pdf"". */
function runsOf(list: readonly ListedLine[]): string[] {
  const runs: { at: number; first: ListedLine; n: number }[] = [];
  for (const [i, l] of list.entries()) {
    const last = runs.at(-1);
    if (last !== undefined && last.first.file === l.file && last.first.page + last.n === l.page)
      last.n++;
    else runs.push({ at: i + 1, first: l, n: 1 });
  }
  return runs.map((r) => {
    const own = r.first.file === null;
    const verb = own ? (r.n === 1 ? "was" : "were") : r.n === 1 ? "is" : "are";
    const what = span(r.first.page, r.first.page + r.n - 1);
    return `${span(r.at, r.at + r.n - 1)} ${verb} ${own ? `its ${what}` : `${what} of ${sourceOf(r.first)}`}`;
  });
}

/** Pages taken out named one by one, with ao's finding; past these, by number. */
const TOLD = 8;

const TURNED: Readonly<Record<number, string>> = {
  90: "a quarter turn right",
  180: "half a turn",
  270: "a quarter turn left",
};

const wasAt = (l: ListedLine): string =>
  l.file === null ? `its page ${l.page}` : `page ${l.page} of "${l.file}"`;

/** What the save did to the pages, in a reader's words, after the count. */
function doneLines(order: PageOrder, entries: readonly PageEntry[]): string[] {
  const kept = new Set(order.list.flatMap((l) => (l.own === null ? [] : [l.own])));
  const out = entries.filter((e) => !kept.has(e.page));
  const turned = order.list.flatMap((l, i) =>
    l.turn === 0 ? [] : [`page ${i + 1} (${wasAt(l)}) ${TURNED[l.turn] ?? ""}`],
  );
  const told = out.slice(0, TOLD).map(
    (e) =>
      `its page ${e.page}${e.from === null ? "" : ` (page ${e.from.page} of "${e.from.file}")`}, ${e.found}`,
  );
  const more = out.slice(TOLD).map((e) => e.page);
  const taken = more.length === 0 ? told : [...told, `and ${more.length} more: its pages ${spans(more)}`];
  return [
    `In order now: ${listed(runsOf(order.list))}.`,
    ...(taken.length === 0 ? [] : [`Taken out: ${taken.join("; ")}.`]),
    ...(turned.length === 0 ? [] : [`Turned as a reader sees it: ${turned.join("; ")}.`]),
  ];
}

/** Why the file's pages were not changed, with what to write instead. */
function refusedWhy(name: string, r: NonNullable<PagesSent["refused"]>): string {
  const why = r.reason;
  if (why.code === "signature_forbids") {
    const by = why.signer === null ? "" : ` by ${why.signer}`;
    const stem = name.replace(/\.pdf$/iu, "");
    return `${name} is signed${by}, and a change to its pages would break the signature, so its pages are as they were. Make a copy to change: ao new "${stem} copy.pdf" --from "${name}", then change the copy's page-order.md`;
  }
  return `${r.engine.replace(/\.$/u, "")}; its pages are as they were`;
}

/** The page list's part of the save's receipt, first in it. `entries`: the file's pages before the save. */
export function pagesSaved(
  name: string,
  order: PageOrder,
  sent: PagesSent | null,
  entries: readonly PageEntry[],
): string[] {
  const applied = sent?.applied ?? null;
  const facts = applied?.pages ?? null;
  const problems = order.problems.map(
    (x) =>
      `  page-order.md${x.line === null ? "" : ` line ${x.line}`}${x.name === "" ? "" : ` ${x.name}`}: ${x.why}.`,
  );
  const held = order.problems.some((x) => x.whole);
  return [
    countLine(name, facts?.count ?? entries.length),
    ...(facts === null
      ? []
      : [
          `Saved the pages of ${name} in the order page-order.md gives, with the file written whole.`,
          ...doneLines(order, entries),
          ...carriedLines(facts, name),
        ]),
    ...(sent?.refused == null ? [] : [`Not saved: ${refusedWhy(name, sent.refused)}.`]),
    ...(problems.length === 0
      ? []
      : [
          held
            ? `Not saved: nothing of page-order.md was written, and the pages of ${name} are as they were:`
            : "Not written:",
          ...problems,
        ]),
  ];
}
