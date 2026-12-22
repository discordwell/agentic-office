// A save's page list: page-order.md read back against its layout, each PDF a line brings pages in from read beside the
// file, and the list sent as one pdf.pages, in a turn of its own after the turn that writes the fields and notes, as
// a page list writes the file whole. Its receipt starts with the page count, then says where each run of pages came
// from, what was taken out with ao's finding, what was turned, what went with the pages and what did not.
import { readFileSync } from "node:fs";
import type { PdfApplied, PdfEngine, RefusalReason } from "@agentic-office/contracts";
import type { OfficeConverter } from "@agentic-office/contracts/render";
import {
  namedFiles,
  namedKey,
  pageFile,
  pageOrderDiff,
  type Brought,
  type ListedLine,
  type Named,
  type PageEntry,
  type PageOrder,
  type SourceRead,
} from "@agentic-office/service/ao/pdf";
import { pageCountOf } from "@agentic-office/service/core/pdf/pages";
import { drawPicture, drawSource, paperOfPdf, printWords, type Drawn } from "@agentic-office/service/print";
import type { HostRecord, Paths } from "@agentic-office/host/state";
import { textIn } from "../laid.ts";
import { spans, type Limit } from "../limit.ts";
import { fileNamed, nearest, foldersOf } from "../named-file.ts";
import { bringsPages, type Ports } from "../ports.ts";
import { openPdfTurn, type PdfTurn } from "./engine.ts";
import type { PdfBase } from "./folder.ts";
import { drawnFrom, drawnLines } from "./drawn-receipt.ts";
import { carriedLines, countLine, listed, span, TURNED } from "./pages-receipt.ts";
import { pictureLines, picturesOf } from "./picture-receipt.ts";
import { engineLine } from "./send.ts";

const PROGRAM = { deck: "PowerPoint", workbook: "Excel", word: "Word" } as const;

/** page-order.md read back, with the drawing of each Word file, workbook, deck or picture it brings pages in from. */
export type SavedOrder = PageOrder & {
  readonly drawn: ReadonlyMap<string, { readonly name: string; readonly drawn: Drawn }>;
};

/** How a save draws a file a line brings in: the host's converter, null where there is none, by the call's limit. */
export interface Drawer {
  readonly converter: OfficeConverter | null;
  /** What reads the words of a drawing. */
  readonly engine: PdfEngine;
  readonly limit: Limit;
}

async function sourceRead(
  p: Paths,
  named: Named,
  drawer: Drawer,
  drawn: Map<string, { readonly name: string; readonly drawn: Drawn }>,
): Promise<SourceRead> {
  const { name, print } = named;
  const path = fileNamed(foldersOf(p), name);
  if (path === null) return { nearest: nearest(foldersOf(p), name, bringsPages) };
  const bytes = new Uint8Array(readFileSync(path));
  if (print === null) return pageCountOf(bytes);
  if (print.kind === "picture") {
    const read = drawPicture(bytes, print, await paperOfPdf(new Uint8Array(readFileSync(p.file))));
    if (!read.ok)
      return {
        refused: `"${name}" ${read.why}: nothing was brought in from it${read.kind ? ". ao reads JPEG, PNG and TIFF: make a JPEG of it, put it beside this file and bring that in" : ""}`,
      };
    drawn.set(namedKey(named), { name, drawn: read.drawn });
    return { count: read.drawn.pages };
  }
  const program = PROGRAM[print.kind];
  if (drawer.converter === null)
    return {
      refused: `drawing "${name}" as pages needs LibreOffice (soffice), which is not installed here: nothing was brought in from it. Install it, or export a PDF from ${program}, put it beside this file and bring that PDF in`,
    };
  const r = await drawSource({ name, bytes }, print, drawer.converter, drawer.limit.left(), drawer.engine);
  if (!r.ok && r.why === "asked")
    return { refused: `"${name}" was not drawn as pages: ${r.detail}; nothing was brought in from it` };
  if (!r.ok)
    return {
      refused: `"${name}" was not drawn as pages (${r.why === "late" ? `LibreOffice did not draw it within ao's ${drawer.limit.seconds} s` : r.detail}): nothing was brought in from it. Export a PDF from ${program} and bring that PDF in`,
    };
  drawn.set(namedKey(named), { name, drawn: r.drawn });
  return { count: r.drawn.pages };
}

/** page-order.md as the agent left it, read back; null when it is as laid out, or the folder has none. */
export async function pageOrderNow(p: Paths, base: PdfBase, drawer: Drawer): Promise<SavedOrder | null> {
  const laid = base.files["page-order.md"];
  const now = textIn(p.folder, "page-order.md") ?? laid;
  if (base.pages === undefined || laid === undefined || now === undefined || now === laid)
    return null;
  const reads = new Map<string, SourceRead>();
  const drawn = new Map<string, { readonly name: string; readonly drawn: Drawn }>();
  for (const named of namedFiles(now))
    reads.set(namedKey(named), await sourceRead(p, named, drawer, drawn));
  const order = pageOrderDiff(now, laid, base.pages, (named) => reads.get(namedKey(named)) ?? { nearest: [] });
  return { ...order, drawn };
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
  const pages = order.list.map((l) =>
    l.blank !== null
      ? { blank: l.blank }
      : {
          page: l.page,
          ...(l.file === null ? {} : { file: l.file }),
          ...(l.turn === 0 ? {} : { turn: l.turn }),
          ...(l.print === null ? {} : { drawn: l.print }),
        },
  );
  const out = await t.s.write("pdf.pages", { base: draft, pages }, t.call());
  return out.outcome === "applied"
    ? { applied: out, refused: null }
    : { applied: null, refused: { reason: out.reason, engine: engineLine(t, "pdf.pages", out) } };
}

/** Where each page of the written list came from while the folder lives: a page of its own keeps what it had. */
export const broughtAfter = (order: SavedOrder, entries: readonly PageEntry[]): (Brought | null)[] =>
  order.list.map((l) => {
    if (l.file === null) return entries[l.page - 1]?.from ?? null;
    const d = order.drawn.get(namedKey({ name: l.file, print: l.print }));
    return (d === undefined ? null : drawnFrom(l.file, d.drawn)[l.page - 1]) ?? { file: l.file, page: l.page };
  });

const sourceOf = (l: ListedLine): string =>
  l.file === null
    ? "its"
    : `"${l.file}"${l.print === null || l.print.kind === "picture" ? "" : ` drawn${printWords(l.print)}`}`;

/** Whether a line goes on the run of `n` lines from `first`: the next page of its file, or one more new page. */
const goesOn = (first: ListedLine, n: number, l: ListedLine): boolean =>
  first.blank !== null || l.blank !== null
    ? first.blank !== null && l.blank !== null
    : first.file === l.file && first.print === l.print && first.page + n === l.page;

/** The written list in runs: "pages 1-3 were its pages 2-4", "page 5 is page 1 of "x.pdf"", "page 6 is new and blank". */
function runsOf(list: readonly ListedLine[]): string[] {
  const runs: { at: number; first: ListedLine; n: number }[] = [];
  for (const [i, l] of list.entries()) {
    const last = runs.at(-1);
    if (last !== undefined && goesOn(last.first, last.n, l)) last.n++;
    else runs.push({ at: i + 1, first: l, n: 1 });
  }
  return runs.map((r) => {
    if (r.first.blank !== null) return `${span(r.at, r.at + r.n - 1)} ${r.n === 1 ? "is" : "are"} new and blank`;
    const own = r.first.file === null;
    const verb = own ? (r.n === 1 ? "was" : "were") : r.n === 1 ? "is" : "are";
    const what = span(r.first.page, r.first.page + r.n - 1);
    return `${span(r.at, r.at + r.n - 1)} ${verb} ${own ? `its ${what}` : `${what} of ${sourceOf(r.first)}`}`;
  });
}

/** Pages taken out named one by one, with ao's finding; past these, by number. */
const TOLD = 8;

const wasAt = (l: ListedLine): string =>
  l.file === null ? `its page ${l.page}` : `page ${l.page} of "${l.file}"`;

/** Where the words of the list's new pages go; nothing for a list with none. */
function blankLines(list: readonly ListedLine[]): string[] {
  const files = list.flatMap((l, i) => (l.blank === null ? [] : [pageFile(i + 1, list.length)]));
  if (files.length === 0) return [];
  const [whose, are] = files.length === 1 ? ["The new page's words are", "is"] : ["The new pages' words are", "are"];
  return [
    `${whose} lines of ${listed(files)}, which ${are} empty yet: write them there (\`# Contents\` a heading, \`Scope | 5\` an entry with its page number at the right, \`{centred} text\` a line in the middle) and save again.`,
  ];
}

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
    ...blankLines(order.list),
    ...(taken.length === 0 ? [] : [`Taken out: ${taken.join("; ")}.`]),
    ...(turned.length === 0 ? [] : [`Turned as a reader sees it: ${turned.join("; ")}.`]),
  ];
}

/** Why the file's pages were not changed, with what to write instead, the line of `order` it is about, and how they `stay`. */
function refusedWhy(name: string, r: NonNullable<PagesSent["refused"]>, order: PageOrder, stay: string): string {
  const why = r.reason;
  const issue = why.code === "invalid_input" ? why.issues[0] : undefined;
  if (issue !== undefined) {
    const line = order.list[Number(/^pages\[(\d+)\]/u.exec(issue.path)?.[1] ?? "-1")]?.line;
    return `${line === undefined ? "" : `page-order.md line ${line}: `}${issue.problem} (it takes ${issue.expected}); ${stay}`;
  }
  if (why.code === "signature_forbids" && why.kind === "permissions")
    return `${name} is encrypted, and the permissions its owner set forbid a change to its pages, so ${stay}. Tell the user: whoever holds the owner password can save a copy that allows it, and ao changes that copy`;
  if (why.code === "signature_forbids") {
    const by = why.signer === null ? "" : ` by ${why.signer}`;
    const stem = name.replace(/\.pdf$/iu, "");
    return `${name} is signed${by}, and a change to its pages would break the signature, so ${stay}. Make a copy to change: ao new "${stem} copy.pdf" --from "${name}", then change the copy's page-order.md`;
  }
  return `${r.engine.replace(/\.$/u, "")}; ${stay}`;
}

/** Where in the written list a page of the drawing under `key` stands: its places, one a line that lists it. */
const placesOf =
  (order: PageOrder, key: string) =>
  (page: number): number[] =>
    order.list.flatMap((l, i) =>
      l.file !== null && l.page === page && namedKey({ name: l.file, print: l.print }) === key ? [i + 1] : [],
    );

/**
 * The page list's part of the save's receipt, first in it. `entries`: the file's pages before the save; `running`: what
 * became of the lines in their margins; `more`: the save wrote other parts of the folder.
 */
export function pagesSaved(
  name: string,
  order: SavedOrder,
  sent: PagesSent | null,
  entries: readonly PageEntry[],
  running: readonly string[],
  more: boolean,
  env: NodeJS.ProcessEnv,
): string[] {
  const applied = sent?.applied ?? null;
  const facts = applied?.pages ?? null;
  const problems = order.problems.map(
    (x) =>
      `  page-order.md${x.line === null ? "" : ` line ${x.line}`}${x.name === "" ? "" : ` ${x.name}`}: ${x.why}.`,
  );
  const held = order.problems.some((x) => x.whole);
  const [not, stay] = more ? ["Not written", "its pages stay in the order they had"] : ["Not saved", "its pages are as they were"];
  return [
    countLine(name, facts?.count ?? entries.length),
    ...(facts === null
      ? []
      : [
          `Saved the pages of ${name} in the order page-order.md gives, with the file written whole.`,
          ...doneLines(order, entries),
          ...running,
          // Two drawings of one file say its hidden slides and what drew it once.
          ...new Set([...order.drawn.values()].flatMap((d) => drawnLines(d.name, d.drawn, env))),
          ...pictureLines([...order.drawn].flatMap(([key, d]) => picturesOf(d.name, d.drawn, placesOf(order, key)))),
          ...carriedLines(facts, name),
          `ao undo "${name}" puts the file back as it was before this save.`,
        ]),
    ...(sent?.refused == null ? [] : [`${not}: ${refusedWhy(name, sent.refused, order, stay)}.`]),
    ...(problems.length === 0
      ? []
      : [
          held
            ? more
              ? "Not written: page-order.md, so the pages stay in the order they had:"
              : `Not saved: nothing of page-order.md was written, and the pages of ${name} are as they were:`
            : "Not written:",
          ...problems,
        ]),
  ];
}
