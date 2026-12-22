// A save that changes a page's size or margins: the file before and after it laid out (laid-pages.ts), and
// each table that now runs from one page onto the next where it sat on one page before named in the receipt, with
// the word that keeps it whole. With no converter, or a layout refused or past the call's limit, nothing is said.
import { readFileSync } from "node:fs";
import type { LineAt } from "@agentic-office/contracts/folder";
import {
  DEFAULT_LIMITS,
  keptWhole,
  openPackage,
  readDocument,
  sectionProps,
  setupOf,
} from "@agentic-office/service/core";
import type { Paths } from "@agentic-office/host/state";
import { laidBy, laidPages } from "./laid-pages.ts";
import type { Limit } from "./limit.ts";
import {
  bodyLinesIn,
  bodyLinesOf,
  folderLines,
  pageSpans,
  rowsIn,
  tablePages,
  type BodyLine,
} from "./page-lines.ts";
import { inFolderOrder } from "@agentic-office/service/folder";

/** Each section's page and margins in twips, as one text; null for bytes that do not open. */
function setups(bytes: Uint8Array): string | null {
  const opened = openPackage(bytes, DEFAULT_LIMITS);
  if (!opened.ok) return null;
  const n = readDocument(opened.doc).stories.find((s) => s.scope === "body")?.named;
  if (n === undefined) return null;
  return JSON.stringify(
    sectionProps(n).map((s) => {
      const x = setupOf(n, s);
      return [x.width, x.height, x.margins];
    }),
  );
}

const isBody = (path: string): boolean => path === "body.md" || path.startsWith("body/");

/** Each table the page change took from one page onto two: its anchor, its pages now and its page before. */
function moved(
  had: ReadonlyMap<string, ReadonlySet<number>>,
  has: ReadonlyMap<string, ReadonlySet<number>>,
): { readonly table: string; readonly from: number; readonly to: number; readonly was: number }[] {
  return [...has].flatMap(([table, pages]) => {
    const one = [...(had.get(table) ?? [])];
    if (pages.size < 2 || one.length !== 1) return [];
    return [{ table, from: Math.min(...pages), to: Math.max(...pages), was: one[0] ?? 0 }];
  });
}

/**
 * The receipt's lines for a save from `was` to the file on disk now, each table at its ⟦table⟧ line. `base`: the
 * folder's files before the save, by path.
 */
export async function pageChangeSplits(
  p: Paths,
  was: Uint8Array,
  base: ReadonlyMap<string, string>,
  lineOf: (anchor: string) => LineAt | null,
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<string[]> {
  const now = new Uint8Array(readFileSync(p.file));
  const before = setups(was);
  if (before === null || before === setups(now)) return [];
  const layout = async (bytes: Uint8Array, lines: readonly BodyLine[]) => {
    const laid = await laidPages(p, bytes, env, limit);
    if (laid === null) return null;
    const pages = laid.pages.map((g) => ({ page: g.page, lines: g.lines }));
    const numbers = pages.map((g) => g.page);
    return { by: laid.by, on: tablePages(pageSpans(bodyLinesOf(pages), lines), numbers, lines) };
  };
  const texts = [...base].filter(([path]) => isBody(path)).sort(([a], [b]) => inFolderOrder(a, b));
  const had = await layout(was, bodyLinesIn(texts.map(([, t]) => t)));
  const lines = folderLines(p.folder);
  const has = had === null ? null : await layout(now, lines);
  if (had === null || has?.by !== had.by) return [];
  // A table the save's rule lets break (keptWhole) breaks as it may.
  const said = moved(had.on, has.on).filter((m) => keptWhole(rowsIn(lines, m.table).length));
  if (said.length === 0) return [];
  return [
    `Since the page's size or margins changed, ${laidBy(has.by)}:`,
    ...said.map((m) => {
      const at = lineOf(m.table);
      const where = at === null ? `{${m.table}}` : `${at.file} line ${at.line}`;
      return `- ${where}: the table now runs from page ${m.from} onto page ${m.to}, where it sat on page ${m.was} before: [kept on one page] on its ⟦table⟧ line keeps it whole where it fits.`;
    }),
  ];
}
