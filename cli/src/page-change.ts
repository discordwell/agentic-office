// A save that changes a page's size or margins: the file before and after it laid out by ao look's converter, and
// each table that now runs from one page onto the next where it sat on one page before named in the receipt, with
// the word that keeps it whole. Said as LibreOffice lays the pages out, which can break a page a line from where Word
// does; with no converter, or a layout refused or past the call's limit, nothing is said.
import { readFileSync } from "node:fs";
import type { LineAt } from "@agentic-office/contracts/folder";
import { pdfiumEngine } from "@agentic-office/runtime/pdf";
import {
  DEFAULT_LIMITS,
  keptWhole,
  openPackage,
  readDocument,
  sectionProps,
  setupOf,
} from "@agentic-office/service/core";
import { officeConverter, openDrawing } from "@agentic-office/service/render";
import { aoHost } from "@agentic-office/host/host";
import type { Paths } from "@agentic-office/host/state";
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
import { wordLook } from "@agentic-office/service/print";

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
  const transport = aoHost().converter(env, limit);
  if (transport === null) return [];
  const engine = pdfiumEngine();
  const layout = async (bytes: Uint8Array, lines: readonly BodyLine[]) => {
    const clean = wordLook(bytes, "clean");
    const drawn = await openDrawing(
      { name: p.name, bytes: typeof clean === "string" ? bytes : clean },
      { converter: officeConverter(transport), engine },
      limit.left(),
    );
    if (!drawn.ok) return null;
    const pages = drawn.value.pages.map((g) => ({
      page: g.page,
      lines: g.lines.map((l) => l.text),
    }));
    drawn.value.close();
    const numbers = pages.map((g) => g.page);
    return tablePages(pageSpans(bodyLinesOf(pages), lines), numbers, lines);
  };
  try {
    const texts = [...base].filter(([path]) => isBody(path)).sort(([a], [b]) => inFolderOrder(a, b));
    const had = await layout(was, bodyLinesIn(texts.map(([, t]) => t)));
    const lines = folderLines(p.folder);
    const has = had === null ? null : await layout(now, lines);
    // A table the save's rule lets break (keptWhole) breaks as it may.
    const said = (had === null || has === null ? [] : moved(had, has)).filter((m) =>
      keptWhole(rowsIn(lines, m.table).length),
    );
    if (said.length === 0) return [];
    return [
      "Since the page's size or margins changed, as LibreOffice lays the pages out:",
      ...said.map((m) => {
        const at = lineOf(m.table);
        const where = at === null ? `{${m.table}}` : `${at.file} line ${at.line}`;
        return `- ${where}: the table now runs from page ${m.from} onto page ${m.to}, where it sat on page ${m.was} before: [kept on one page] on its ⟦table⟧ line keeps it whole where it fits.`;
      }),
    ];
  } finally {
    await engine.close();
  }
}
