// A save whose book.md makes a sheet a copy of another (`May · copy of April`) makes the copies on their own first, and
// reads the rest against the workbook as they leave it: the folder is laid out from the file with the copy in it and
// the agent's files kept, so its lines for the copy change what the copy holds (copied-files.ts).
import {
  bookCopied,
  copiesAsked,
  emptyLayout,
  isCopy,
  type CopyEdit,
  type Problem,
  type SheetEdit,
} from "@agentic-office/service/ao/xlsx";
import type { XlsxBase } from "./folder.ts";
import { sectionOver, sheetOver } from "./copied-files.ts";
import type { Cut } from "./cut-lines.ts";
import { sheetPath, type WorkbookLayout } from "./layout.ts";
import type { Sent } from "./send.ts";
import type { Now } from "./sheet-files.ts";

/** What the steps a save made before this one sent, renames or copies, and the folder's base before them. */
export interface Before {
  readonly sent: Sent;
  readonly problems: readonly Problem[];
  readonly notes: readonly string[];
  readonly base: XlsxBase;
}
export const NOTHING: Sent = { applied: [], refused: [], said: [], same: [] };

const lineOf = (e: SheetEdit): number => e.from.lines[0] ?? 0;

/** The copies a save makes before it reads the rest, but those a step before could not make. */
export function copiesFirst(
  layout: WorkbookLayout,
  changed: readonly string[],
  now: Now,
  before: Before | null,
): CopyEdit[] {
  const text = changed.includes("book.md") ? now("book.md") : null;
  if (text === null) return [];
  const tried = triedLines(before);
  return copiesAsked(layout.book, text).filter((e) => !tried.has(lineOf(e)));
}

/** The lines of book.md whose copies were sent and not made. */
function triedLines(before: Before | null): Set<number> {
  const sent = (before?.sent.refused ?? []).map((r) => r.edit).filter(isCopy).map(lineOf);
  const late = (before?.problems ?? []).flatMap((p) => (p.file === "book.md" ? [p.line ?? 0] : []));
  return new Set([...sent, ...late]);
}

/** The copies the save's time ran out before, each a line of book.md that stays. */
export const copiesCut = ({ edits, seconds }: Cut): Problem[] =>
  edits.map((e) => ({
    file: "book.md",
    line: lineOf(e),
    text: e.from.after,
    why: `not written, since ao answers within ${seconds} s and its time ran out first: the line stays in the folder, and a save again writes it`,
  }));

/** The copies' calls in the order of their lines: they go last line first (copiesAsked). */
export const inOrder = (sent: Sent): Sent => ({
  ...sent,
  applied: sent.applied.map(({ edits, result }) => ({
    edits: edits.toReversed(),
    result: { ...result, structure: result.structure.toReversed() },
  })),
});

/** The steps before and this one's calls, as one. */
export const together = (before: Pick<Before, "sent"> | null, sent: Sent): Sent => ({
  applied: [...(before?.sent.applied ?? []), ...sent.applied],
  refused: [...(before?.sent.refused ?? []), ...sent.refused],
  said: [...(before?.sent.said ?? []), ...sent.said],
  same: [...(before?.sent.same ?? []), ...sent.same],
});

/** A save's problems, but those of a copy's line that a step before gave its reason for. */
export const notTried = (problems: readonly Problem[], before: Before | null): Problem[] => {
  const tried = triedLines(before);
  return [
    ...(before?.problems ?? []),
    ...problems.filter((p) => p.file !== "book.md" || !tried.has(p.line ?? 0)),
  ];
};

/** The agent's files, as the folder laid out again with the copies in it keeps them. */
export function filesCopied(
  layouts: { readonly was: WorkbookLayout; readonly now: WorkbookLayout },
  sent: Sent,
  changed: readonly string[],
  now: Now,
): Map<string, string> {
  const { was, now: laid } = layouts;
  const made = sent.applied
    .flatMap((a) => a.edits)
    .filter(isCopy)
    .map((e) => ({ sheet: e.item.add ?? "", from: e.like.of }));
  const names = new Set(made.map((m) => m.sheet));
  const text = (l: WorkbookLayout, path: string): string => l.files.get(path)?.text ?? "";
  const kept = new Map<string, string>();
  for (const path of changed) {
    const mine = now(path);
    if (mine === null) continue;
    const copy = made.find((m) => sheetPath(m.sheet) === path);
    if (path === "book.md") kept.set(path, bookCopied(mine, was.book, laid.book, names));
    else if (path === "format.md" || path === "charts.md")
      kept.set(
        path,
        made.reduce((t, m) => sectionOver(t, text(laid, path), text(was, path), m), mine),
      );
    else if (copy !== undefined)
      kept.set(path, sheetOver(text(laid, path), mine, was.sheets.get(sheetPath(copy.from)) ?? emptyLayout(copy.from)));
    else kept.set(path, mine);
  }
  return kept;
}
