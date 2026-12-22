// Why a styles.md line is not written when no line of the file or of the save takes its style, and which to write.
import type { FolderBase } from "@agentic-office/contracts/folder";

const MARGIN: Readonly<Record<string, string>> = { Header: "header", Footer: "footer" };

/** What to write in place of a line for `style`, which no line of the file or of the save has. */
function instead(base: FolderBase, style: string): string {
  const which = MARGIN[style];
  if (which === undefined) return `write one that takes it, as [${style}] before a line's words`;
  const scope = which === "header" ? "hdr" : "ftr";
  return [...base.blocks.values()].some(({ block }) => block.scope.startsWith(scope))
    ? `the file's ${which} is in another style, so write its look on its own line in header-footer.md, as [section 1 · ${which} · 9 pt]`
    : `write one that takes it, as [section 1 · ${which}] and its words in header-footer.md`;
}

/** The reason, and what to do, for the line of the style named. */
export const waitsIn = (base: FolderBase, style: string): string =>
  `No paragraph the file had keeps the style ${style} through this save, and no line of this save takes it, so its look would show on nothing: ${instead(base, style)}, or delete this line.`;
