// Why a styles.md line is not written when no paragraph can carry its look: the save's own list item or cell takes the
// style, and the next save writes the line, or no line takes the style at all, and the refusal says which to write.
import type { FolderBase } from "@agentic-office/contracts/folder";

/** The reason and what to do for the line of the style named. */
export type Waits = (style: string) => string;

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

/** `taken`: the styles the save's lines take. */
export const waitsIn =
  (base: FolderBase, taken: ReadonlySet<string>): Waits =>
  (style) =>
    `No paragraph the file had keeps the style ${style} through this save, and ${
      taken.has(style)
        ? "a list item or a table's cell this save gives it takes its look only once saved: the next save writes this line."
        : `no line of this save takes it, so its look would show on nothing: ${instead(base, style)}, or delete this line.`
    }`;
