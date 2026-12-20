// After a partial save the folder is laid out again from the saved file, but for the files that hold edits the save
// did not write, which stay as the save left them (layout.ts laidOutAgain).
import type { LineAt, SaveReport } from "@agentic-office/contracts/folder";

/**
 * The files a partial save left the agent's edits in, which the next save takes: a refused line's, a line's held with
 * it, and the file a held deletion took lines out of, which stays without them, as the agent left it (`wasOf`: where
 * a block was before the save), so a held move is never in two files.
 */
export const heldIn = (
  problems: readonly { readonly at: { readonly file: string } | null }[],
  report: SaveReport,
  wasOf: (anchor: string) => LineAt | null,
): Set<string> =>
  new Set([
    ...problems.flatMap((x) => (x.at === null ? [] : [x.at.file])),
    ...(report.outcome === "partial" ? report.held : []).flatMap((h) =>
      "lines" in h ? h.lines.map((at) => at.file) : h.deleted.flatMap((a) => wasOf(a)?.file ?? []),
    ),
  ]);
