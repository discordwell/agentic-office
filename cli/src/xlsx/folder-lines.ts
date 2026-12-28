// What a save's receipt says of the folder's files: which it keeps as the agent wrote them, which it laid out anew but
// for the lines not written, and which it laid out anew whole.
import type { Problem } from "@agentic-office/service/ao/xlsx";
import { laidText, type XlsxBase } from "./folder.ts";
import type { WorkbookLayout } from "@agentic-office/service/folder/xlsx";

/** Whether each line of a kept file is a line of the agent's text. */
function ownLines(kept: string, wrote: string | null | undefined): boolean {
  const mine = new Set((wrote ?? "").split("\n"));
  return kept.replace(/\n$/u, "").split("\n").every((l) => mine.has(l));
}

/**
 * What the save did with the folder: the files kept as written to fix, those laid out anew but for the lines not
 * written, kept as written to fix, and those laid out anew; or why it laid none out.
 */
export function folderLines(
  base: XlsxBase,
  after: WorkbookLayout,
  files: {
    readonly kept: ReadonlyMap<string, string>;
    /** The agent's files as the save read them. */
    readonly wrote: ReadonlyMap<string, string | null>;
    readonly problems: readonly Problem[];
    /** The lines not written of each sheet's file that the folder holds no more. */
    readonly lost: ReadonlyMap<string, ReadonlySet<number>>;
  },
  moved: readonly string[],
): string[] {
  const { kept, wrote, problems, lost } = files;
  if (moved.length > 0)
    return [
      `The folder was not laid out again, since ${moved.join(", ")} changed while the save ran: ao open lays it out from the saved file and names the edits it drops.`,
    ];
  const again = [...after.files.keys()].filter(
    (path) => after.files.get(path)?.text !== laidText(base, path) && !kept.has(path),
  );
  // A file without a line the receipt says to write again is not as the agent wrote it, though each line it has is.
  const gone = (x: Problem): boolean => lost.get(x.file)?.has(x.line ?? 0) ?? true;
  const without = new Set([
    ...problems.flatMap((x) => (x.whole === true && gone(x) ? [x.file] : [])),
    ...[...lost].flatMap(([path, lines]) => (lines.size > 0 ? [path] : [])),
  ]);
  const asWritten = ([path, text]: readonly [string, string]): boolean =>
    !without.has(path) && ownLines(text, wrote.get(path));
  const whole = [...kept].filter(asWritten).map(([path]) => path);
  const mixed = [...kept.keys()].filter((path) => !whole.includes(path));
  const mixedLine = (paths: readonly string[], but: string): string[] =>
    paths.length === 0
      ? []
      : [
          `The lines not written${but} are kept as you wrote them, to fix, and the rest laid out anew from the saved file, so read before you edit them again: ${paths.join(", ")}.`,
        ];
  return [
    ...(whole.length === 0 ? [] : [`Kept as you wrote them, to fix: ${whole.join(", ")}.`]),
    ...mixedLine(mixed.filter((path) => !without.has(path)), ""),
    ...mixedLine(mixed.filter((path) => without.has(path)), ", but for each to write again,"),
    ...(again.length === 0
      ? []
      : [
          `Laid out anew from the saved file, so read before you edit them again: ${again.join(", ")}.`,
        ]),
  ];
}
