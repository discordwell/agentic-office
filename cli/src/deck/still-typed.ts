// What a slide's file still holds on a line that is not read as its own: a piece or a paragraph whose line is joined to
// the end of the one above, put behind a mark or two spaces in under no piece, as the lines left of a piece whose own is
// gone are. It is not deleted, as its line is there, nor is the piece that holds it.
import type { SlideDoc } from "@agentic-office/service/ao/deck";
import type { SlideCtx } from "./diff-slide.ts";
import { anchorsUnder, unitsOf } from "./waits.ts";

/** An anchor with what stands right after it, a piece's name or a paragraph's bullet or first word. */
const HEAD = /\{([a-z0-9]+)\} ?([^\s|]*)/gu;

/** Each anchor that heads a line or a cell of the files the folder showed, with what stands after it. */
export const headsOf = (texts: readonly string[]): Map<string, string> =>
  new Map(
    texts.flatMap((t) =>
      [...t.matchAll(/(?:^\s*|\| ?)\{([a-z0-9]+)\} ?([^\s|]*)/gmu)].map((m) => [m[1] ?? "", m[2] ?? ""] as const),
    ),
  );

/**
 * The anchors of `heads` that stand on a line of `text` with what stood after them, but that `doc`, as it is read, has
 * for nothing. A ⚑ line only names them, and a piece's own line at the left edge that `doc` lacks was taken out as empty.
 */
export function stillTyped(heads: ReadonlyMap<string, string>, text: string, doc: SlideDoc): string[] {
  const read = new Set([...unitsOf(doc), ...anchorsUnder(doc.strays.flatMap((s) => (s.piece === undefined ? [] : [s.piece])))]);
  return text
    .split("\n")
    .filter((l) => !l.trimStart().startsWith("⚑"))
    .flatMap((l) => [...l.matchAll(HEAD)].filter((m) => m.index > 0))
    .flatMap(([, a = "", next = ""]) => (heads.get(a) === next && !read.has(a) ? [a] : []));
}

/** Why line `n`, two spaces in under no piece, is not read, with what to write: `why` alone where it is no line of the deck's. */
export function unreadWhy(c: SlideCtx, n: number, why: string): string {
  const a = /^\s*(?:\| ?)?\{([a-z0-9]+)\}/u.exec(c.lines[n - 1] ?? "")?.[1] ?? "";
  const of = c.paras.get(a)?.box ?? c.cells.get(a)?.table ?? c.members.get(a)?.[0];
  if (of !== undefined && c.names.has(of) && !c.piecesNow.has(of))
    return `${why}: {${of}}, whose own line is gone, holds it and stays: to delete that piece, delete this line too`;
  return of === undefined && c.names.has(a) ? `${why}: start it at the left edge, with the lines under it two spaces in` : why;
}
