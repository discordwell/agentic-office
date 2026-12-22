// What a slide's file still holds on a line that is not read as its own: a piece or a paragraph whose line is joined to
// the end of the one above, put behind a mark or two spaces in under no piece. It is not deleted, as its line is there.
import type { SlideDoc } from "@agentic-office/service/ao/deck";

/** An anchor with what stands right after it, a piece's name or a paragraph's bullet or first word. */
const HEAD = /\{([a-z0-9]+)\} ?([^\s|]*)/gu;

/** Each anchor that heads a line or a cell of the files the folder showed, with what stands after it. */
export const headsOf = (texts: readonly string[]): Map<string, string> =>
  new Map(
    texts.flatMap((t) =>
      [...t.matchAll(/(?:^\s*|\| ?)\{([a-z0-9]+)\} ?([^\s|]*)/gmu)].map((m) => [m[1] ?? "", m[2] ?? ""] as const),
    ),
  );

/** The numbers of the lines `doc` reads as nothing, with those further in under each. */
function unread(lines: readonly string[], doc: SlideDoc): Set<number> {
  const of = (n: number): number => (lines[n - 1] ?? "").search(/\S|$/u);
  return new Set(
    doc.strays.flatMap((s) => {
      if (s.piece !== undefined) return [];
      let end = s.line + 1;
      while (end <= lines.length && of(end) > of(s.line)) end++;
      return Array.from({ length: end - s.line }, (_, i) => s.line + i);
    }),
  );
}

/**
 * The anchors of `heads` that stand on a line of `text` with what stood after them, but where none is read: past the
 * line's start, or on a line `doc` reads as nothing. A ⚑ line only names them.
 */
export function stillTyped(heads: ReadonlyMap<string, string>, text: string, doc: SlideDoc): string[] {
  const lines = text.split("\n");
  const none = unread(lines, doc);
  return lines.flatMap((l, i) =>
    l.trimStart().startsWith("⚑")
      ? []
      : [...l.matchAll(HEAD)].flatMap((m) => {
          const [at, a, next] = [l.slice(0, m.index), m[1] ?? "", m[2] ?? ""];
          const read = /^\s*(?:notes |#\s*)?$|\| ?$/u.test(at) && !none.has(i + 1);
          return !read && heads.get(a) === next ? [a] : [];
        }),
  );
}
