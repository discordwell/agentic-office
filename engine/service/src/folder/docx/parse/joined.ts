// Two lines of a folder file that stand as one, the line break between them lost: an editor that empties a line takes
// the break after it too, and the line after it then stands on the end of the line before. Beside a ↳ line the break
// goes back where it can only have stood: one of the two is, word for word, a line ao wrote that stands on no line of
// its own now. Where both changed, the line is refused and named (file.ts).
import type { AnchorId } from "@agentic-office/types";
import { formed, readAttach } from "./attach.ts";

/** Where a second line can start inside a line: at an anchor, at a ↳ and the spaces before it, at the end's line. */
const STARTS = /(?<!\\)\{[0-9a-z]{6}\}(?= |$)| +↳ |(?:\[[^\]]*\] )?⟦end of the document⟧$/gu;
const ARROW = /^\s*↳/u;
const ANCHORED = /^\{([0-9a-z]{6})\}/u;

/** The anchors that stand first on a line, after spaces or a list's, heading's or tag's marks. */
export const leadingAnchors = (text: string): Set<AnchorId> =>
  new Set(
    [...text.matchAll(/^\s*(?:- |#{1,9} |\[[^\]\n]*\] )*\{([0-9a-z]{6})\}/gmu)].map(
      (m) => m[1] as AnchorId,
    ),
  );

const words = (line: string): string => formed(line.replace(/^\s*↳ ?/u, ""));
const isAttach = (line: string): boolean =>
  ARROW.test(line) && readAttach(words(line)).k !== "other";

/** The places inside a line where a second one can start. */
const startsIn = (line: string): number[] =>
  [...line.matchAll(STARTS)].flatMap((m) => (m.index > 0 ? [m.index] : []));

/** The lines of `was` that stand on fewer lines of `now`, and the anchors that start none. */
class Lost {
  private readonly lines = new Map<string, number>();
  private readonly anchors: Set<AnchorId>;

  constructor(was: string, now: string) {
    for (const l of was.split("\n")) this.count(l, 1);
    for (const l of now.split("\n")) this.count(l, -1);
    const own = leadingAnchors(now);
    this.anchors = new Set([...leadingAnchors(was)].filter((a) => !own.has(a)));
  }

  private count(line: string, by: number): void {
    this.lines.set(line, (this.lines.get(line) ?? 0) + by);
  }

  whole(line: string): boolean {
    return line.trim() !== "" && (this.lines.get(line) ?? 0) > 0;
  }

  /** Whether a line starts here that ao reads as one: a lost block's, or a ↳ line. */
  starts(tail: string): boolean {
    const a = ANCHORED.exec(tail)?.[1] as AnchorId | undefined;
    return a === undefined ? isAttach(tail) : this.anchors.has(a);
  }
}

/** A line as the lines it holds, itself alone where nothing says for certain that it holds two. */
function apart(line: string, lost: Lost): string[] {
  for (const k of startsIn(line)) {
    const [head, tail] = [line.slice(0, k), line.slice(k)];
    if (!(ARROW.test(head) || ARROW.test(tail))) continue;
    if (lost.whole(tail) || (lost.whole(head) && lost.starts(tail)))
      return [...apart(head, lost), ...apart(tail, lost)];
  }
  return [line];
}

/**
 * `now` with the line breaks put back that were lost beside a ↳ line, and the number of each line that so stands on
 * its own again; `was` is the file as ao wrote it.
 */
export function linesApart(
  was: string,
  now: string,
): { readonly text: string; readonly at: readonly number[] } {
  if (was === now) return { text: now, at: [] };
  const lost = new Lost(was, now);
  const written = new Set(was.split("\n"));
  const lines: string[] = [];
  const at: number[] = [];
  for (const l of now.split("\n")) {
    const [first = "", ...more] = written.has(l) ? [l] : apart(l, lost);
    lines.push(first);
    for (const m of more) at.push(lines.push(m));
  }
  return { text: lines.join("\n"), at };
}

/** A line that two ran into at a ↳ line: what to say of it, and the words after ↳ of each ↳ line it holds. */
export interface RanOn {
  readonly said: string;
  readonly held: readonly string[];
}

/** Finds the lines of a file that two ran into at a ↳ line. `was`: the file as ao wrote it; `now`: as it is read. */
export class RunOns {
  private readonly lost: Lost;
  private readonly written: ReadonlySet<string>;

  constructor(was: string, now: string) {
    this.lost = new Lost(was, now);
    this.written = new Set(was.split("\n"));
  }

  find(line: string): RanOn | null {
    // The document's own words may hold a ↳.
    if (this.written.has(line)) return null;
    const starts = startsIn(line).filter((k) => {
      const tail = line.slice(k);
      return ARROW.test(tail) ? isAttach(tail) : ARROW.test(line) && this.lost.starts(tail);
    });
    const [first] = starts;
    if (first === undefined) return null;
    const pieces = [0, ...starts].map((k, i) => line.slice(k, starts[i]).trimEnd());
    const anchor = ANCHORED.exec(line.slice(first))?.[1];
    return {
      said:
        anchor === undefined
          ? "a ↳ line runs on from this line's words, so two lines ran into one: put it, from its ↳ on, on a line of its own."
          : `{${anchor}} stands inside this ↳ line, so two lines ran into one: put {${anchor}} and the words after it on a line of their own.`,
      held: pieces.filter((p) => ARROW.test(p)).map(words),
    };
  }
}
