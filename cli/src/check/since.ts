// Which faults of a file's drawn pages are new, by the words each is of and the page it stands on: one that the file had
// at words that are only written anew now, as in another language, is the old one still.
import type { Laid } from "../page-note.ts";

export interface Placed {
  /** Nothing where all of them are of one kind. */
  readonly kind?: string;
  /** "" for one of a whole page. */
  readonly words: string;
  readonly page: number;
}

/** `stands`: whether the words of an old fault are in the file still. Each old one whose words are gone answers for one of its kind on its page or the one beside it. */
export function newSince<T>(now: readonly T[], was: readonly T[], placed: { readonly now: (x: T) => Placed; readonly was: (x: T) => Placed }, stands: (words: string) => boolean): T[] {
  const old = was.map(placed.was);
  const again = new Set(now.map((x) => placed.now(x).words));
  const gone = old.filter((o) => o.words !== "" && !again.has(o.words) && !stands(o.words));
  return now.filter((x) => {
    const n = placed.now(x);
    if (old.some((o) => o.kind === n.kind && o.words === n.words)) return false;
    const at = gone.findIndex((o) => o.kind === n.kind && Math.abs(o.page - n.page) <= 1);
    if (at >= 0) gone.splice(at, 1);
    return at < 0;
  });
}

/** The words of the drawn pages, a line's end as a space. */
export const drawnText = ({ pages }: Laid): string => pages.flatMap((p) => p.lines).join(" ").replace(/\s+/gu, " ");
