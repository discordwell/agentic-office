// A new line of header-footer.md typed with no [section N · header], or with [header] alone: it stands among the lines of
// one header or footer, so a save reads it as a line of that one, as it reads a new line of the body where it stands.
type Files = ReadonlyMap<string, string>;

const FILE = "header-footer.md";
const PLACED = /^(?:\{[0-9a-z]{6}\} )?\[(sections? \d+(?:, \d+)* · [^·\]]+?)(?: ·[^\]]*)?\] ?/u;
/** A [ ] alone on its line, whose lines are those under it (the folder's parse/tag-alone.ts). */
const ALONE = /^\[sections? [^\]]*\]\s*$/u;
/** A line that holds no paragraph of its own: a title, a ↳ line, a table's or a row's, or a {anchor}+ one. */
const NO_LINE = /^\s*(?:$|#|↳|\||\{)|⟦(?:table|end of|section break)/u;
/** A line's [ ] and what follows it, but a link's or a look's [words]. */
const TAG = /^\[([^\]]*)\](?= |$) ?/u;

/** `now`'s header-footer.md with the place of its new lines written; an empty map where each has one. */
export function headerLinesPlaced(base: Files, now: Files): Files {
  const [was, text] = [base.get(FILE), now.get(FILE)];
  if (text === undefined || was === undefined || was === text) return new Map();
  const had = new Set(was.split("\n"));
  const lines = text.split("\n");
  const placeOf = (l: string | undefined): string | undefined => PLACED.exec(l ?? "")?.[1];
  const out = lines.map((l, i) => {
    if (had.has(l) || NO_LINE.test(l) || placeOf(l) !== undefined) return l;
    const above = lines.slice(0, i).findLast((x) => placeOf(x) !== undefined);
    if (above !== undefined && ALONE.test(above)) return l;
    const place = placeOf(above ?? lines.slice(i + 1).find((x) => placeOf(x) !== undefined));
    if (place === undefined) return l;
    const kind = place.split(" · ")[1]?.toLowerCase();
    const tag = TAG.exec(l);
    const words = (tag?.[1] ?? "").split(" · ").filter((w) => w !== "" && w.toLowerCase() !== kind);
    return `[${[place, ...words].join(" · ")}] ${l.slice(tag?.[0].length ?? 0)}`;
  });
  return out.some((l, i) => l !== lines[i]) ? new Map([[FILE, out.join("\n")]]) : new Map();
}
