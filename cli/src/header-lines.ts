// A new line of header-footer.md typed with no [section N · header]. One that names its kind alone, as [header],
// [footer · centered], `footer: Page 2` or a title `## footer` over its lines, is that kind's of the section whose lines
// it stands among, or of the first section, whose header and footer the later ones show, where the file has none. One
// that names none is a line of the header or footer it stands among, as a new line of the body is read where it stands.
type Files = ReadonlyMap<string, string>;

const FILE = "header-footer.md";
const PLACED = /^(?:\{[0-9a-z]{6}\} )?\[(sections? \d+(?:, \d+)* · [^·\]]+?)(?: ·[^\]]*)?\] ?/u;
/** A [ ] alone on its line, whose lines are those under it (the folder's parse/tag-alone.ts). */
const ALONE = /^\[sections? [^\]]*\]\s*$/u;
/** A line that holds no paragraph of its own: a title, a ↳ line, a table's or a row's, or a {anchor}+ one. */
const NO_LINE = /^\s*(?:$|#|↳|\||\{)|⟦(?:table|end of|section break)/u;
/** A line's [ ] and what follows it, but a link's or a look's [words]. */
const TAG = /^\[([^\]]*)\](?= |$) ?/u;
const KIND = /^(?:(first|even)[- ]page )?(header|footer)$/iu;
/** A kind before a line's words with a colon, or as a title over its lines. */
const SAID = /^(?:#{1,3} +)?((?:(?:first|even)[- ]page )?(?:header|footer))(?::(?: |$)|(?<=^#.*)$)/iu;

interface Typed {
  /** "footer", "first-page header"; null where the line names none. */
  readonly kind: string | null;
  readonly look: readonly string[];
  readonly words: string;
}

function typedIn(line: string): Typed {
  const kindOf = (w: string): string | null => {
    const m = KIND.exec(w.trim());
    return m === null ? null : `${m[1] === undefined ? "" : `${m[1]}-page `}${m[2] ?? ""}`.toLowerCase();
  };
  const said = SAID.exec(line);
  const rest = line.slice(said?.[0].length ?? 0);
  const tag = TAG.exec(rest);
  const words = (tag?.[1] ?? "").split(" · ").filter((w) => w !== "");
  const kind = kindOf(said?.[1] ?? words.find((w) => kindOf(w) !== null) ?? "");
  return { kind, look: words.filter((w) => kindOf(w) !== kind || kind === null), words: rest.slice(tag?.[0].length ?? 0) };
}

const placeOf = (l: string | undefined): string | undefined => PLACED.exec(l ?? "")?.[1];

/** The place of a line of `kind` that stands among those of `near`. */
function placeFor(kind: string | null, near: string | undefined): string | undefined {
  const [where = "section 1", kinds = ""] = near?.split(" · ") ?? [];
  if (kind === null || kinds.toLowerCase().split(", ").includes(kind)) return near;
  return `section ${/\d+/u.exec(where)?.[0] ?? "1"} · ${kind}`;
}

/** `now`'s header-footer.md with the place of its new lines written; an empty map where each has one. */
export function headerLinesPlaced(base: Files, now: Files): Files {
  const [was, text] = [base.get(FILE), now.get(FILE)];
  if (text === undefined || was === undefined || was === text) return new Map();
  const had = new Set(was.split("\n"));
  const lines = text.split("\n");
  const out = [...lines];
  lines.forEach((l, i) => {
    if (had.has(l) || placeOf(l) !== undefined || (NO_LINE.test(l) && !SAID.test(l))) return;
    const typed = typedIn(l);
    const above = out.slice(0, i).findLast((x) => placeOf(x) !== undefined);
    if (typed.kind === null && above !== undefined && ALONE.test(above)) return;
    const place = placeFor(typed.kind, placeOf(above ?? out.slice(i + 1).find((x) => placeOf(x) !== undefined)));
    if (place !== undefined) out[i] = `[${[place, ...typed.look].join(" · ")}] ${typed.words}`.trimEnd();
  });
  return out.some((l, i) => l !== lines[i]) ? new Map([[FILE, out.join("\n")]]) : new Map();
}
