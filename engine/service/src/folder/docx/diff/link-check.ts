// The links an agent's lines write, read before a save compares the lines. An address a program can open, or a
// bookmark the file has, stays; any other is taken back to the link its words had, or to none, and said with what to
// write, and the line's other edits go on. A line with no other edit is refused, so its files keep it as it was typed.
import type { InlineToken } from "@agentic-office/contracts";
import type { FolderLine } from "@agentic-office/contracts/folder";
import type { Anchored, BaseView } from "./base.ts";
import type { Collect } from "./collect.ts";
import { lineText } from "./line.ts";
import { problem } from "./problems.ts";
import { textOf, unitsOf } from "./units.ts";

type Link = Extract<InlineToken, { t: "link" }>;

/** A whole address, its scheme with it: https://…, mailto:… and the others a program opens. */
const ADDRESS =
  /^(?:[a-z][a-z0-9+.-]+:\/\/[^\s/]\S*|file:\/\/\S+|mailto:\S+@\S+|(?:tel|sms):\S+)$/iu;

const linksOf = (tokens: readonly InlineToken[]): Link[] =>
  tokens.flatMap((t) => (t.t === "link" ? [t] : []));
const partsOf = (l: FolderLine): readonly (readonly InlineToken[])[] =>
  l.kind === "block" ? [l.text] : l.kind === "row" ? l.cells.flat() : [];
const wordsOf = (tokens: readonly InlineToken[]): string => textOf(unitsOf(tokens));

/** Every address a link of the document leads to, which a line may write as the folder shows it. */
const shownTargets = (view: BaseView): ReadonlySet<string> =>
  new Set(
    [...view.entries.values()]
      .flatMap((e) => partsOf(e.line).flatMap(linksOf))
      .map((t) => t.target),
  );

/** Why a link to `target` cannot be written, and what to write. */
function saidOf(words: string, target: string, names: readonly string[]): string {
  const head = `The link on "${words.trim()}" was not written:`;
  if (!target.startsWith("#"))
    return `${head} "${target}" is no whole address. Write one such as https://… or mailto:…, or #name for a bookmark.`;
  const has =
    names.length === 0
      ? "it has none"
      : `it has ${names
          .slice(0, 5)
          .map((n) => `#${n}`)
          .join(", ")}${names.length > 5 ? " and others" : ""}`;
  return `${head} the file has no bookmark "${target.slice(1)}"; ${has}.`;
}

/** A line's words with each link a save cannot write as `was` has it; what is said of each goes in `said`. */
function settled(
  tokens: readonly InlineToken[],
  was: readonly InlineToken[],
  no: (l: Link) => string | null,
  said: Set<string>,
): readonly InlineToken[] {
  const now = linksOf(tokens);
  const had = linksOf(was);
  const underlined = (words: string): boolean =>
    was.some((t) => t.t === "text" && t.marks.includes("u") && t.text.includes(words));
  return tokens.flatMap((t): InlineToken[] => {
    const why = t.t === "link" ? no(t) : null;
    if (t.t !== "link" || why === null) return [t];
    said.add(why);
    const words = wordsOf(t.children);
    const old =
      had.length === now.length
        ? had[now.indexOf(t)]
        : had.find((h) => wordsOf(h.children) === words);
    if (old !== undefined) return [{ ...t, target: old.target }];
    // The underline of a link is its look, which goes with it.
    return underlined(words)
      ? [...t.children]
      : t.children.map((c) =>
          c.t === "text" ? { ...c, marks: c.marks.filter((m) => m !== "u") } : c,
        );
  });
}

/** What a line says, wherever it stands: its words by their marks and links, however they are cut. */
const readOf = (l: FolderLine): string =>
  JSON.stringify({
    ...l,
    at: null,
    ...(l.kind === "block" ? { text: unitsOf(l.text) } : {}),
    ...(l.kind === "row" ? { cells: l.cells.map((c) => c.map((p) => unitsOf(p))) } : {}),
  });

/** The agent's lines with the links a save writes; the others are said in `out`, as notes or as refused lines. */
export function checkedLinks(
  view: BaseView,
  now: ReadonlyMap<string, readonly FolderLine[]>,
  out: Collect,
): ReadonlyMap<string, readonly FolderLine[]> {
  const names = view.base.bookmarks ?? [];
  let shown: ReadonlySet<string> | null = null;
  const no = (l: Link): string | null => {
    if (ADDRESS.test(l.target) || (l.target.startsWith("#") && names.includes(l.target.slice(1))))
      return null;
    shown ??= shownTargets(view);
    return shown.has(l.target) ? null : saidOf(wordsOf(l.children), l.target, names);
  };
  const lineOf = (l: Anchored): FolderLine => {
    if (partsOf(l).every((p) => linksOf(p).every((t) => no(t) === null))) return l;
    const base = l.anchor === "new" ? undefined : view.entries.get(l.anchor)?.line;
    const said = new Set<string>();
    const line: Anchored =
      l.kind === "block"
        ? { ...l, text: settled(l.text, base?.kind === "block" ? base.text : [], no, said) }
        : l.kind === "row"
          ? {
              ...l,
              cells: l.cells.map((c, k) =>
                c.map((p, j) =>
                  settled(p, base?.kind === "row" ? (base.cells[k]?.[j] ?? []) : [], no, said),
                ),
              ),
            }
          : l;
    const alone = base !== undefined && readOf(line) === readOf(base);
    for (const s of said)
      if (alone)
        out.problems.push(
          problem(
            { code: "not_expressible", capability: null, said: s },
            l.at,
            lineText(l),
            lineText(base),
          ),
        );
      else out.notes.push({ note: "link_left", at: l.at, said: s });
    return line;
  };
  const files = new Set([...view.files.values()].flat().map((f) => f.path));
  return new Map(
    [...now].map(([path, lines]) => [
      path,
      files.has(path) || !view.readOnly.has(path)
        ? lines.map((l) => (l.kind === "attach" ? l : lineOf(l)))
        : lines,
    ]),
  );
}
