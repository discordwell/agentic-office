// The links an agent's lines write, read before a save compares the lines. An address a program can open, or a
// bookmark the file has, stays, and the name of a heading by its words leads to a bookmark the save puts there
// (heading-links.ts); any other is taken back to the link its words had, or to none, and said with what to
// write, and the line's other edits go on. A line with no other edit is refused, so its files keep it as it was typed.
import type { InlineToken } from "@agentic-office/contracts";
import type { FolderLine, LineAt } from "@agentic-office/contracts/folder";
import { isAddress, linkedForm, linkedWords, targetsIn, tokensMatchText } from "@agentic-office/contracts/marks";
import { asItWas, type Anchored, type BaseView } from "./base.ts";
import { quotesIn, withQuotes } from "./box-lines.ts";
import type { Collect } from "./collect.ts";
import type { HeadingLinks } from "./heading-links.ts";
import { lineText, mapped, untyped } from "./line.ts";
import { picturesRead } from "./new-picture.ts";
import { problem } from "./problems.ts";
import { unitsOf } from "./units.ts";

type Link = Extract<InlineToken, { t: "link" }>;
/** Where a link on these words leads that was typed to lead to `target`, or why it cannot be written. */
type Led = (words: string, target: string) => { readonly to: string } | { readonly why: string };

const linksOf = (tokens: readonly InlineToken[]): Link[] =>
  tokens.flatMap((t) => (t.t === "link" ? [t] : []));
const partsOf = (l: FolderLine): readonly (readonly InlineToken[])[] =>
  l.kind === "block" ? [l.text] : l.kind === "row" ? l.cells.flat() : [];
const wordsOf = (tokens: readonly InlineToken[]): string => tokensMatchText(tokens);

/** The text boxes a line shows, ⟦text box: "…"⟧. */
const boxesOf = (l: FolderLine): string[] =>
  (l.kind === "fixed"
    ? [l.raw]
    : partsOf(l).flatMap((p) => p.flatMap((t) => (t.t === "atom" ? [t.token] : [])))
  ).filter((raw) => quotesIn(raw) !== null);

/** Every address a link of a line leads to. */
const leadsTo = (l: FolderLine): string[] => [
  ...partsOf(l).flatMap((p) => linksOf(p).map((t) => t.target)),
  ...boxesOf(l).flatMap((raw) => (quotesIn(raw) ?? []).flatMap(targetsIn)),
];

/** Every address a link of the document leads to, which a line may write as the folder shows it. */
const shownTargets = (view: BaseView): ReadonlySet<string> =>
  new Set([...view.entries.values()].flatMap((e) => leadsTo(e.line)));

/** A text box's line with each link a save cannot write as `was` has it; what is said of each goes in `said`. */
function settledBox(raw: string, was: string, led: Led, said: Set<string>): string {
  const before = quotesIn(was) ?? [];
  const now = (quotesIn(raw) ?? []).map((text, k) => {
    const had = targetsIn(before[k] ?? "");
    let at = 0;
    return linkedForm(
      linkedWords(text).map((s) => {
        if (s.target === null) return s;
        const old = had[at++] ?? null;
        const leads = led(s.words, s.target);
        if ("to" in leads) return { ...s, target: leads.to };
        said.add(leads.why);
        return { ...s, target: old };
      }),
    );
  });
  return withQuotes(raw, now);
}

/** Why a link to `target` cannot be written, and what to write. */
function saidOf(
  words: string,
  target: string,
  names: readonly string[],
  fits: readonly FolderLine[],
): string {
  const head = `The link on "${words.trim()}" was not written:`;
  if (!target.startsWith("#"))
    return `${head} "${target}" is no whole address. Write one such as https://… or mailto:…, or #name for a bookmark.`;
  if (fits.length > 1)
    return `${head} "${target.slice(1)}" names ${fits.length} headings (${fits.map((l) => `${l.at.file} line ${l.at.line}`).join(", ")}). Give the one you mean words of its own, or link to a bookmark.`;
  const has =
    names.length === 0
      ? "it has none"
      : `it has ${names
          .slice(0, 5)
          .map((n) => `#${n}`)
          .join(", ")}${names.length > 5 ? " and others" : ""}`;
  return `${head} no heading has those words, and the file has no bookmark "${target.slice(1)}"; ${has}.`;
}

/** A line's words with each link a save cannot write as `was` has it; what is said of each goes in `said`. */
function settled(
  tokens: readonly InlineToken[],
  was: readonly InlineToken[],
  led: Led,
  said: Set<string>,
): readonly InlineToken[] {
  const now = linksOf(tokens);
  const had = linksOf(was);
  const underlined = (words: string): boolean =>
    was.some((t) => t.t === "text" && t.marks.includes("u") && t.text.includes(words));
  const box = was.flatMap((t) =>
    t.t === "atom" && quotesIn(t.token) !== null ? [t.token] : [],
  )[0];
  return tokens.flatMap((t): InlineToken[] => {
    if (t.t === "atom" && quotesIn(t.token) !== null)
      return [{ ...t, token: settledBox(t.token, box ?? "", led, said) }];
    if (t.t !== "link") return [t];
    const leads = led(wordsOf(t.children), t.target);
    if ("to" in leads) return [{ ...t, target: leads.to }];
    said.add(leads.why);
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

/** The line with the pictures typed in it as objects, which no line takes (new-picture.ts). */
function withPictures(l: Anchored, base: FolderLine | undefined): Anchored {
  if (l.kind === "block") return { ...l, text: picturesRead(l.text, base?.kind === "block" ? base.text : []) };
  if (l.kind !== "row") return l;
  const had = base?.kind === "row" ? base.cells.flat(2) : [];
  return { ...l, cells: l.cells.map((c) => c.map((p) => picturesRead(p, had))) };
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
  headings: HeadingLinks,
  out: Collect,
): ReadonlyMap<string, readonly FolderLine[]> {
  const names = view.base.bookmarks ?? [];
  let shown: ReadonlySet<string> | null = null;
  const known = (target: string): boolean =>
    isAddress(target) || (target.startsWith("#") && names.includes(target.slice(1)));
  const ledFrom = (at: LineAt, had: readonly string[]): Led => (words, target) => {
    if (known(target) || had.includes(target)) return { to: target };
    const fits = target.startsWith("#") ? headings.fits(target) : [];
    const [only] = fits;
    if (only !== undefined && fits.length === 1) return { to: headings.lead(only, target, at) };
    shown ??= shownTargets(view);
    return shown.has(target) ? { to: target } : { why: saidOf(words, target, names, fits) };
  };
  const lineOf = (typed: Anchored): FolderLine => {
    const base = typed.anchor === "new" ? undefined : view.entries.get(typed.anchor)?.line;
    if (untyped(typed, base)) return typed;
    const l = withPictures(typed, base);
    const targets = leadsTo(l);
    if (targets.every(known)) return l;
    const led = ledFrom(l.at, base === undefined ? [] : leadsTo(base));
    const said = new Set<string>();
    const line: Anchored =
      l.kind === "block"
        ? { ...l, text: settled(l.text, base?.kind === "block" ? base.text : [], led, said) }
        : l.kind === "row"
          ? {
              ...l,
              cells: l.cells.map((c, k) =>
                c.map((p, j) =>
                  settled(p, base?.kind === "row" ? (base.cells[k]?.[j] ?? []) : [], led, said),
                ),
              ),
            }
          : l.kind === "fixed"
            ? { ...l, raw: settledBox(l.raw, base?.kind === "fixed" ? base.raw : "", led, said) }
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
      else out.notes.push({ note: "part_left", at: l.at, said: s });
    return line;
  };
  const files = new Set([...view.files.values()].flat().map((f) => f.path));
  return new Map(
    [...now].map(([path, lines]) => [
      path,
      !asItWas(view, path, lines) && (files.has(path) || !view.readOnly.has(path))
        ? mapped(lines, (l) => (l.kind === "attach" ? l : lineOf(l)))
        : lines,
    ]),
  );
}
