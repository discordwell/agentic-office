// What a Word file still holds that a person would want to know before it leaves the house: changes nobody has decided,
// comments, places nobody has filled in, words that do not show, and what any Office file holds beside (office.ts).
import { attr, atomsIn, isBare, mainDocumentPart, namedPart, paragraphsOf, placesToFill, readDocument, related, relationshipsOf, type Atom, type Named, type Piece, type WBlock, type WPara } from "@agentic-office/service/core";
import type { StoryScope } from "@agentic-office/types";
import type { WordFile } from "../file.ts";
import type { Laid } from "../layout.ts";
import { linesOf } from "../session.ts";
import { counted, leftHeld, nameHeld, pathsHeld, pathsOnce, propertiesHeld, short, type LineAt } from "./office.ts";
import type { Held, PlaceKind } from "./types.ts";

/** All but a table's grid as it was (w:tblGridChange), which names nobody and shows nobody anything. */
const CHANGES = /^w:(?:ins|del|moveFrom|moveTo|cellIns|cellDel|cellMerge|numberingChange|\w+PrChange)$/u;
const isWords = (scope: StoryScope): boolean => scope !== "cmt";
const wordsOf = (atoms: readonly Atom[]): string => atoms.flatMap((a) => (a.kind === "text" ? [a.text] : [])).join("");
const elements = (n: Named, of: (name: string) => boolean): number[] => Array.from({ length: n.t.count }, (_, i) => i).filter((i) => of(n.name[i] ?? ""));

/** The line that an element of a story stands on: the last one that begins at it or before it. */
function lineFinder(lines: readonly Laid[]): (scope: StoryScope, el: number) => string | null {
  const byScope = new Map([...Map.groupBy(lines, (l) => l.scope)].map(([scope, own]) => [scope, own.filter((l) => l.el >= 0).toSorted((a, b) => a.el - b.el)] as const));
  return (scope, el) => {
    const own = byScope.get(scope) ?? [];
    let [low, high] = [0, own.length];
    while (low < high) {
      const mid = (low + high) >> 1;
      if ((own[mid]?.el ?? 0) <= el) low = mid + 1;
      else high = mid;
    }
    return own[low - 1]?.line ?? null;
  };
}
type LineOf = ReturnType<typeof lineFinder>;
interface Story {
  readonly scope: StoryScope;
  readonly n: Named;
  readonly blocks: readonly WBlock[];
}

function changesHeld(lines: readonly Laid[], stories: readonly Story[]): Held[] {
  const by = new Map<string, { ids: Set<string>; lines: Set<string> }>();
  for (const l of lines)
    for (const p of l.pending) {
      const own = by.get(p.author) ?? { ids: new Set(), lines: new Set() };
      own.ids.add(p.id);
      own.lines.add(l.line);
      by.set(p.author, own);
    }
  // One of a section or a table's grid stands on no line.
  for (const { n } of stories)
    for (const i of elements(n, (name) => CHANGES.test(name))) {
      const author = attr(n, i, "w", "author") ?? "";
      if (!by.has(author)) by.set(author, { ids: new Set(), lines: new Set() });
      if (by.get(author)?.lines.size === 0) by.get(author)?.ids.add(`${n.name[i]} ${i}`);
    }
  return [...by].map(([author, own]) => ({
    kind: "tracked",
    author,
    count: own.ids.size,
    lines: [...own.lines],
    said: `${counted(own.ids.size, "tracked change")} by ${author === "" ? "nobody named" : author} ${own.ids.size === 1 ? "is" : "are"} not decided.`,
  }));
}

function commentsHeld(file: WordFile, stories: readonly Story[], lineOf: LineOf): Held[] {
  const { comments } = readDocument(file.doc);
  const on = new Map<string, string>();
  for (const { scope, n } of stories)
    for (const i of elements(n, (name) => name === "w:commentRangeStart" || name === "w:commentReference")) {
      const [id, line] = [attr(n, i, "w", "id") ?? "", lineOf(scope, i)];
      if (line !== null && !on.has(id)) on.set(id, line);
    }
  const said = stories.find((s) => s.scope === "cmt")?.n;
  const answers = Map.groupBy([...comments.values()].filter((c) => c.replyTo !== null), (c) => c.replyTo);
  return [...comments.values()].flatMap((c): Held[] => {
    if (c.replyTo !== null && comments.has(c.replyTo)) return [];
    const text = said === undefined ? "" : c.blocks.map((b) => wordsOf(atomsIn(said, b.at))).join("\n");
    const count = answers.get(c.id)?.length ?? 0;
    const line = on.get(c.id);
    const more = count === 0 ? "" : `, with ${counted(count, "answer")}`;
    return [{ kind: "comment", author: c.author, date: c.date, text, settled: c.resolved, answers: count, count: 1, lines: line === undefined ? [] : [line], said: `A comment by ${c.author === "" ? "nobody named" : c.author} is ${c.resolved ? "settled" : "open"}${more}: "${short(text)}".` }];
  });
}

/** A row of dots or of low lines, as on paper for a pen; not the dots that lead to a page's number. */
const DOTS = /(?<![.…_])(?:[.…]{4,}|…{2,}|_{4,})(?![.…_]|\s*\d+\s*$)/gu;
const KIND = { control: "field", older: "field", merge: "merge", worked: "merge", typed: "typed" } as const;
const PLACE: Readonly<Record<PlaceKind, string>> = { field: "a field to fill in", merge: "a merge field", typed: "a place to fill in" };

/** The words before a row of dots, which name it: "Date" of "Date: ……". */
const labelOf = (text: string): string =>
  text
    .replace(/^.*(?:[.…_]{4,}|\uFFFC|[,;.?!]\s)/su, "")
    .replace(/[\s:]+$/u, "")
    .trim()
    .split(/\s+/u)
    .slice(-5)
    .join(" ");

function placesHeld(stories: readonly Story[], lineOf: LineOf): Held[] {
  const found: { name: string; place: PlaceKind; mark: string; line: string | null }[] = [];
  for (const { scope, n } of stories) {
    for (const p of placesToFill(n)) {
      if (p.twin || !isBare(n, p)) continue;
      for (const name of p.k === "worked" ? p.names : p.names.slice(0, 1)) found.push({ name, place: KIND[p.k], mark: p.k === "worked" ? `«${name}»` : p.mark, line: lineOf(scope, p.at) });
    }
    for (const p of paragraphsOf(n)) {
      const text = atomsIn(n, p).flatMap((a) => (a.kind === "text" || a.kind === "gap" ? [a.text] : [])).join("");
      for (const m of text.matchAll(DOTS)) found.push({ name: labelOf(text.slice(0, m.index)), place: "typed", mark: m[0].slice(0, 4), line: lineOf(scope, p) });
    }
  }
  return [...Map.groupBy(found, (f) => `${f.place} ${f.name.toLowerCase()} ${f.mark}`).values()].flatMap((all): Held[] => {
    const [first] = all;
    if (first === undefined) return [];
    const { name, place, mark } = first;
    const what = name === "" ? `A place marked "${mark}"` : `"${name}", ${PLACE[place]}`;
    return [{ kind: "open_place", name, place, mark, count: all.length, lines: [...new Set(all.flatMap((f) => f.line ?? []))], said: `${what}, is still open${all.length === 1 ? "" : ` in ${all.length} places`}.` }];
  });
}

const paragraphsIn = (blocks: readonly WBlock[]): WPara[] =>
  blocks.flatMap((b) => (b.k === "p" ? [b, ...paragraphsIn(b.pieces.flatMap(boxesIn))] : b.k === "tbl" ? b.rows.flatMap((r) => r.cells.flatMap((c) => paragraphsIn(c.blocks))) : paragraphsIn(b.blocks)));
const boxesIn = (p: Piece): readonly WBlock[] => (p.k === "object" ? p.inner : p.k === "link" || p.k === "control" ? p.children.flatMap(boxesIn) : []);
/** The runs of a paragraph that hold words and do not show, as Word hides them, with those words. */
function hiddenIn(p: WPara): { readonly run: number; readonly el: number; readonly text: string }[] {
  const of = (x: Piece): { run: number; el: number; text: string }[] => {
    if (x.k === "text") return x.props.vanish === true && !x.revs.some((r) => r.kind === "del" || r.kind === "moveFrom") ? [{ run: x.run, el: x.el, text: x.text }] : [];
    return x.k === "link" || x.k === "control" ? x.children.flatMap(of) : x.k === "field" ? x.result.flatMap(of) : [];
  };
  return p.pieces.flatMap(of);
}

/** The hidden words of all these blocks, those in their cells and boxes too. */
export const hiddenRuns = (blocks: readonly WBlock[]): ReturnType<typeof hiddenIn> =>
  paragraphsIn(blocks).flatMap((p) => {
    const own = hiddenIn(p);
    return own.some((h) => h.text.trim() !== "") ? own : [];
  });

function hiddenHeld(stories: readonly Story[], lineOf: LineOf): Held[] {
  return stories.flatMap(({ scope, n, blocks }): Held[] => {
    const lined = (el: number): string[] => [lineOf(scope, el) ?? ""].filter((l) => l !== "");
    const words = paragraphsIn(blocks).flatMap((p): Held[] => {
      const text = hiddenIn(p).map((h) => h.text).join("");
      return text.trim() === "" ? [] : [{ kind: "hidden", what: "words", text, count: 1, lines: lined(p.at), said: `These words are hidden: "${short(text)}".` }];
    });
    const rows = elements(n, (name) => name === "w:hidden")
      .map((i) => n.t.parent[n.t.parent[i] ?? -1] ?? -1)
      .filter((row) => n.name[row] === "w:tr")
      .map((row): Held => {
        const text = wordsOf(atomsIn(n, row));
        return { kind: "hidden", what: "rows", text, count: 1, lines: lined(row), said: `A row of a table is hidden: "${short(text)}".` };
      });
    const shapes = elements(n, (name) => name === "wp:docPr")
      .filter((i) => /^(?:1|true)$/u.test(attr(n, i, "", "hidden") ?? ""))
      .map((i): Held => {
        const text = attr(n, i, "", "descr") || attr(n, i, "", "name") || "";
        return { kind: "hidden", what: "shape", text, count: 1, lines: lined(i), said: `A picture or shape is hidden${text === "" ? "" : `: "${short(text)}"`}.` };
      });
    return [...words, ...rows, ...shapes];
  });
}

/** The variables that a macro or a template keeps in the file. */
function variablesHeld(settings: Named | null): Held[] {
  if (settings === null) return [];
  return elements(settings, (name) => name === "w:docVar").flatMap((i): Held[] => {
    const [name, value] = [attr(settings, i, "w", "name") ?? "", attr(settings, i, "w", "val") ?? ""];
    return value.trim() === "" ? [] : [{ kind: "property", name, value, count: 1, lines: [], said: `Its variables say ${name}: "${short(value)}".` }];
  });
}

const PATH_IN_CODE = /(?:[A-Za-z]:\\{1,2}|\\{2,4}(?=\w)|file:\/\/)[^"]*/gu;
/** The files that its fields read, by their codes: INCLUDETEXT "C:\\Clauses\\one.docx". */
function codesHeld(stories: readonly Story[], lineOf: LineOf): Held[] {
  return pathsOnce(
    stories.flatMap(({ scope, n }) =>
      paragraphsOf(n).flatMap((p) => {
        const code = atomsIn(n, p).flatMap((a) => (a.kind === "code" ? [a.text] : [])).join("");
        return [...code.matchAll(PATH_IN_CODE)].map((m) => ({ path: m[0].trim().replace(/\\\\/gu, "\\"), as: "link" as const, said: "A field reads", line: lineOf(scope, p) }));
      }),
    ),
  );
}

/** The people whom the file lists for their comments and changes, whether these still stand or not. */
function peopleOf({ doc }: WordFile): string[] {
  const n = relatedTo(doc, "people");
  return n === null ? [] : [...new Set(elements(n, (name) => name === "w15:person").map((i) => attr(n, i, "w15", "author") ?? ""))].filter((name) => name !== "");
}
const relatedTo = (doc: WordFile["doc"], kind: "people" | "settings"): Named | null => namedPart(doc, related(relationshipsOf(doc, mainDocumentPart(doc)), kind));

export async function wordHolds(file: WordFile): Promise<Held[]> {
  const { lines } = await linesOf(file);
  const all: Story[] = readDocument(file.doc).stories.map((s) => ({ scope: s.scope, n: s.named, blocks: s.blocks }));
  const stories = all.filter((s) => isWords(s.scope));
  const lineOf = lineFinder(lines);
  const places = new Map(readDocument(file.doc).stories.map((s) => [s.part, s] as const));
  const lineAt: LineAt = (part, offset) => {
    const story = places.get(part);
    if (story === undefined) return null;
    const { start, count } = story.named.t;
    let [low, high] = [0, count];
    while (low < high) {
      const mid = (low + high) >> 1;
      if ((start[mid] ?? 0) <= offset) low = mid + 1;
      else high = mid;
    }
    return lineOf(story.scope, low - 1);
  };
  const changes = changesHeld(lines, all);
  const comments = commentsHeld(file, all, lineOf);
  const known = new Set([...changes, ...comments].flatMap((h) => ("author" in h ? [h.author] : [])));
  return [
    ...changes,
    ...comments,
    ...placesHeld(stories, lineOf),
    ...hiddenHeld(stories, lineOf),
    ...propertiesHeld(file.doc),
    ...variablesHeld(relatedTo(file.doc, "settings")),
    ...peopleOf(file)
      .filter((name) => !known.has(name))
      .map((name) => nameHeld(name, "person", "in its list of people who commented or changed something")),
    ...pathsHeld(file.doc, lineAt),
    ...codesHeld(stories, lineOf),
    ...leftHeld(file.doc, lineAt),
  ];
}
