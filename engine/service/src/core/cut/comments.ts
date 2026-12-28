// The comments that a cut had or brought, in the whole file. One can stand on lines beyond the cut: then the cut had a part
// of its range, and its mark in a paragraph of its own. So what became of it is decided first (it stays, it is taken off,
// it is answered), and its marks are then set right in the text that the edits made.
import type { OpenDocument } from "@agentic-office/contracts";
import { attr, placesOf, readDocument, type CommentInfo, type Named } from "../wml/index.ts";
import { replaceParts } from "../opc/index.ts";
import { textContent } from "../xml/index.ts";
import { wordsOf } from "./align.ts";

/** Names have the prefix that a file binds to Word's namespace. */
const NS = "(?:[\\w.-]+:)?";
type Mark = "RangeStart" | "RangeEnd" | "Reference";
const tag = (mark: Mark, id: string): string => `<${NS}comment${mark}\\b[^>]*?\\s${NS}id="${id}"[^>]*?(?:/>|></${NS}comment${mark}>)`;
/** The mark in its run, where that has nothing else. */
const runOf = (id: string): RegExp => new RegExp(`<${NS}r\\b[^>]*>(?:<${NS}rPr\\b[^>]*/>|<${NS}rPr\\b[^>]*>(?:(?!</${NS}rPr>).)*</${NS}rPr>)?${tag("Reference", id)}</${NS}r>`, "su");
const all = (text: string, mark: Mark, id: string): number[] => [...text.matchAll(new RegExp(tag(mark, id), "gu"))].map((m) => m.index);
const without = (text: string, mark: Mark, id: string): string => text.replace(new RegExp(tag(mark, id), "gu"), "");
const withoutMark = (text: string, id: string): string => without(text.replace(runOf(id), ""), "Reference", id);
const off = (text: string, id: string): string => withoutMark(without(without(text, "RangeStart", id), "RangeEnd", id), id);
const idsIn = (text: string): string[] => [...new Set([...text.matchAll(new RegExp(`<${NS}comment(?:RangeStart|RangeEnd|Reference)\\b[^>]*?\\s${NS}id="(\\d+)"`, "gu"))].map((m) => m[1] ?? ""))];
const isWhole = (text: string, id: string): boolean => {
  const [starts, ends, marks] = [all(text, "RangeStart", id), all(text, "RangeEnd", id), all(text, "Reference", id)];
  return starts.length === 1 && ends.length === 1 && marks.length === 1 && (starts[0] ?? 0) < (ends[0] ?? 0);
};

/** Whether a comment's range has words. */
const hasWords = (text: string, id: string): boolean => new RegExp(`<${NS}t(?:\\s[^>]*)?>[^<]*\\S`, "u").test(text.slice(all(text, "RangeStart", id)[0] ?? 0, all(text, "RangeEnd", id)[0] ?? 0));

/** What came of the comments of a cut, by their ids in the whole file. */
export interface Remarked {
  /** Those taken off. */
  readonly taken: readonly string[];
  /** The answers that it brought, and the comment of the whole file that each is to. */
  readonly answers: readonly { readonly id: string; readonly to: string }[];
  /** Those that came back with a line, of which the whole file has the comment still, on other lines; `cut`: its id in the small file. */
  readonly again: readonly { readonly id: string; readonly of: string; readonly cut: string }[];
  /** Those that the small file has now. */
  readonly there: ReadonlySet<string>;
}

/**
 * The text of a story after the edits, `was` before, with each comment's marks whole that were so or are new: those taken
 * off in the cut go wherever they stand, and an answer stands where the comment does that it is to.
 */
export function withMarks(text: string, was: string, { taken, answers, again, there }: Remarked): string {
  if (!text.includes("comment")) return text;
  let out = again.reduce((all, { id, of }) => reaching(all, id, of), taken.reduce(off, text));
  for (const { id, to } of answers) {
    const mark = runOf(to).exec(out)?.[0];
    if (mark === undefined || isWhole(out, id)) continue;
    const renamed = (xml: string): string => xml.replace(new RegExp(`(\\s${NS}id=")${to}"`, "u"), `$1${id}"`);
    out = off(out, id);
    for (const at of ["RangeStart", "RangeEnd"] as const) out = out.replace(new RegExp(tag(at, to), "u"), (own) => own + renamed(own));
    out = out.replace(mark, () => mark + renamed(mark));
  }
  for (const id of idsIn(out)) if (!isWhole(out, id) && (isWhole(was, id) || !idsIn(was).includes(id))) out = mended(out, id);
  // A range that began or ended in a line that went begins in the next, and ends in the one before.
  const [starts, ends] = [`(?:${tag("RangeStart", "\\d+")})+`, `(?:${tag("RangeEnd", "\\d+")}|${runOf("\\d+").source})+`];
  const isNew = (all: string): boolean => !was.includes(all);
  out = out
    .replace(new RegExp(`(${starts})(<${NS}p(?:\\s[^>]*)?>(?:<${NS}pPr>(?:(?!</${NS}pPr>).)*</${NS}pPr>)?)(?!</)`, "gsu"), (all, marks: string, open: string) => (isNew(all) ? open + marks : all))
    .replace(new RegExp(`<(${NS}p)((?:\\s[^>]*?)?)/>(${ends})`, "gsu"), (all, name: string, more: string, marks: string) => (isNew(all) ? `<${name}${more}>${marks}</${name}>` : all))
    .replace(new RegExp(`(</${NS}p>)(${ends})`, "gsu"), (all, close: string, marks: string) => (isNew(all) ? marks + close : all));
  // One that the cut has no more, and that no line with words is left of, went with them.
  for (const id of idsIn(out)) if (!there.has(id) && isWhole(out, id) && hasWords(was, id) && !hasWords(out, id)) out = off(out, id);
  // A mark that found no line beside it is of a comment that went with its lines.
  return idsIn(out).reduce((text, id) => (new RegExp(`(?:</${NS}(?:p|tbl|sdt)>|<${NS}p(?:\\s[^>]*)?/>|<${NS}body>)(?:${ends})?${runOf(id).source}`, "su").test(text) ? off(text, id) : text), out);
}

/** The range of the comment `of` as far as the marks of `id` reach, which came back with a line; those are gone then. */
function reaching(text: string, id: string, of: string): string {
  const at = (mark: Mark, own: string): number => all(text, mark, own)[0] ?? -1;
  const renamed = (xml: string): string => xml.replace(new RegExp(`(\\s${NS}id=")${id}"`, "u"), `$1${of}"`);
  let out = text;
  const [start, first] = [at("RangeStart", id), at("RangeStart", of)];
  if (start >= 0 && (first < 0 || start < first)) out = without(out, "RangeStart", of).replace(new RegExp(tag("RangeStart", id), "u"), renamed);
  const [end, last] = [at("RangeEnd", id), at("RangeEnd", of)];
  const run = runOf(of).exec(out)?.[0] ?? runOf(id).exec(out)?.[0].replace(new RegExp(`(\\s${NS}id=")${id}"`, "u"), `$1${of}"`);
  if ((last < 0 || end > last) && end >= 0 && run !== undefined) out = withoutMark(without(out, "RangeEnd", of), of).replace(new RegExp(tag("RangeEnd", id), "u"), (own) => renamed(own) + run);
  return off(out, id);
}

/**
 * What somebody made of a small file without the start or the end of a comment whose mark went, as an editor leaves them
 * that takes lines out: the comment is gone there. Null where there is none so.
 */
export function withoutLeftRanges(doc: OpenDocument): OpenDocument | null {
  const edits = readDocument(doc).stories.flatMap(({ named: n, part }) => {
    const text = n.t.source;
    const now = idsIn(text).reduce((xml, id) => (all(xml, "Reference", id).length === 0 ? off(xml, id) : xml), text);
    return now === text ? [] : [{ part, text: now }];
  });
  if (edits.length === 0) return null;
  const made = replaceParts(doc, edits);
  return made.ok ? made.doc : null;
}

/** The marks of one comment made one range and one mark; none where its mark is gone, and the mark alone where the range is. */
function mended(text: string, id: string): string {
  if (all(text, "Reference", id).length === 0) return off(text, id);
  let out = text;
  // Of two, one was left of a line that went and one is on another line of the cut: the range is as far as both.
  for (const [pattern, which] of [[tag("RangeStart", id), 0], [tag("RangeEnd", id), -1], [runOf(id).source, -1]] as const) {
    const found = [...out.matchAll(new RegExp(pattern, "gsu"))].map((m) => m.index);
    const keep = found.at(which);
    if (found.length > 1) out = out.replace(new RegExp(pattern, "gsu"), (own: string, ...more: unknown[]) => (more.find((x) => typeof x === "number") === keep ? own : ""));
  }
  const [start, end] = [all(out, "RangeStart", id)[0], all(out, "RangeEnd", id)[0]];
  const run = runOf(id).exec(out);
  if (start !== undefined && end === undefined && run !== null && start < run.index) {
    const own = new RegExp(tag("RangeStart", id), "u").exec(out)?.[0] ?? "";
    return out.replace(run[0], () => own.replace(/RangeStart/gu, "RangeEnd") + run[0]);
  }
  return start === undefined || end === undefined || start > end ? without(without(out, "RangeStart", id), "RangeEnd", id) : out;
}

/** The comments of a file that have a mark in its text; any other shows nowhere. */
function markedIn(doc: OpenDocument): ReadonlyMap<string, CommentInfo> {
  const { stories, comments } = readDocument(doc);
  if (comments.size === 0) return comments;
  const marked = new Set(stories.flatMap(({ named: n }) => placesOf(n, "w:commentReference").map((at) => attr(n, at, "w", "id") ?? "")));
  return new Map([...comments].filter(([id]) => marked.has(id)));
}

/** The words of a comment of a file. */
function wordsIn(doc: OpenDocument, id: string): string {
  const n = readDocument(doc).stories.find((s) => s.scope === "cmt")?.named;
  const el = n === undefined ? undefined : placesOf(n, "w:comment").find((at) => attr(n, at, "w", "id") === id);
  return n === undefined || el === undefined ? "" : wordsOf(n, el);
}

/**
 * What became of the comments of a small file, `was` before and `now`: those it has no more, by their ids in it, its answers
 * and what came back. `own` gives an id of the small file in the whole one, `long`.
 */
export function remarkedIn(was: OpenDocument, now: OpenDocument, long: OpenDocument, own: (id: string) => string): Remarked {
  const [had, has] = [markedIn(was), markedIn(now)];
  const fresh = [...has.values()].filter((c) => !had.has(c.id));
  const there = fresh.length === 0 ? [] : [...readDocument(long).comments.values()];
  return {
    there: new Set([...has.keys()].map(own)),
    taken: [...had.keys()].filter((id) => !has.has(id)),
    answers: fresh.flatMap((c) => (c.replyTo === null || !had.has(c.replyTo) ? [] : [{ id: own(c.id), to: own(c.replyTo) }])),
    again: fresh.flatMap((c) => {
      const alike = there.filter((x) => x.author === c.author && x.date === c.date && wordsIn(long, x.id) === wordsIn(now, c.id));
      const of = alike.find((x) => x.paraId !== "" && x.paraId === c.paraId) ?? alike.find((x) => x.id === c.id) ?? (alike.length === 1 ? alike[0] : undefined);
      return of === undefined ? [] : [{ id: own(c.id), of: of.id, cut: c.id }];
    }),
  };
}

/** The comments of a file that are on no words, as one whose lines went. */
export function onNothing(doc: OpenDocument): number {
  const { stories, comments } = readDocument(doc);
  if (comments.size === 0) return 0;
  return stories.flatMap(({ named: n }) =>
    placesOf(n, "w:commentRangeStart").filter((from) => {
      const to = placesOf(n, "w:commentRangeEnd").find((at) => attr(n, at, "w", "id") === attr(n, from, "w", "id"));
      return to !== undefined && !placesOf(n, "w:t").some((at) => from < at && at < to);
    }),
  ).length;
}

/** What a mark that is not whole belongs to: `key` is the same for the same one in another file. */
export interface Broken {
  readonly key: string;
  readonly said: string;
}
const RANGES = [["bookmark", "bookmark"], ["moveFromRange", "move"], ["moveToRange", "move"], ["perm", "range that some may edit"]] as const;

/**
 * The fields of a part that a pending change holds one half of: each is there from its beginning to its end, or not at all,
 * once all changes are accepted and once they are rejected.
 */
function halfFields(n: Named): Broken[] {
  const chars = placesOf(n, "w:fldChar");
  const within = (at: number, names: RegExp): boolean => {
    for (let el = n.t.parent[at] ?? -1; el >= 0; el = n.t.parent[el] ?? -1) if (names.test(n.name[el] ?? "")) return true;
    return false;
  };
  const codeOf = (at: number): string => {
    const i = n.name.findIndex((name, k) => k > at && (name === "w:instrText" || name === "w:delInstrText"));
    return i < 0 ? "" : textContent(n.t, i).trim().split(/\s+/u).slice(0, 2).join(" ");
  };
  const out = new Map<string, Broken>();
  const tell = (code: string): void => void out.set(code, { key: `field ${code}`, said: code === "" ? "a field without its beginning" : `the field "${code}", of which one half alone would be struck or put in,` });
  for (const gone of [/^w:(?:del|moveFrom)$/u, /^w:(?:ins|moveTo)$/u]) {
    const open: number[] = [];
    for (const at of chars) {
      if (within(at, gone)) continue;
      const type = attr(n, at, "w", "fldCharType");
      if (type === "begin") open.push(at);
      else if (open.length === 0) tell("");
      else if (type === "end") open.pop();
    }
    for (const at of open) tell(codeOf(at));
  }
  return [...out.values()];
}

/** The comments, bookmarks, moves and fields of a file with a start or an end alone, a mark without a comment, or a comment without one. */
export function brokenMarks(doc: OpenDocument): Broken[] {
  const { stories, comments } = readDocument(doc);
  const out: Broken[] = [];
  const said = (id: string): string => {
    const c = comments.get(id);
    const words = wordsIn(doc, id).slice(0, 60);
    return c === undefined ? `a comment that the file has not (${id})` : `the comment "${words}" by ${c.author}`;
  };
  const marked = new Set<string>();
  const byId = (n: Named, name: string): Map<string, number[]> => Map.groupBy(placesOf(n, name), (at) => attr(n, at, "w", "id") ?? "");
  for (const { named: n, scope } of stories) {
    if (scope === "cmt") continue;
    const [starts, ends, marks] = [byId(n, "w:commentRangeStart"), byId(n, "w:commentRangeEnd"), byId(n, "w:commentReference")];
    for (const id of new Set([...starts.keys(), ...ends.keys(), ...marks.keys()])) {
      marked.add(id);
      const [s, e, m] = [starts, ends, marks].map((x) => x.get(id) ?? []) as [number[], number[], number[]];
      // A mark alone is a comment on a place and no words.
      const inLine = (at: number): boolean => {
        let el = at;
        while (el >= 0 && n.name[el] !== "w:p") el = n.t.parent[el] ?? -1;
        return el >= 0;
      };
      // Its reference can stand before the end: where that is in a line that waits to be put in, it is outside of the change.
      const whole = m.length === 1 && m.every(inLine) && s.length === e.length && s.length <= 1 && (s[0] ?? 0) <= (e[0] ?? 0) && (s[0] ?? 0) <= (m[0] ?? 0);
      if (!whole || !comments.has(id)) out.push({ key: `comment ${said(id)}`, said: said(id) });
    }
    out.push(...halfFields(n));
    for (const [name, what] of RANGES) {
      const [from, to] = [byId(n, `w:${name}Start`), byId(n, `w:${name}End`)];
      for (const id of new Set([...from.keys(), ...to.keys()])) {
        const [s, e] = [from.get(id) ?? [], to.get(id) ?? []];
        if (s.length === 1 && e.length === 1) continue;
        const own = s[0] === undefined ? undefined : attr(n, s[0], "w", "name");
        out.push({ key: `${what} ${own ?? id}`, said: `the ${what} ${own === undefined ? `with the id ${id}` : `"${own}"`}` });
      }
    }
  }
  for (const [id] of comments) if (!marked.has(id)) out.push({ key: `comment ${said(id)}`, said: said(id) });
  return out;
}
