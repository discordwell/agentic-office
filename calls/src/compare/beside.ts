// What two files differ in beside their lines' words and looks: the comments on the lines, the pages of the last
// section, which no line ends, and the styles that lines of both files have.
import {
  commentText,
  DEFAULTS,
  keyOf,
  pagesLook,
  sectionProps,
  sideSaid,
  styleLooks,
  turnsOf,
  turnsSaid,
  viewOf,
  type Look,
  type Turn,
} from "@agentic-office/service/core";
import type { Laid, Layout } from "../layout.ts";
import type { SaidChange } from "../changes.ts";
import type { Pairs } from "./compare.ts";
import { sameMeaning } from "./units.ts";

interface Said {
  readonly id: string;
  readonly line: Laid;
  /** The words it stands on. */
  readonly on: string;
  readonly author: string;
  readonly date: string;
  readonly text: string;
  readonly resolved: boolean;
}

/** The comments on the lines, answers too, each as its author wrote it. */
function commentsOf(l: Layout): Said[] {
  const { wdoc, stories } = viewOf(l.doc);
  if (wdoc.comments.size === 0) return [];
  const on = new Map<string, { readonly line: Laid; readonly quote: string }>();
  for (const b of stories.flatMap((s) => s.blocks)) {
    const line = l.lineAt(b.scope, b.path);
    if (line !== undefined && b.body.k === "text") for (const c of b.body.comments) on.set(c.id, { line, quote: c.quote });
  }
  return [...wdoc.comments.values()].flatMap((c) => {
    const at = on.get(c.id) ?? on.get(c.replyTo ?? "");
    return at === undefined ? [] : [{ id: c.id, line: at.line, on: at.quote, author: c.author, date: c.date, text: commentText(wdoc, c.id), resolved: c.resolved }];
  });
}

/**
 * Each comment of the older file with the one it is in the newer: programs give comments other ids. One with other words
 * is told by its author, its time and its place, since several can be written in one minute.
 */
function commentPairs(old: readonly Said[], now: readonly Said[], { nowOf }: Pairs): Map<Said, Said> {
  const out = new Map<Said, Said>();
  const taken = new Set<Said>();
  const by = (x: Said, y: Said): boolean => x.author === y.author && x.date === y.date;
  const alone = (some: readonly Said[], c: Said): boolean => some.filter((x) => by(x, c)).length === 1;
  const same: ((c: Said, n: Said) => boolean)[] = [
    (c, n) => by(c, n) && c.text === n.text && nowOf.get(c.line) === n.line,
    (c, n) => by(c, n) && c.text === n.text,
    (c, n) => c.author === n.author && c.text === n.text,
    (c, n) => by(c, n) && nowOf.get(c.line) === n.line,
    (c, n) => by(c, n) && alone(old, c) && alone(now, n),
  ];
  for (const is of same)
    for (const c of old) {
      if (out.has(c)) continue;
      const to = now.find((x) => !taken.has(x) && is(c, x));
      if (to === undefined) continue;
      out.set(c, to);
      taken.add(to);
    }
  return out;
}

/** What one file has otherwise of the other's comments, by their ids in each, and which are the same in both. */
export interface CommentsBetween {
  readonly added: readonly Said[];
  readonly gone: readonly Said[];
  /** Those of both, the older file's first, and whether each stands elsewhere now. */
  readonly pairs: readonly (readonly [Said, Said, boolean])[];
}
export function commentsBetween(before: Layout, after: Layout, all: Pairs): CommentsBetween {
  const { nowOf, units } = all;
  const [old, now] = [commentsOf(before), commentsOf(after)];
  const pairs = commentPairs(old, now, all);
  const back = new Set(pairs.values());
  return {
    added: now.filter((n) => !back.has(n)),
    gone: old.filter((c) => !pairs.has(c)),
    // It goes with the words it is on: other words of a line that reads the same are another place.
    pairs: [...pairs].map(([c, n]) => [c, n, nowOf.get(c.line) !== n.line || (c.on !== n.on && units.get(c.line)?.words === units.get(n.line)?.words)] as const),
  };
}

function commentChanges(before: Layout, after: Layout, all: Pairs): SaidChange[] {
  const { was, nowOf } = all;
  const { added, gone, pairs } = commentsBetween(before, after, all);
  const told = (c: Said | null, n: Said | null, what?: string): SaidChange => {
    const line = n?.line ?? (c === null ? undefined : (nowOf.get(c.line) ?? c.line));
    const then = c?.line ?? (n === null ? undefined : was.get(n.line));
    return {
      kind: "comment",
      part: line?.part ?? null,
      line: line?.line ?? null,
      para: line?.para ?? null,
      oldLine: then?.line ?? null,
      oldPara: then?.para ?? null,
      was: c?.text ?? null,
      now: n?.text ?? null,
      ...(what === undefined ? {} : { what }),
      revisions: [],
    };
  };
  return [
    ...gone.map((c) => told(c, null)),
    ...pairs.flatMap(([c, n, elsewhere]): SaidChange[] => {
      const what = [...(c.resolved === n.resolved ? [] : [n.resolved ? "settled" : "opened again"]), ...(elsewhere ? [`on "${c.on}" → on "${n.on}"`] : [])];
      return c.text === n.text && what.length === 0 ? [] : [told(c, n, what.length === 0 ? undefined : what.join(" · "))];
    }),
    ...added.map((n) => told(null, n)),
  ];
}

/** A change of what is on no line, by the values that differ. */
const ofNoLine = (kind: "pages" | "style", part: SaidChange["part"], name: string, turns: readonly Turn[]): SaidChange => {
  const lead = kind === "style" ? `${name}: ` : "";
  return {
    kind,
    part,
    line: null,
    para: null,
    oldLine: null,
    oldPara: null,
    was: `${lead}${sideSaid(turns, "was")}`,
    now: `${lead}${sideSaid(turns, "now")}`,
    what: turnsSaid(turns),
    revisions: [],
  };
};

function lastPages({ doc }: Layout): Look | null {
  const { wdoc } = viewOf(doc);
  const story = wdoc.stories.find((s) => s.scope === "body");
  const sect = story === undefined ? undefined : sectionProps(story.named).at(-1);
  return story === undefined || sect === undefined ? null : pagesLook({ doc, wdoc, story }, sect);
}

/** By a style's name, the values that the two files' definitions of it differ in. */
export type StyleTurns = ReadonlyMap<string, readonly Turn[]>;
export function styleTurns(before: Layout, after: Layout): StyleTurns {
  if (sameMeaning(before, after)) return new Map();
  const [old, now] = [styleLooks(before.doc, viewOf(before.doc).wdoc), styleLooks(after.doc, viewOf(after.doc).wdoc)];
  const all = [...old].flatMap(([name, look]) => {
    const other = now.get(name);
    return other === undefined || keyOf(other) === keyOf(look) ? [] : [[name, turnsOf(look, other)] as const];
  });
  // What the defaults have otherwise every style on them has too.
  const under = all.find(([name]) => name === DEFAULTS)?.[1] ?? [];
  const own = (t: Turn): boolean => !under.some((d) => d.name === t.name && d.was === t.was && d.now === t.now);
  return new Map(all.map(([name, turns]) => [name, name === DEFAULTS ? turns : turns.filter(own)] as const));
}

/** The styles of `styles` that text of either file has. */
function styleChanges(before: Layout, after: Layout, styles: StyleTurns): SaidChange[] {
  if (styles.size === 0) return [];
  const used = new Set([before, after].flatMap((l) => viewOf(l.doc).stories.flatMap((s) => s.blocks.flatMap((b) => (b.body.k === "text" || b.body.k === "table" ? [b.body.style] : [])))));
  return [...styles].filter(([name, turns]) => turns.length > 0 && (name === DEFAULTS || used.has(name))).map(([name, turns]) => ofNoLine("style", null, name, turns));
}

export function changesBeside(before: Layout, after: Layout, pairs: Pairs, styles: StyleTurns): SaidChange[] {
  const [p, q] = [lastPages(before), lastPages(after)];
  const turned = p === null || q === null ? [] : turnsOf(p, q);
  const pages = turned.length === 0 ? [] : [ofNoLine("pages", "body", "last", turned)];
  return [...commentChanges(before, after, pairs), ...pages, ...styleChanges(before, after, styles)];
}

/** `changes` with `more` among them, each where its line stands in the newer file, and those of no line at the end. */
export function among(changes: readonly SaidChange[], more: readonly SaidChange[], { lines }: Layout): SaidChange[] {
  if (more.length === 0) return [...changes];
  const at = new Map(lines.map((l, k) => [l.line as string, k] as const));
  const placeOf = (c: SaidChange): number | undefined => (c.line === null ? Number.POSITIVE_INFINITY : c.kind === "removed" ? undefined : at.get(c.line));
  const out = [...changes];
  for (const c of more) {
    const place = placeOf(c) ?? Number.POSITIVE_INFINITY;
    const next = out.findIndex((x) => (placeOf(x) ?? -1) > place);
    if (next < 0) out.push(c);
    else out.splice(next, 0, c);
  }
  return out;
}
