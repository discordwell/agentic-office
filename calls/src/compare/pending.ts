// Which tracked changes of one file are still pending in another. Word gives each a new id whenever it saves, so one is
// known by its author, its date, its kind and its words, and by its id only where those agree.
import { attr, diffOf, textContent, tokensIn, type Named, type Piece, type WPara } from "@agentic-office/service/core";
import type { Laid, Layout } from "../layout.ts";
import { idAt, idsIn, storiesOf, up } from "../revisions.ts";
import type { Pending } from "../types.ts";
import type { Unit } from "./units.ts";

interface Rev {
  readonly id: string;
  readonly kind: string;
  readonly author: string;
  readonly who: string;
  readonly words: string;
}

const REVISED = /<w:(?:ins|del|moveFrom|moveTo|cellIns|cellDel|cellMerge|numberingChange|\w+Change)\b/u;
const revised = new WeakMap<Named, boolean>();
/** Read once of a part: a join asks it of the same parts again and again. */
function holdsRevisions(n: Named): boolean {
  const had = revised.get(n) ?? REVISED.test(n.t.source);
  revised.set(n, had);
  return had;
}
function revsIn(layout: Layout): Rev[] {
  return [...storiesOf(layout.doc).values()].filter(holdsRevisions).flatMap((n) =>
    n.name.flatMap((name, i) => {
      const id = idAt(n, i);
      return id === "" ? [] : [{ id, kind: name, author: attr(n, i, "w", "author") ?? "", who: [name, attr(n, i, "w", "author"), attr(n, i, "w", "date")].join("\u0000"), words: textIn(n, name === "w:rPrChange" ? (n.t.parent[n.t.parent[i] ?? i] ?? i) : i) }];
    }),
  );
}
function textIn(n: Named, el: number): string {
  let out = "";
  const last = n.t.pair[el] ?? el;
  for (let i = el + 1; i < last; i++) if (n.name[i] === "w:t" || n.name[i] === "w:delText") out += textContent(n.t, i);
  return out;
}

/** Whether a tracked change stands round runs that show nothing, as in an empty cell that was struck: nobody sees it. */
function isBlank(n: Named, el: number): boolean {
  const last = n.t.pair[el] ?? el;
  if (last === el || !/^w:(?:ins|del|moveFrom|moveTo)$/u.test(n.name[el] ?? "") || textIn(n, el) !== "") return false;
  for (let i = el + 1; i < last; i++) if (n.name[i] !== "" && !/^w:(?:r|rPr|t|delText)$/u.test(n.name[i] ?? "") && n.name[n.t.parent[i] ?? -1] !== "w:rPr") return false;
  return true;
}
const blankIn = (layout: Layout): Set<string> => new Set([...storiesOf(layout.doc).values()].filter(holdsRevisions).flatMap((n) => n.name.flatMap((_, i) => (isBlank(n, i) ? [idAt(n, i)] : []))));

/** Whether a file holds any tracked change. */
export const tracks = (layout: Layout): boolean => [...storiesOf(layout.doc).values()].some(holdsRevisions);

/** The ids of a file's revisions that were not there before. */
export const freshIn = (layout: Layout, there: ReadonlySet<string>): Set<string> => new Set(revsIn(layout).flatMap((r) => (there.has(r.id) ? [] : r.id)));

export interface Kept {
  /** The newer file's ids of the revisions that were pending in the older one. */
  readonly there: ReadonlySet<string>;
  /** The older file's ids of those that are pending no more. */
  readonly gone: ReadonlySet<string>;
}

export function revisionsKept(before: Layout, after: Layout): Kept {
  const old = revsIn(before);
  if (old.length === 0) return { there: new Set(), gone: new Set() };
  const all = revsIn(after);
  const there = new Set<string>();
  const stays = new Set<string>();
  const byId = new Map(old.map((r) => [r.id, r] as const));
  const keep = (r: Rev, was: Rev | undefined): void => {
    if (was === undefined) return;
    there.add(r.id);
    stays.add(was.id);
  };
  const isOwn = (r: Rev): boolean => byId.get(r.id)?.who === r.who;
  for (const r of all) if (isOwn(r) && byId.get(r.id)?.words === r.words) keep(r, byId.get(r.id));
  // One with another id than it had there was given a new one; then come those that hold other words now, or are a half
  // of one that new words cut in two.
  const byWho = Map.groupBy(old, (r) => r.who);
  const free = (r: Rev, fits: (o: Rev) => boolean): Rev | undefined => (there.has(r.id) ? undefined : byWho.get(r.who)?.find((o) => fits(o)));
  for (const r of all) keep(r, free(r, (o) => !stays.has(o.id) && o.words === r.words));
  for (const r of all) if (!there.has(r.id) && isOwn(r) && !stays.has(r.id)) keep(r, byId.get(r.id));
  for (const r of all) keep(r, free(r, (o) => r.words !== "" && o.words !== r.words && o.words.includes(r.words)));
  // Word can take the names off a file as it saves it.
  for (const r of all) {
    if (there.has(r.id) || !NAMELESS.test(r.author)) continue;
    const was = old.find((o) => !stays.has(o.id) && o.kind === r.kind && o.words === r.words);
    if (was === undefined) continue;
    there.add(r.id);
    stays.add(was.id);
  }
  const left = idsInAll(before).filter((id) => !stays.has(id));
  const blank = left.length === 0 ? null : blankIn(before);
  return { there, gone: new Set(left.filter((id) => blank?.has(id) !== true)) };
}
const NAMELESS = /^(?:|Author|Autor|Auteur|Unknown)$/u;
const idsInAll = (l: Layout): string[] => [...storiesOf(l.doc).values()].flatMap(idsIn);

/** What a line reads with the pending changes `rejected` rejected and all others accepted. */
export function wordsWith(u: Unit, rejected: ReadonlySet<string>): string {
  const out: string[] = [];
  const stands = (revs: Extract<Piece, { k: "text" }>["revs"]): boolean =>
    revs.every((r) => {
      const no = rejected.has(r.id) || rejected.has(r.change);
      return r.kind === "del" || r.kind === "moveFrom" ? no : r.kind === "format" || !no;
    });
  const walk = (pieces: readonly Piece[]): void => {
    for (const p of pieces) {
      if (p.k === "mark") continue;
      if (p.k === "link" || p.k === "control") walk(p.children);
      else if (p.k === "field") walk(p.result);
      else if (stands(p.revs)) out.push(p.k === "text" ? p.text : p.k === "object" ? `⟦${p.construct}⟧` : " ");
    }
  };
  for (const b of u.blocks) if (b.source.k === "p") walk((b.source.para as WPara).pieces);
  return out.join("");
}

/** How a pending change of the older file's line that the newer one has no more was decided. */
export type Decide = (l: Laid, p: Pending) => "accepted" | "rejected";

/**
 * Whether words that were put in or struck are in the newer file is told by their place among the others of their line,
 * since a comma or a "the" stands in it more than once. `sameLook`: whether a line looks as it did with every change
 * accepted; `news`: the newer file's lines that were none of the older's.
 */
export function deciderOf(before: Layout, nowOf: ReadonlyMap<Laid, Laid>, after: Layout, news: readonly Laid[], sameLook: (l: Laid) => boolean): Decide {
  const [old, now] = [storiesOf(before.doc), storiesOf(after.doc)];
  const at = new Map<string, { readonly n: Named; readonly el: number }>();
  for (const n of old.values())
    if (holdsRevisions(n))
      n.name.forEach((_, i) => {
        const id = idAt(n, i);
        if (id !== "" && !at.has(id)) at.set(id, { n, el: i });
      });
  /** By line, the ids of the revisions some words of which the newer file has. */
  const kept = new Map<Laid, ReadonlySet<string>>();
  const keptIn = (l: Laid): ReadonlySet<string> => {
    const had = kept.get(l);
    if (had !== undefined) return had;
    const out = new Set<string>();
    const [to, n] = [nowOf.get(l), old.get(l.scope)];
    const m = to === undefined ? undefined : now.get(to.scope);
    if (to !== undefined && n !== undefined && m !== undefined && l.el >= 0 && to.el >= 0) {
      const [tokens, theirs] = [tokensIn(n, l.el), tokensIn(m, to.el)];
      const { at: place } = diffOf(tokens, theirs);
      tokens.forEach((t, i) => {
        const same = theirs[place[i] ?? -1];
        const went = same === undefined ? null : wentOf(t, same);
        if (same !== undefined) for (const a of t.atoms) for (const w of a.chain) if (w.rev !== null && (went === null || STRIKES.has(w.rev.kind) !== went)) out.add(w.rev.id);
      });
    }
    kept.set(l, out);
    return out;
  };
  /** Of a line that waits with things that are no words, as a picture, an equation or a tab: whether they stand in the newer file; null where it has none. */
  const thingsStand = (l: Laid): boolean | null => {
    const [to, n] = [nowOf.get(l), old.get(l.scope)];
    const m = to === undefined ? undefined : now.get(to.scope);
    if (to === undefined || n === undefined || m === undefined || l.el < 0 || to.el < 0) return null;
    const [struck, living] = [thingsIn(n, l.el), thingsIn(n, l.el, true)];
    return struck === living ? null : thingsIn(m, to.el, true) > living;
  };
  const read = new Set(news.map((l) => bare(textIn(now.get(l.scope) as Named, l.el))));
  /** Whether the words of a revision stand in the newer file; null for one of no words. */
  const stands = (l: Laid, id: string): boolean | null => {
    const found = at.get(id);
    if (found === undefined || bare(textIn(found.n, found.el)) === "") return null;
    const line = old.get(l.scope) === found.n && found.el > l.el && found.el < (found.n.t.pair[l.el] ?? l.el);
    if (line) return keptIn(l).has(id);
    // A paragraph struck whole is listed on the line after it.
    const p = up(found.n, found.el).find((el) => found.n.name[el] === "w:p");
    return p !== undefined && read.has(bare(textIn(found.n, p)));
  };
  return (l, p) => {
    const strikes = /deletion/u.test(p.kind);
    if (!strikes && !/insertion|move/u.test(p.kind)) return sameLook(l) ? "accepted" : "rejected";
    const own = p.id.split("+").map((id) => stands(l, id)).find((x) => x !== null);
    const same = (q: Pending): boolean => q !== p && q.author === p.author && q.date === p.date && /deletion/u.test(q.kind) === strikes;
    // A mark's own change is decided with the words beside it.
    const there = own ?? l.pending.filter(same).flatMap((q) => q.id.split("+").map((id) => stands(l, id))).find((x) => x !== null) ?? (strikes ? (thingsStand(l) ?? false) : nowOf.has(l));
    return there === strikes ? "rejected" : "accepted";
  };
}
const STRIKES: ReadonlySet<string> = new Set(["del", "moveFrom"]);
type Token = ReturnType<typeof tokensIn>[number];
/**
 * Of a field in which what it showed waits struck beside what it shows, as a clause's number that followed: whether it reads
 * in the newer file as with that accepted (true) or refused (false); null where it does not tell. It is one word in its line.
 */
function wentOf(was: Token, is: Token): boolean | null {
  const reads = (t: Token, without: (kind: string) => boolean): string =>
    t.atoms.map((a) => (a.k === "char" && !a.code && !a.chain.some((w) => w.rev !== null && without(w.rev.kind)) ? a.ch : "")).join("");
  const [accepted, refused] = [reads(was, (kind) => STRIKES.has(kind)), reads(was, (kind) => !STRIKES.has(kind) && kind !== "format")];
  const now = reads(is, (kind) => STRIKES.has(kind));
  return accepted === refused || (now !== accepted && now !== refused) ? null : now === accepted;
}

const bare = (s: string): string => s.replace(/\s+/gu, "");
const THINGS: ReadonlySet<string> = new Set(["w:drawing", "w:pict", "w:object", "w:sym", "w:tab", "w:ptab", "w:br", "w:footnoteReference", "w:endnoteReference", "w:fldChar", "m:oMath"]);
/** How many things that are no words stand in an element, those in one of them not counted; `living`: less those that wait to go. */
function thingsIn(n: Named, el: number, living = false): number {
  const end = n.t.pair[el] ?? el;
  let count = 0;
  for (let i = el + 1; i < end; i++) {
    const name = n.name[i] ?? "";
    const isThing = THINGS.has(name) && n.name[n.t.parent[i] ?? -1] !== "w:tabs";
    if (isThing) count++;
    if (isThing || (living && (name === "w:del" || name === "w:moveFrom"))) i = Math.max(i, n.t.pair[i] ?? i);
  }
  return count;
}
