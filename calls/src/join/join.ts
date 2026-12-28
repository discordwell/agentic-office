// join: what one side did to a Word file both sides come from, put onto the other side's. The lines of the three are
// paired as `compare` pairs them, the core merges their markup (core/onto), and the file given back is read again to
// say what changed in it and what `theirs` has otherwise.
import { putOnto, savePackage, type Only, type PartKin, type PlacedMet } from "@agentic-office/service/core";
import { tracksChanges } from "@agentic-office/service/ao";
import { changesBetween, laidOut, pairsOf, type Pairs } from "../compare/compare.ts";
import { isSigned } from "../file.ts";
import type { Laid, Layout } from "../layout.ts";
import type { WordChange, Clash, Joined, JoinOptions, Note, Refusal, Refused, Versions } from "../types.ts";

const refusal = (code: string, said: string): Refused => ({ ok: false, refused: [{ edit: null, code, said }] });

export async function join({ base, theirs, now }: Versions, options: JoinOptions): Promise<Joined | Refused> {
  const { author, prefer = "now", only, date = new Date() } = (options ?? {}) as JoinOptions;
  if (typeof author !== "string" || (author.trim() === "" && options.tracked !== false)) return refusal("author_missing", "`author` is the name that the tracked changes carry.");
  if (!(date instanceof Date) || Number.isNaN(date.getTime())) return refusal("date_unread", "`date` is a Date.");
  if (only !== undefined && !(Array.isArray(only) && only.every((id) => typeof id === "string"))) return refusal("only_unread", "`only` is a list of the ids of changes.");
  const [b, t, n] = [await laidOut(base), await laidOut(theirs), await laidOut(now)];
  const refused: Refusal[] = [["base", b] as const, ["theirs", t] as const, ["now", n] as const].flatMap(([name, x]) => (x.ok ? [] : [{ ...x.refused, said: `\`${name}\`: ${x.refused.said}` }]));
  if (!b.ok || !t.ok || !n.ok) return { ok: false, refused };
  const [B, T, N] = [b.layout, t.layout, n.layout];
  const theirPairs = pairsOf(B, T, namedIn(only ?? []));
  const did = changesBetween(B, T, theirPairs);
  const asked = only === undefined ? null : chosen(did.changes, only);
  if (typeof asked === "string") return refusal("change_unknown", `The two files \`base\` and \`theirs\` have no change ${asked} between them.`);
  const nowPairs = pairsOf(B, N);
  const tracked = options.tracked ?? tracksChanges(N.doc);
  const has = (kind: WordChange["kind"], line: string | null): boolean => asked === null || asked.some((c) => c.kind === kind && c.line === line);
  const parts = partsOf(B, theirPairs, nowPairs, asked, only ?? []);
  const made = putOnto({
    base: B.doc,
    theirs: T.doc,
    now: N.doc,
    parts,
    prefer,
    stamp: tracked ? { author, date: date.toISOString().replace(/\.\d+Z$/u, "Z") } : null,
    habit: did.habit,
    styles: new Map([...did.styles].filter(([name, turns]) => turns.length > 0 && (asked === null || asked.some((c) => c.id === `style:${name}`)))),
    pages: has("pages", null),
  });
  if (!made.ok) return refusal("not_joined", `The files could not be made one: ${made.why}. That is a fault of ao.`);
  const file = made.doc === null ? now : savePackage(made.doc);
  const last = made.doc === null ? n : await laidOut(file);
  if (!last.ok) return refusal("not_joined", `The file made of the three does not open: ${last.refused.said} That is a fault of ao.`);
  const F = last.layout;
  const into = changesBetween(N, F, pairsOf(N, F));
  const differs = changesBetween(T, F, pairsOf(T, F));
  const clashes = clashesOf(made.clashes, did.changes, { B, T, N, F }, prefer);
  const notes: Note[] = [
    ...did.notes,
    ...made.beside.map((m): Note => ({ code: "both_put_in", line: lineIn(F, N, lineAt(N, m, "now")), said: "Both sides put words in at one place of this line, and both stand: those of `now` first." })),
    ...(isSigned(N.doc) && made.doc !== null ? [{ code: "signature_broken", line: null, said: "`now` was signed, and its signature does not hold for the file with these changes." }] : []),
  ];
  return { ok: true, format: "word", file, changes: into.changes, clashes, differs: differs.changes, notes };
}

/** The pairs of lines that ids of changes name: a direct change's id is its line's names in both files. */
function namedIn(ids: readonly string[]): (readonly [string, string])[] {
  return ids.flatMap((id) => {
    const [, x, y] = /^([0-9a-z]{6})\.([0-9a-z]{6})$/u.exec(id) ?? [];
    return x === undefined || y === undefined ? [] : [[x, y] as const, [y, x] as const];
  });
}

/** The changes that `only` names, or the first id that names none. A tracked one is named by its revisions. */
function chosen(changes: readonly WordChange[], only: readonly string[]): WordChange[] | string {
  const out = new Set<WordChange>();
  for (const id of only) {
    const revisions = new Set(id.split("+"));
    const some = changes.filter((c) => c.id === id || c.revisions.some((r) => revisions.has(String(r))));
    if (some.length === 0) return id;
    for (const c of some) out.add(c);
  }
  return [...out];
}

/** The lines of each part of `base` with what they are in the other two. */
function partsOf(B: Layout, theirs: Pairs, now: Pairs, asked: readonly WordChange[] | null, only: readonly string[]): PartKin[] {
  const own = new Set(B.lines);
  const scopes = new Map<Laid["scope"], Laid[]>();
  for (const l of B.lines) scopes.set(l.scope, [...(scopes.get(l.scope) ?? []), l]);
  return [...scopes].flatMap(([scope, lines]): PartKin[] => {
    /** The part of another file that most of this one's lines are in. */
    const there = (p: Pairs): Laid["scope"] | null => {
      const count = new Map<Laid["scope"], number>();
      for (const l of lines) {
        const to = p.nowOf.get(l)?.scope;
        if (to !== undefined) count.set(to, (count.get(to) ?? 0) + 1);
      }
      return [...count].sort((x, y) => y[1] - x[1])[0]?.[0] ?? ([...p.units.keys()].some((l) => l.scope === scope && !own.has(l)) ? scope : null);
    };
    const [t, n] = [there(theirs), there(now)];
    if (t === null || n === null) return [];
    const elements = (p: Pairs, to: Laid["scope"]): Map<number, number> => {
      const out = new Map<number, number>();
      // A paragraph's own line goes before one of an object or a section's end that stands in it.
      for (const l of [...lines].sort((x, y) => Number(apart(x)) - Number(apart(y)))) {
        const x = p.nowOf.get(l);
        if (x !== undefined && x.scope === to && l.el >= 0 && x.el >= 0 && !out.has(l.el)) out.set(l.el, x.el);
      }
      return out;
    };
    const all = (p: Pairs, to: Laid["scope"]): Set<number> => new Set([...p.units.keys()].flatMap((l) => (l.scope === to && l.el >= 0 && !own.has(l) ? [l.el] : [])));
    const kin: PartKin = {
      scope: { base: scope, theirs: t, now: n },
      theirs: elements(theirs, t),
      now: elements(now, n),
      lines: { base: new Set(lines.map((l) => l.el)), theirs: all(theirs, t), now: all(now, n) },
      only: asked === null ? null : onlyIn(asked, only, scope, t, theirs),
    };
    return [kin];
  });
}
const apart = (l: Laid): boolean => l.kind === "opaque" || l.kind === "section_mark";

function onlyIn(asked: readonly WordChange[], only: readonly string[], scope: Laid["scope"], there: Laid["scope"], pairs: Pairs): Only {
  const lines = [...pairs.units.keys()];
  const [base, theirs] = [new Set<number>(), new Set<number>()];
  const revisions = new Set(only.flatMap((id) => (/^\d+(?:\+\d+)*$/u.test(id) ? id.split("+") : [])));
  const old = new Set([...pairs.nowOf.keys()]);
  for (const c of asked) {
    const decided = (c.kind === "accepted" || c.kind === "rejected") && c.now !== null;
    // Of a line with changes that are not asked for, only the revisions named are taken.
    if (decided || (c.revisions.length > 0 && c.kind === "text")) continue;
    for (const l of lines) {
      if (l.line === c.oldLine && l.scope === scope && (old.has(l) || c.kind === "removed" || c.now === null)) base.add(l.el);
      if (l.line === c.line && c.now !== null && l.scope === there) theirs.add(l.el);
    }
  }
  return { base, theirs, revisions };
}

const lineAt = (l: Layout, m: PlacedMet, side: "base" | "theirs" | "now"): Laid | undefined => {
  const el = m[side];
  if (el === null) return undefined;
  const scope = m.part.scope[side];
  const own = l.lines.filter((x) => x.scope === scope && x.el >= 0 && x.el <= el);
  // The line of a cell's paragraph is its row's: the last one that begins at or before it.
  return own.find((x) => x.el === el && !apart(x)) ?? own.find((x) => x.el === el) ?? own.at(-1);
};
/** The name in the file given back of a line of `now`. */
const lineIn = (F: Layout, N: Layout, l: Laid | undefined): string | null => {
  if (l === undefined) return null;
  return pairsOf(N, F).nowOf.get(l)?.line ?? null;
};

function clashesOf(
  met: readonly PlacedMet[],
  changes: readonly WordChange[],
  { B, T, N, F }: { readonly B: Layout; readonly T: Layout; readonly N: Layout; readonly F: Layout },
  prefer: "now" | "theirs",
): Clash[] {
  if (met.length === 0) return [];
  const [fromN, fromT] = [pairsOf(N, F), pairsOf(T, F)];
  const out = new Map<string, Clash>();
  for (const m of met) {
    const [b, t, n] = [lineAt(B, m, "base"), lineAt(T, m, "theirs"), lineAt(N, m, "now")];
    const line = (n === undefined ? undefined : fromN.nowOf.get(n)) ?? (t === undefined ? undefined : fromT.nowOf.get(t));
    const c = changes.find((x) => (t !== undefined && x.line === t.line && x.now !== null) || (b !== undefined && x.oldLine === b.line));
    const id = c?.id ?? "";
    out.set(`${id} ${b?.line ?? ""}`, {
      id,
      part: (line ?? t ?? n ?? b)?.part ?? null,
      line: line?.line ?? null,
      para: line?.para ?? null,
      base: b?.text ?? null,
      theirs: t?.text ?? null,
      now: n?.text ?? null,
      stands: prefer,
    });
  }
  return [...out.values()];
}
