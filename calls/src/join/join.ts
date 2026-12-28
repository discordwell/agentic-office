// join: what one side did to a Word file both sides come from, put onto the other side's. The lines of the three are
// paired as `compare` pairs them, the core merges their markup (core/onto), and the file given back is read again to
// say what changed in it and what `theirs` has otherwise.
import { putOnto, savePackage, viewOf, type Only, type PartKin, type PlacedMet } from "@agentic-office/service/core";
import { tracksChanges } from "@agentic-office/service/ao";
import { giveWay } from "@agentic-office/contracts/turns";
import type { TurnStamp } from "@agentic-office/types";
import { unknownIds } from "../change-id.ts";
import { changesBetween, laidOut, paired, pairsOf, renamedIn, type Pairs } from "../compare/compare.ts";
import { signatureNotes } from "../kept.ts";
import type { Laid, Layout } from "../layout.ts";
import type { JoinOptions, Note, Refusal, Refused, Versions, WordChange, WordClash, WordJoined } from "../types.ts";
import { askedIn, type Chosen } from "./asked.ts";
import { lostWords } from "./counted.ts";
import { remarksOf, type RemarkMet } from "./remarks.ts";

const refusal = (code: string, said: string): Refused => ({ ok: false, refused: [{ edit: null, code, said }] });

export async function joinWord({ base, theirs, now }: Versions, options: JoinOptions): Promise<WordJoined | Refused> {
  const { author, prefer = "now", only, date = new Date() } = (options ?? {}) as JoinOptions;
  if (typeof author !== "string" || (author.trim() === "" && options.tracked !== false)) return refusal("author_missing", "`author` is the name that the tracked changes carry.");
  if (!(date instanceof Date) || Number.isNaN(date.getTime())) return refusal("date_unread", "`date` is a Date.");
  if (only !== undefined && !(Array.isArray(only) && only.every((id) => typeof id === "string"))) return refusal("only_unread", "`only` is a list of the ids of changes.");
  const b = await laidOut(base);
  const [t, n] = [await laidOut(theirs, b), await laidOut(now, b)];
  const refused: Refusal[] = [["base", b] as const, ["theirs", t] as const, ["now", n] as const].flatMap(([name, x]) => (x.ok ? [] : [{ ...x.refused, said: `\`${name}\`: ${x.refused.said}` }]));
  if (!b.ok || !t.ok || !n.ok) return { ok: false, refused };
  const [B, T, N] = [b.layout, t.layout, n.layout];
  // What is paired is kept for the steps after.
  await paired(B, T);
  await paired(B, N);
  const asked = askedIn(B, T, only ?? null);
  const { did, pairs, only: chosen, unknown } = asked;
  const tracked = options.tracked ?? tracksChanges(N.doc);
  await giveWay();
  const parts = partsOf([B, T, N], pairs, pairsOf(B, N), chosen, did.changes);
  await giveWay();
  const { remarks, met } = remarksOf(B, T, N, pairs, pairsOf(B, N), () => pairsOf(T, N), chosen === null ? null : chosen.changes, prefer);
  const made = putOnto({
    base: B.doc,
    theirs: T.doc,
    now: N.doc,
    parts,
    prefer,
    stamp: tracked ? stampOf(author, date) : null,
    habit: did.habit,
    anew: did.anew,
    styles: new Map([...did.styles].filter(([name, turns]) => turns.length > 0 && (chosen === null || chosen.styles.has(name)))),
    pages: chosen === null || chosen.pages,
    heads: chosen === null ? null : chosen.heads,
    remarks,
  });
  await giveWay();
  if (!made.ok) return refusal("not_joined", `The files could not be made one: ${made.why}. That is a fault of ao.`);
  const file = made.doc === null ? now : savePackage(made.doc);
  await giveWay();
  const last = made.doc === null ? n : await laidOut(file, n);
  if (!last.ok) return refusal("not_joined", `The file made of the three does not open: ${last.refused.said} That is a fault of ao.`);
  const F = last.layout;
  const same = await paired(N, F);
  await paired(T, F);
  const into = changesBetween(N, F, same);
  await giveWay();
  // What the program that wrote `theirs` did all through it is not there for a person to take back.
  const differs = changesBetween(T, F, pairsOf(T, F), ({ name, was, now }) => did.habit({ name, was: now, now: was }));
  const clashes = clashesOf(made.clashes, met, did.changes, { B, T, N, F }, prefer);
  const lines = new Set(made.clashes.flatMap((m) => [m, ...(m.more ?? []).map((x) => ({ ...m, ...x }))].flatMap((x) => [...linesAt(B, x, "base"), ...linesAt(T, x, "theirs"), ...linesAt(N, x, "now")])));
  const named = new Set(did.changes.flatMap((c) => [`b ${c.oldLine ?? ""}`, `t ${c.line ?? ""}`]));
  const own = new Set(B.lines);
  const lost = lostWords({ base: B, theirs: T, now: N, file: F, told: (l) => !did.anew || named.has(`${own.has(l) ? "b" : "t"} ${l.line}`), whole: chosen === null, met: lines });
  if (lost.length > 0) {
    const some = lost.slice(0, 5).map((w) => `"${w}"`).join(", ");
    return { ok: false, refused: [{ edit: null, code: "words_lost", said: `The files could not be made one: ${some} would stand in the file another number of times than the two sides have it, and no clash says so. That is a fault of ao.`, words: lost }] };
  }
  const notes: Note[] = [
    ...did.notes,
    ...unknownIds(unknown),
    ...(chosen?.apart ?? []).map(([id, with_]): Note => ({ code: "not_alone", line: null, said: `The change ${id} comes and goes with ${listed(with_, "and")}: name ${with_.length > 1 ? "those" : "that"} too.` })),
    ...(made.untracked.length === 0 ? [] : [{ code: "not_tracked", line: null, said: `Word tracks no change of ${listed(made.untracked, "or")}, so \`reject\` leaves what came over of that as it is now.` }]),
    ...(made.doc !== null ? signatureNotes(N.doc, "`now`") : []),
    ...takenNotes(into.changes, N, pairsOf(N, F)),
  ];
  return { ok: true, format: "word", file, changes: into.changes, renamed: renamedIn(same), clashes, differs: differs.changes, notes };
}

/** The comments that went with a line of `now` that `theirs` took out. */
const takenNotes = (changes: readonly WordChange[], N: Layout, { nowOf }: Pairs): Note[] => {
  const on = new Map(N.lines.flatMap((l) => l.comments.map((c) => [c.id, { c, l }] as const)));
  return changes.flatMap((x): Note[] => {
    const at = x.kind === "uncommented" ? on.get(x.comment ?? "") : undefined;
    if (at === undefined || nowOf.has(at.l)) return [];
    const { author, text, answers } = at.c;
    const more = answers.length === 0 ? "" : ` and the ${answers.length === 1 ? "answer" : `${String(answers.length)} answers`} to it`;
    return [{ code: "comment_taken", line: null, said: `The comment "${text}"${author === "" ? "" : ` by ${author}`}${more} went with the line it stood on, "${at.l.text}", which \`theirs\` took out.` }];
  });
};

/** Whose tracked changes are written, and when. */
export const stampOf = (author: string, date: Date): TurnStamp => ({ author, date: date.toISOString().replace(/\.\d+Z$/u, "Z") });

const listed = (some: readonly string[], last: "and" | "or"): string => (some.length < 2 ? (some[0] ?? "") : `${some.slice(0, -1).join(", ")} ${last} ${some.at(-1) ?? ""}`);

/** The part of the package that a scope is; one all lines of which are taken out has none left to pair it by. */
const partNamed = ({ doc }: Layout, scope: Laid["scope"]): string | undefined => viewOf(doc).wdoc.stories.find((s) => s.scope === scope)?.part;

/** The lines of each part of `base` with what they are in the other two. */
function partsOf([B, T, N]: readonly [Layout, Layout, Layout], theirs: Pairs, now: Pairs, chosen: Chosen | null, changes: readonly WordChange[]): PartKin[] {
  const [gone, came] = [new Set(changes.map((c) => c.oldLine)), new Set(changes.map((c) => c.line))];
  const own = new Set(B.lines);
  const scopes = new Map<Laid["scope"], Laid[]>();
  scopes.set("body", []);
  // A part all lines of which are gone from `base` is there still for what `theirs` has in it.
  for (const scope of new Set(T.lines.map((l) => l.scope))) if (partNamed(B, scope) !== undefined && partNamed(B, scope) === partNamed(T, scope)) scopes.set(scope, []);
  for (const l of B.lines) {
    const some = scopes.get(l.scope) ?? [];
    scopes.set(l.scope, some);
    some.push(l);
  }
  return [...scopes].flatMap(([scope, lines]): PartKin[] => {
    /** The part of another file that most of this one's lines are in. */
    const there = (p: Pairs, other: Layout): Laid["scope"] | null => {
      const count = new Map<Laid["scope"], number>();
      for (const l of lines) {
        const to = p.nowOf.get(l)?.scope;
        if (to !== undefined) count.set(to, (count.get(to) ?? 0) + 1);
      }
      return [...count].sort((x, y) => y[1] - x[1])[0]?.[0] ?? ([...p.units.keys()].some((l) => l.scope === scope && !own.has(l)) || partNamed(other, scope) === partNamed(B, scope) ? scope : null);
    };
    const [t, n] = scope === "body" ? (["body", "body"] as const) : [there(theirs, T), there(now, N)];
    const elements = (p: Pairs, to: Laid["scope"] | null): Map<number, number> => {
      const [out, taken] = [new Map<number, number>(), new Set<number>()];
      // A paragraph's own line goes before one of an object or a section's end that stands in it.
      for (const l of [...lines].sort((x, y) => Number(apart(x)) - Number(apart(y)))) {
        const x = p.nowOf.get(l);
        // A section's end can have gone from one paragraph to another that is there still: that one is itself.
        if (x === undefined || x.scope !== to || l.el < 0 || x.el < 0 || out.has(l.el) || taken.has(x.el)) continue;
        out.set(l.el, x.el);
        taken.add(x.el);
      }
      return out;
    };
    const all = (p: Pairs, of: Layout, to: Laid["scope"] | null): Set<number> => new Set(of.lines.flatMap((l) => (l.scope === to && l.el >= 0 && p.units.has(l) ? [l.el] : [])));
    const kin: PartKin = {
      scope: { base: scope, theirs: t, now: n },
      theirs: elements(theirs, t),
      now: elements(now, n),
      lines: { base: new Set(lines.map((l) => l.el)), theirs: all(theirs, T, t), now: all(now, N, n) },
      touched: {
        base: new Set(lines.flatMap((l) => (gone.has(l.line) ? [l.el] : []))),
        theirs: new Set(T.lines.flatMap((l) => (l.scope === t && l.el >= 0 && came.has(l.line) ? [l.el] : []))),
      },
      only: chosen === null ? null : onlyIn(chosen, scope, t),
    };
    return [kin];
  });
}
const apart = (l: Laid): boolean => l.kind === "opaque" || l.kind === "section_mark";

const onlyIn = (chosen: Chosen, scope: Laid["scope"], there: Laid["scope"] | null): Only => {
  const elements = (some: ReadonlySet<Laid>, of: Laid["scope"] | null): Set<number> => new Set([...some].flatMap((l) => (l.scope === of ? [l.el] : [])));
  return { base: elements(chosen.base, scope), theirs: elements(chosen.theirs, there), revisions: chosen.revisions };
};

const lineAt = (l: Layout, m: PlacedMet, side: "base" | "theirs" | "now"): Laid | undefined => {
  const el = m[side];
  if (el === null) return undefined;
  const scope = m.part.scope[side];
  const own = l.lines.filter((x) => x.scope === scope && x.el >= 0 && x.el <= el);
  // The line of a cell's paragraph is its row's: the last one that begins at or before it.
  return own.find((x) => x.el === el && !apart(x)) ?? own.find((x) => x.el === el) ?? own.at(-1);
};
/** All lines of a place that both changed: of a table its rows too, and the notes that a line of it has marks of. */
const linesAt = (l: Layout, m: PlacedMet, side: "base" | "theirs" | "now"): Laid[] => {
  const at = lineAt(l, m, side);
  if (at === undefined) return [];
  const n = viewOf(l.doc).wdoc.stories.find((s) => s.scope === at.scope)?.named;
  const end = n?.t.pair[at.el] ?? at.el;
  const own = [at, ...l.lines.filter((x) => x !== at && x.scope === at.scope && x.el > at.el && x.el < end)];
  const marks = new Set(own.flatMap((x) => [...x.text.matchAll(/\[\^[^\]]+\]/gu)].map(([mark]) => `${mark}:`)));
  return [...own, ...l.lines.filter((x) => (x.part === "footnotes" || x.part === "endnotes") && [...marks].some((mark) => x.text.startsWith(mark)))];
};
function clashesOf(
  met: readonly PlacedMet[],
  remarked: readonly RemarkMet[],
  changes: readonly WordChange[],
  { B, T, N, F }: { readonly B: Layout; readonly T: Layout; readonly N: Layout; readonly F: Layout },
  prefer: "now" | "theirs",
): WordClash[] {
  if (met.length + remarked.length === 0) return [];
  const [fromN, fromT] = [pairsOf(N, F), pairsOf(T, F)];
  const out = new Map<string, WordClash>();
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
      stands: m.stands ?? prefer,
    });
  }
  const there = F.lines.flatMap((line) => line.comments.map((c) => ({ line, c, all: [c, ...c.answers] })));
  for (const m of remarked) {
    const said = m.side === "theirs" ? (m.theirs ?? "").split("\n") : [];
    const at = there.find(({ all }) => (m.side === "theirs" ? said.every((text) => all.some((a) => a.text.split("\n").includes(text))) : all.some((a) => a.id === `cmt:${m.comment}`)));
    // One on a line that the other took out is why that line stands.
    const [key, own] = at === undefined ? [] : ([...out].find(([, c]) => c.line === at.line.line && (!c.theirs || !c.now)) ?? []);
    if (at !== undefined && key !== undefined && own !== undefined) out.set(key, { ...own, comments: [...new Set([...(own.comments ?? []), ...m.said])] });
    else if (at === undefined || m.base !== null) {
      const { base, theirs, now } = m;
      const id = changes.find((c) => c.comment !== undefined && (c.now === null ? c.was === base?.split("\n")[0] : said.includes(c.now)))?.id ?? "";
      // Where even so none of it is in the file, as with a note whose mark went, that is said.
      const on = at === undefined ? { part: m.line.part, line: null, para: null, stands: m.side === "theirs" ? ("now" as const) : ("theirs" as const) } : { part: at.line.part, line: at.line.line, para: at.line.para, comment: at.c.id, stands: m.stands ?? prefer };
      out.set(`${id} ${m.side} ${m.comment}`, { id, base, theirs, now, ...on });
    }
  }
  return [...out.values()];
}
