// join: what one side did to a Word file both sides come from, put onto the other side's. The lines of the three are
// paired as `compare` pairs them, the core merges their markup (core/onto), and the file given back is read again to
// say what changed in it and what `theirs` has otherwise.
import { putOnto, savePackage, viewOf, type Only, type PartKin, type PlacedMet } from "@agentic-office/service/core";
import { tracksChanges } from "@agentic-office/service/ao";
import type { OpenDocument } from "@agentic-office/contracts";
import { giveWay } from "@agentic-office/contracts/turns";
import type { TurnStamp } from "@agentic-office/types";
import { unknownIds } from "../change-id.ts";
import { changesBetween, laidOut, paired, pairsOf, renamedIn, type Pairs } from "../compare/compare.ts";
import { signatureNotes } from "../kept.ts";
import type { Laid, Layout } from "../layout.ts";
import type { Answer, JoinOptions, Note, Refusal, Refused, Versions, WordChange, WordClash, WordJoined } from "../types.ts";
import { askedIn, type Chosen } from "./asked.ts";
import { lostValue, lostWords, strayWords, type Joined } from "./counted.ts";
import { remarksOf, type RemarkClash } from "./remarks.ts";

const refusal = (code: string, said: string): Refused => ({ ok: false, refused: [{ edit: null, code, said }] });

export async function joinWord({ base, theirs, now }: Versions, options: JoinOptions): Promise<WordJoined | Refused> {
  const { author, prefer = "now", only, date = new Date() } = (options ?? {}) as JoinOptions;
  if (typeof author !== "string" || (author.trim() === "" && options.tracked !== false)) return refusal("author_missing", "`author` is the name that the tracked changes carry.");
  if (!(date instanceof Date) || Number.isNaN(date.getTime())) return refusal("date_unread", "`date` is a Date.");
  if (only !== undefined && !(Array.isArray(only) && only.every((id) => typeof id === "string"))) return refusal("only_unread", "`only` is a list of the ids of changes.");
  const b = await laidOut(base);
  const [t, n] = [await laidOut(theirs), await laidOut(now)];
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
  const said = remarksOf(B, T, N, pairs, pairsOf(B, N), () => pairsOf(T, N), chosen === null ? null : chosen.changes, prefer);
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
    remarks: said.remarks,
  });
  await giveWay();
  if (!made.ok) return refusal("not_joined", `The files could not be made one: ${made.why}. That is a fault of ao.`);
  const file = made.doc === null ? now : savePackage(made.doc);
  await giveWay();
  const last = made.doc === null ? n : await laidOut(file);
  if (!last.ok) return refusal("not_joined", `The file made of the three does not open: ${last.refused.said} That is a fault of ao.`);
  const F = last.layout;
  const same = await paired(N, F);
  await paired(T, F);
  const into = changesBetween(N, F, same);
  await giveWay();
  // What the program that wrote `theirs` did all through it is not there for a person to take back.
  const differs = changesBetween(T, F, pairsOf(T, F), ({ name, was, now }) => did.habit({ name, was: now, now: was }));
  const met = new Set(
    made.clashes.flatMap((m) =>
      m.head !== undefined
        ? [...headLines(B, m.head.base), ...headLines(T, m.head.theirs), ...headLines(N, m.head.now)]
        : [m, ...(m.more ?? []).map((x) => ({ ...m, ...x }))].flatMap((x) => [lineAt(B, x, "base"), lineAt(T, x, "theirs"), lineAt(N, x, "now")].flatMap((l) => l ?? [])),
    ),
  );
  // A line that stands for a comment is one clash with that.
  const talked = said.clashes.filter((c) => ![c.base, c.theirs, c.now].some((r) => r !== null && met.has(r.line)));
  const clashes = [...clashesOf(made.clashes, did.changes, { B, T, N, F }, prefer), ...talkClashes(talked, did.changes, { N, T, F })];
  const named = new Set(did.changes.flatMap((c) => [`b ${c.oldLine ?? ""}`, `t ${c.line ?? ""}`]));
  const own = new Set(B.lines);
  const joined: Joined = { base: B, theirs: T, now: N, file: F, told: (l) => !did.anew || named.has(`${own.has(l) ? "b" : "t"} ${l.line}`), whole: chosen === null, met, talked: talked.flatMap((c) => [c.base, c.theirs, c.now].flatMap((r) => (r === null ? [] : [r.first]))) };
  const wrong = (code: string, words: readonly string[], how: string): Refused => {
    const some = words.slice(0, 5).map((w) => `"${w}"`).join(", ");
    return { ok: false, refused: [{ edit: null, code, said: `The files could not be made one: ${some} would stand in the file ${how}, and no clash says so. That is a fault of ao.`, words }] };
  };
  const lost = lostWords(joined);
  if (lost.length > 0) return wrong("words_lost", lost, "another number of times than the two sides have it");
  const stray = strayWords(joined);
  if (stray.length > 0) return wrong("words_misplaced", stray, "beside other words than `theirs` has it");
  const changed = lostValue(B, T, N, F, { whole: chosen === null, met });
  if (changed !== null) return refusal("value_lost", `The files could not be made one: the field ${changed.name === "" ? changed.id : `"${changed.name}" (${changed.id})`} would hold ${typeof changed.value === "string" ? `"${changed.value}"` : String(changed.value)}, which neither side gave it, and no clash says so. That is a fault of ao.`);
  const notes: Note[] = [
    ...did.notes,
    ...unknownIds(unknown),
    ...(chosen?.apart ?? []).map(([id, with_]): Note => ({ code: "not_alone", line: null, said: `The change ${id} comes and goes with ${listed(with_, "and")}: name ${with_.length > 1 ? "those" : "that"} too.` })),
    ...(made.untracked.length === 0 ? [] : [{ code: "not_tracked", line: null, said: `Word tracks no change of ${listed(made.untracked, "or")}, so \`reject\` leaves what came over of that as it is now.` }]),
    ...(made.doc !== null ? signatureNotes(N.doc, "`now`") : []),
  ];
  return { ok: true, format: "word", file, changes: into.changes, renamed: renamedIn(same), clashes, differs: differs.changes, notes };
}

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
      only: chosen === null ? null : onlyIn(chosen, B, T, scope, t),
    };
    return [kin];
  });
}
const apart = (l: Laid): boolean => l.kind === "opaque" || l.kind === "section_mark";

const onlyIn = (chosen: Chosen, { doc: base }: Layout, { doc: theirs }: Layout, scope: Laid["scope"], there: Laid["scope"] | null): Only => {
  const of = (some: ReadonlySet<Laid>, doc: OpenDocument, as: Laid["scope"] | null): { readonly lines: Set<number>; readonly boxes: Set<number> } => {
    const [lines, boxes] = [new Set<number>(), new Set<number>()];
    for (const l of some) {
      if (l.scope !== as) continue;
      const box = boxAt(doc, l);
      if (box === null) lines.add(l.el);
      else boxes.add(box);
    }
    return { lines, boxes };
  };
  const [b, t] = [of(chosen.base, base, scope), of(chosen.theirs, theirs, there)];
  return { base: b.lines, theirs: t.lines, revisions: chosen.revisions, boxes: { base: b.boxes, theirs: t.boxes } };
};
/** The element of the text box that a line shows; null for any other line. */
function boxAt(doc: OpenDocument, l: Laid): number | null {
  if (l.kind !== "opaque") return null;
  const source = viewOf(doc).stories.find((s) => s.scope === l.scope)?.blocks.find((b) => b.path.join() === l.path.join())?.source;
  return source?.k === "object" && source.piece.inner.length > 0 ? source.piece.el : null;
}

/** The comments on a line and the answers to them. */
const saidOn = (l: Laid | undefined): Answer[] => (l?.comments ?? []).flatMap((c) => [c, ...c.answers]);

/** The clashes over what comments say. */
function talkClashes(met: readonly RemarkClash[], changes: readonly WordChange[], { N, T, F }: { readonly N: Layout; readonly T: Layout; readonly F: Layout }): WordClash[] {
  return met.map((c) => {
    const [r, from] = c.now !== null ? ([c.now, N] as const) : ([c.theirs ?? c.base, T] as const);
    const line = r === null ? undefined : pairsOf(from, F).nowOf.get(r.line);
    const own = line?.comments.flatMap((x) => [x, ...x.answers]).find((x) => x.text === (c.stands === "now" ? c.now : c.theirs)?.text);
    const ids = new Set([c.base, c.theirs].flatMap((x) => (x === null ? [] : [`cmt:${x.id}`])));
    return {
      id: changes.find((x) => x.comment !== undefined && ids.has(x.comment))?.id ?? "",
      part: line?.part ?? null,
      line: line?.line ?? null,
      para: line?.para ?? null,
      base: c.base?.text ?? null,
      theirs: c.theirs?.text ?? null,
      now: c.now?.text ?? null,
      stands: c.stands,
      comment: own?.id ?? null,
      ...(c.wrote.length === 0 ? {} : { comments: c.wrote }),
    };
  });
}

/** The lines of a page head or foot, by the name of its part. */
const headLines = (l: Layout, part: string | null): Laid[] => (part === null ? [] : l.lines.filter((x) => x.partName === part));

const lineAt = (l: Layout, m: PlacedMet, side: "base" | "theirs" | "now"): Laid | undefined => {
  const el = m[side];
  if (el === null) return undefined;
  const scope = m.part.scope[side];
  const own = l.lines.filter((x) => x.scope === scope && x.el >= 0 && x.el <= el);
  const exact = own.find((x) => x.el === el && !apart(x)) ?? own.find((x) => x.el === el);
  if (exact !== undefined) return exact;
  // The line of a cell's paragraph is its row's: the last one that begins at or before it; that of a text box's is the box's.
  const last = own.at(-1);
  const pair = viewOf(l.doc).wdoc.stories.find((s) => s.scope === scope)?.named.t.pair;
  // What waits struck whole has no line.
  return own.find((x) => x.el === last?.el && ((box) => box !== null && box < el && el < (pair?.[box] ?? 0))(boxAt(l.doc, x))) ?? (last !== undefined && el <= (pair?.[last.el] ?? last.el) ? last : undefined);
};
function clashesOf(
  met: readonly PlacedMet[],
  changes: readonly WordChange[],
  { B, T, N, F }: { readonly B: Layout; readonly T: Layout; readonly N: Layout; readonly F: Layout },
  prefer: "now" | "theirs",
): WordClash[] {
  if (met.length === 0) return [];
  const [fromN, fromT] = [pairsOf(N, F), pairsOf(T, F)];
  const out = new Map<string, WordClash>();
  for (const m of met) {
    if (m.head !== undefined) {
      const [b, t, n] = [headLines(B, m.head.base), headLines(T, m.head.theirs), headLines(N, m.head.now)];
      const [first, ...some] = [n, t, b].flatMap((l) => l);
      const line = (prefer === "now" ? n : t).flatMap((l) => (prefer === "now" ? fromN : fromT).nowOf.get(l) ?? [])[0];
      const reads = (l: readonly Laid[]): string | null => (l.length === 0 ? null : l.map((x) => x.text).join("\n"));
      const id = changes.find((c) => [first, ...some].some((l) => l !== undefined && (l.line === c.line || l.line === c.oldLine) && (l.partName === c.partName || l.partName === c.oldPartName)))?.id ?? "";
      out.set(`head ${m.head.base ?? ""} ${m.head.theirs ?? ""} ${m.head.now ?? ""}`, { id, part: first?.part ?? null, line: line?.line ?? null, para: line?.para ?? null, base: reads(b), theirs: reads(t), now: reads(n), stands: prefer });
      continue;
    }
    const [b, t, n] = [lineAt(B, m, "base"), lineAt(T, m, "theirs"), lineAt(N, m, "now")];
    const line = (n === undefined ? undefined : fromN.nowOf.get(n)) ?? (t === undefined ? undefined : fromT.nowOf.get(t));
    const c = changes.find((x) => (t !== undefined && x.line === t.line && x.now !== null) || (b !== undefined && x.oldLine === b.line));
    const id = c?.id ?? "";
    const had = new Set(saidOn(b).map((x) => `${x.author} ${x.text}`));
    const comments = t !== undefined && n !== undefined ? [] : saidOn(t ?? n).filter((x) => !had.has(`${x.author} ${x.text}`)).map((x) => x.text);
    out.set(`${id} ${b?.line ?? ""}`, {
      id,
      part: (line ?? t ?? n ?? b)?.part ?? null,
      line: line?.line ?? null,
      para: line?.para ?? null,
      base: b?.text ?? null,
      theirs: t?.text ?? null,
      now: n?.text ?? null,
      stands: m.stands ?? prefer,
      ...(comments.length === 0 ? {} : { comments }),
    });
  }
  return [...out.values()];
}
