// join: what one side did to a Word file both sides come from, put onto the other side's. The lines of the three are
// paired as `compare` pairs them, the core merges their markup (core/onto), and the file given back is read again to
// say what changed in it and what `theirs` has otherwise.
import { brokenMarks, putOnto, savePackage, viewOf, withoutRemarks, wordRecorded, type Only, type PartKin, type PlacedMet } from "@agentic-office/service/core";
import { tracksChanges } from "@agentic-office/service/ao";
import type { OpenDocument } from "@agentic-office/contracts";
import { giveWay, inTurns } from "@agentic-office/contracts/turns";
import type { TurnStamp } from "@agentic-office/types";
import { unknownIds } from "../change-id.ts";
import { changesBetween, laidOut, paired, pairsOf, renamedIn, type Pairs } from "../compare/compare.ts";
import { signatureNotes } from "../kept.ts";
import type { Laid, Layout } from "../layout.ts";
import type {
  Comment,
  JoinOptions,
  Note,
  Refusal,
  Refused,
  Versions,
  WordChange,
  WordClash,
  WordJoined,
} from "../types.ts";
import { askedIn, type Chosen } from "./asked.ts";
import { lostValue, lostWords, strayWords, type Joined } from "./counted.ts";
import { inMargins, marginNote, remarksOf, type RemarkMet } from "./remarks.ts";
import { signAlone } from "./signs.ts";

const refusal = (code: string, said: string): Refused => ({ ok: false, refused: [{ edit: null, code, said }] });

export async function joinWord({ base, theirs, now }: Versions, options: JoinOptions): Promise<WordJoined | Refused> {
  const { author, prefer = "now", only, now: day = new Date() } = (options ?? {}) as JoinOptions;
  if (typeof author !== "string" || (author.trim() === "" && options.tracked !== false)) return refusal("author_missing", "`author` is the name that the tracked changes carry.");
  const b = await laidOut(base);
  const [t, n] = [await laidOut(theirs), await laidOut(now)];
  const refused: Refusal[] = [["base", b] as const, ["theirs", t] as const, ["now", n] as const].flatMap(([name, x]) => (x.ok ? [] : [{ ...x.refused, said: `\`${name}\`: ${x.refused.said}` }]));
  if (!b.ok || !t.ok || !n.ok) return { ok: false, refused };
  const [B, given, N] = [b.layout, t.layout, n.layout];
  const alone = signAlone(B, given);
  if (alone !== null) return refusal("marks_broken", alone);
  // Word has no comment in a head or a foot, and LibreOffice does not open a file with one: what `theirs` put there stays out.
  const margins = inMargins(B, given);
  const T = margins.length === 0 ? given : await without(given, margins);
  if (T === null) return refusal("not_joined", "The comments that `theirs` has in a header or a footer could not be left out. That is a fault of ao.");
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
  const made = await inTurns(putOnto({
    base: B.doc,
    theirs: T.doc,
    now: N.doc,
    parts,
    prefer,
    stamp: tracked ? stampOf(author, day) : null,
    habit: did.habit,
    anew: did.anew,
    styles: new Map([...did.styles].filter(([name, turns]) => turns.length > 0 && (chosen === null || chosen.styles.has(name)))),
    pages: chosen === null || chosen.pages,
    heads: chosen === null ? null : chosen.heads,
    remarks,
  }));
  await giveWay();
  if (!made.ok) return refusal("not_joined", `The files could not be made one: ${made.why}. That is a fault of ao.`);
  const file = made.doc === null ? now : savePackage(wordRecorded(made.doc));
  await giveWay();
  const last = made.doc === null ? n : await laidOut(file);
  if (!last.ok) return refusal("not_joined", `The file made of the three does not open: ${last.refused.said} That is a fault of ao.`);
  const F = last.layout;
  const same = await paired(N, F);
  await paired(T, F);
  const into = changesBetween(N, F, same);
  await giveWay();
  // What the program that wrote `theirs` did all through it is not there for a person to take back.
  const differs = changesBetween(given, F, T === given ? pairsOf(T, F) : await paired(given, F), ({ name, was, now }) => did.habit({ name, was: now, now: was }));
  const shown = new Set(made.clashes.flatMap((m) => ([[B, "base"], [T, "theirs"], [N, "now"]] as const).flatMap(([l, side]) => linesShown(l, m, side))));
  const lines = new Set(
    made.clashes.flatMap((m) =>
      m.head !== undefined
        ? [...headLines(B, m.head.base), ...headLines(T, m.head.theirs), ...headLines(N, m.head.now)]
        : [m, ...(m.more ?? []).map((x) => ({ ...m, ...x }))].flatMap((x) => [...linesAt(B, x, "base"), ...linesAt(T, x, "theirs"), ...linesAt(N, x, "now")]),
    ),
  );
  const clashes = clashesOf(made.clashes, met, did.changes, { B, T, N, F }, prefer);
  const taken = takenIn(into.changes, N, pairsOf(N, F));
  const named = new Set(did.changes.flatMap((c) => [`b ${c.oldLine ?? ""}`, `t ${c.line ?? ""}`]));
  const own = new Set(B.lines);
  const joined: Joined = { base: B, theirs: T, now: N, file: F, told: (l) => !did.anew || named.has(`${own.has(l) ? "b" : "t"} ${l.line}`), tracked, whole: chosen === null, met: lines, shown, talked: [...talkedIn(clashes, met), ...taken.flatMap(({ c }) => [c, ...c.answers].map((x) => x.text))] };
  const wrong = (code: string, words: readonly string[], how: string): Refused => {
    const some = words.slice(0, 5).map((w) => `"${w}"`).join(", ");
    return { ok: false, refused: [{ edit: null, code, said: `The files could not be made one: ${some} would stand in the file ${how}, and no clash says so. That is a fault of ao.`, words }] };
  };
  const lost = lostWords(joined);
  if (lost.length > 0) return wrong("words_lost", lost, "another number of times than the two sides have it");
  const stray = strayWords(joined);
  if (stray.length > 0) return wrong("words_misplaced", stray, "beside other words than `theirs` has it");
  const changed = lostValue(B, T, N, F, { whole: chosen === null, met: lines });
  if (changed !== null) return refusal("value_lost", `The files could not be made one: the field ${changed.name === "" ? changed.id : `"${changed.name}" (${changed.id})`} would hold ${typeof changed.value === "string" ? `"${changed.value}"` : String(changed.value)}, which neither side gave it, and no clash says so. That is a fault of ao.`);
  // Half a mark that one of the files came with is nobody's fault here.
  const marks = made.doc === null ? [] : brokenMarks(F.doc);
  const known = new Set(marks.length === 0 ? [] : [N, T].flatMap((l) => brokenMarks(l.doc).map((b) => b.key)));
  const broken = marks.flatMap((b) => (known.has(b.key) ? [] : [b.said]));
  if (broken.length > 0) return refusal("marks_broken", `The files could not be made one: ${listed(broken.slice(0, 3), "and")} would lose the place in the text. That is a fault of ao.`);
  const notes: Note[] = [
    ...did.notes,
    ...unknownIds(unknown),
    ...(chosen?.apart ?? []).map(([id, with_]): Note => ({ code: "not_alone", line: null, said: `The change ${id} comes and goes with ${listed(with_, "and")}: name ${with_.length > 1 ? "those" : "that"} too.` })),
    ...(made.untracked.length === 0 ? [] : [{ code: "not_tracked", line: null, said: `Word tracks no change of ${listed(made.untracked, "or")}, so \`reject\` leaves what came over of that as it is now.` }]),
    ...(made.doc !== null ? signatureNotes(N.doc, "`now`") : []),
    ...taken.map(takenNote),
    ...margins.map(marginNote),
  ];
  return { ok: true, format: "word", file, changes: into.changes, renamed: renamedIn(same), clashes, differs: differs.changes, notes };
}

/** A file without some of its comments. */
async function without({ doc }: Layout, comments: readonly Comment[]): Promise<Layout | null> {
  const made = withoutRemarks(doc, new Set(comments.map((c) => c.id.replace(/^cmt:/u, ""))));
  const laid = typeof made === "string" ? null : await laidOut(savePackage(made));
  return laid?.ok === true ? laid.layout : null;
}

interface OnLine {
  readonly c: Laid["comments"][number];
  readonly l: Laid;
}
/** The comments that went with a line of `now` that `theirs` took out. */
const takenIn = (changes: readonly WordChange[], N: Layout, { nowOf }: Pairs): OnLine[] => {
  const on = new Map(N.lines.flatMap((l) => l.comments.map((c) => [c.id, { c, l }] as const)));
  return changes.flatMap((x) => {
    const at = x.kind === "uncommented" ? on.get(x.comment ?? "") : undefined;
    return at === undefined || nowOf.has(at.l) ? [] : [at];
  });
};
const takenNote = ({ c: { author, text, answers }, l }: OnLine): Note => {
  const more = answers.length === 0 ? "" : ` and the ${answers.length === 1 ? "answer" : `${String(answers.length)} answers`} to it`;
  return { code: "comment_taken", line: null, said: `The comment "${text}"${author === "" ? "" : ` by ${author}`}${more} went with the line it stood on, "${l.text}", which \`theirs\` took out.` };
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

/** What the comments say that are in a clash; one that new words keep is there with all that was said before. */
function talkedIn(clashes: readonly WordClash[], remarked: readonly RemarkMet[]): string[] {
  const words = (x: { readonly base: string | null; readonly theirs: string | null; readonly now: string | null }): string[] => [x.base, x.theirs, x.now].flatMap((text) => text ?? []);
  const said = new Set(clashes.flatMap((c) => c.comments ?? []));
  return [...said, ...clashes.flatMap((c) => (c.comment === undefined ? [] : words(c))), ...remarked.flatMap((m) => (m.said.some((text) => said.has(text)) ? words(m) : []))];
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
/** The lines that a clash tells of a file: all that a side has there, where one was parted or several were made one. */
const linesShown = (l: Layout, m: PlacedMet, side: "base" | "theirs" | "now"): Laid[] =>
  m.head !== undefined ? headLines(l, m.head[side]) : [...new Set([m, ...(m.more ?? []).map((x) => ({ ...m, ...x }))].flatMap((x) => lineAt(l, x, side) ?? []))];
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
    const reads = (l: Layout, side: "base" | "theirs" | "now"): string | null => {
      const lines = linesShown(l, m, side);
      return lines.length === 0 ? null : lines.map((x) => x.text).join("\n");
    };
    out.set(`${id} ${b?.line ?? ""}`, {
      id,
      part: (line ?? t ?? n ?? b)?.part ?? null,
      line: line?.line ?? null,
      para: line?.para ?? null,
      base: reads(B, "base"),
      theirs: reads(T, "theirs"),
      now: reads(N, "now"),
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
      out.set(`${id} ${m.side} ${m.comment}`, { id, base, theirs, now, ...on, ...(m.said.length === 0 ? {} : { comments: m.said }) });
    }
  }
  return [...out.values()];
}
