// The changes that edits of a deck made, as compare tells them (../deck-pairs), each with the edit that made it.
import { changesOf as changesBetween, differenceOf, movedOf, notesFor } from "../deck-pairs/compare.ts";
import type { Side } from "../deck-pairs/places.ts";
import { holdsBox, newKind, wordsAt } from "@agentic-office/service/ao/deck";
import { broughtBy, chartLines, Lines, linesBy, losesCells, unsaid, type Said } from "../stands.ts";
import type { Note, Refusal } from "../types.ts";
import { paired } from "./align.ts";
import { between } from "./cells.ts";
import type { Numbered, Written } from "./edits.ts";
import { newMisfits } from "./fits.ts";
import { wordsRead, type Laid } from "./lines.ts";
import type { DeckFile, LaidDeck } from "./open.ts";
import type { DeckChange, DeckComment, DeckMoved } from "./types.ts";

/** The edits as they were written, and each comment one of them made or changed. */
export interface Asked extends Written {
  readonly remarks: ReadonlyMap<string, number>;
}

/** A deck laid out, with its file. */
export interface LaidFile extends LaidDeck {
  readonly file: DeckFile;
}
export function sideWith({ file, lines, layout: { shown, filed: { pieces } } }: LaidFile): Side {
  const bySlide = Map.groupBy(lines, (l) => l.slide);
  return { file, filed: (n) => (shown.slides[n] === undefined ? null : { slide: shown.slides[n], pieces }), lines: (n) => bySlide.get(n + 1) ?? [] };
}

/** What is different between a deck and what edits made of it, what followed, and which of the edits something came of. */
export function changesOf(old: LaidFile, now: LaidFile, asked: Asked): { readonly changes: DeckChange[]; readonly moved: readonly DeckMoved[]; readonly notes: readonly Note[]; readonly made: ReadonlySet<number>; /** The words of these edits that do not stand where each put them. */ readonly lost: (edits: Numbered) => Refusal[] } {
  const d = differenceOf(sideWith(old), sideWith(now));
  const all = changesBetween(d);
  const by = editsOf(all, old, now, asked);
  const changes = all.map((c, i): DeckChange => {
    const edit = by[i]?.at(-1);
    const together = asked.together.get(edit ?? -1);
    return { ...c, ...(edit === undefined ? { followed: true } : { edit }), ...(together === undefined || together.length < 2 ? {} : { edits: together }) };
  });
  // Several edits by words can be of one line.
  const alike = (edits: readonly number[]): number[] => edits.flatMap((k) => asked.together.get(k) ?? [k]);
  const lost = (edits: Numbered): Refusal[] => {
    const told = linesBy(changes, (_, k) => alike(by[k] ?? []), (c) => (c.now === null ? [] : c.now.split("\n").map(wordsRead)));
    // A table's row and a box have their names from their words, and another one after the change.
    const names = new Map(changes.flatMap((c) => (c.oldLine === null || c.line === null ? [] : [[c.oldLine, c.line] as const])));
    const own = (name: string): Lines => new Lines(now.lines.filter((l) => l.line === name || l.under === name).map((l) => wordsRead(l.text)));
    return unsaid(
      edits.map(([edit, e]) => ({
        edit,
        said: losesCells(e, edits) ? [] : broughtBy(e, wordsShown),
        there: "chart" in e ? [chartLines(now.lines.flatMap((l) => l.chart ?? []))] : [...told(edit), ...("line" in e ? [own(names.get(e.line) ?? e.line)] : [])],
      })),
    );
  };
  return { changes, moved: movedOf(d), notes: [...notesFor(d), ...newMisfits(d)], made: new Set(alike(by.flat())), lost };
}

/** What a reader sees of a line that an edit gives: its words, those of a chart by what they are, and nothing of its places and looks. */
function wordsShown(text: string): Said {
  const own = text.trim();
  const any = (words: string): Said => ({ of: "", words: wordsRead(words) });
  // A line that ends at its colon has its words on those under it.
  if (/^(?:#|⚑)/u.test(own) || /^[\p{L} ]+:$/u.test(own)) return any("");
  if (own.startsWith("|")) return any(own);
  const chart = /^(?:(series|label) "(.*?)"(?: \d+)?: ?(.*)|(title|(?:[a-z]+ )*axis title|alt|categories): (.*))$/u.exec(own);
  if (chart !== null) {
    const [, of, name = "", rest = "", key, words = ""] = chart;
    // `none` takes a title off.
    if (/title$/u.test(key ?? "") && /^\s*none\s*$/iu.test(words)) return any("");
    if (of !== undefined) return { of, words: of === "series" ? name : rest };
    return { of: key ?? "", words: key === "categories" ? words.replace(/ · and \d+ more .*$/u, "") : words };
  }
  const head = holdsBox(own) || newKind(own.split(/ · |:/u)[0] ?? "") !== null ? wordsAt(own) : -1;
  return any(head < 0 ? own.replace(/^(?:[•▪–-]|\w{1,3}[.)]) /u, "") : own.slice(head + 2));
}

/** The names of a line in the parts of the file that edits ask for, by what a change is of. */
const CLAIMS: Partial<Record<DeckChange["kind"], readonly string[]>> = {
  text: ["words", "text"],
  place: ["place"],
  moved: ["where"],
  format: ["picture", "slide", "text", "chart"],
};

/** The edit that has the part of the file a change is of: a cell, a column, a box's words or its place, where a line stands. */
function claimed(c: DeckChange, old: LaidDeck, { claims, columns }: Asked): number | undefined {
  const rows = old.lines.filter((l) => l.kind === "row" && l.under === c.oldLine);
  if (c.kind === "added" && c.now?.startsWith("| ") === true) {
    // In a row that comes in the same call the column has nothing, and what it was to have in one that goes went with it.
    const cells = between(c.now).filter((t) => t !== "");
    const isIts = (values: readonly string[]): boolean => cells.length > 0 && cells.reduce((at, t) => (at < 0 ? -1 : values.indexOf(t, at) + 1 || -1), 0) >= 0;
    return (columns.find((x) => c.now === `| ${x.values.join(" | ")} |`) ?? columns.find((x) => isIts(x.values)))?.edit;
  }
  if (c.kind === "removed" && rows.length > 0) {
    const k = (rows[0]?.cells ?? []).findIndex((_, i) => c.was === `| ${rows.map((r) => r.cells?.[i]?.text ?? "").join(" | ")} |`);
    return k < 0 ? undefined : claims.get(`${rows[0]?.cells?.[k]?.cell ?? ""}:cell`);
  }
  if (c.cell !== undefined) {
    const own = old.lines.find((l) => l.line === c.oldLine)?.cells?.filter((x) => x.text === c.was) ?? [];
    return own.flatMap((x) => claims.get(`${x.cell}:cell`) ?? [])[0];
  }
  const own = (CLAIMS[c.kind] ?? []).flatMap((what) => claims.get(`${c.oldLine}:${what}`) ?? [])[0];
  // A look set on a box is told on each of its paragraphs.
  const box = old.lines.find((l) => l.line === c.oldLine)?.under;
  return own ?? (c.kind === "format" && box != null ? claims.get(`${box}:text`) : undefined);
}

/** The edit that asked for a comment, or whose box or slide it went with. */
function remarked(c: DeckChange, old: LaidDeck, now: LaidDeck, { remarks }: Asked): number | undefined {
  const said = (x: DeckComment | DeckComment["answers"][number]): string => `${x.author}: ${x.text.replaceAll("\n", "↵")}${"settled" in x && x.settled ? " (settled)" : ""}`;
  const [side, text] = c.now === null ? [old, c.was] : [now, c.now];
  const all = side.lines.flatMap((l) => (l.comments ?? []).flatMap((x) => [x, ...x.answers].map((r) => ({ text: said(r), edit: remarks.get(r.id) ?? (c.now === null ? remarks.get(x.id) : undefined) }))));
  return all.find((x) => x.text === text && x.edit !== undefined)?.edit;
}

/** The edits each change comes from, in their order. */
function editsOf(all: readonly DeckChange[], old: LaidDeck, now: LaidDeck, asked: Asked): (readonly number[])[] {
  const written = attributed(now, asked);
  const [olds, news] = [old, now].map((s) => new Map(s.lines.map((l) => [l.line, l] as const))) as [Map<string, Laid>, Map<string, Laid>];
  const by = all.map((c): readonly number[] => {
    if (c.part === null) return [];
    const [was, is] = [olds.get(c.oldLine ?? ""), c.kind === "removed" ? undefined : news.get(c.line ?? "")];
    // Several lines of a box that are told together are those of each edit on one of them.
    const together = c.kind === "text" && c.was?.includes("\n") === true ? c.was.split("\n") : [];
    const ons = old.lines.flatMap((l) => (l.slideId === c.oldSlideId && (l.line === c.oldLine || l.under === was?.line || l.under === was?.under) && together.includes(l.text) ? (asked.on.get(l.line) ?? []) : []));
    if (ons.length > 0) return [...new Set(ons)].sort((a, b) => a - b);
    const claim = c.kind === "comment" ? remarked(c, old, now, asked) : claimed(c, old, asked);
    if (claim !== undefined) return [claim];
    if (c.kind === "comment") return [was === undefined ? undefined : takenBy(was, asked)].filter((k) => k !== undefined);
    // What a box's place became by itself is no edit's.
    if (c.kind === "place") return [];
    const own = is === undefined ? undefined : written(is);
    if (own !== undefined) return own;
    const before = was === undefined ? undefined : asked.on.get(was.line);
    const taken = was === undefined || c.kind !== "removed" ? undefined : takenBy(was, asked);
    if (before !== undefined || taken !== undefined) return before ?? [taken ?? 0];
    // Words that came to stand on the box's own line, or on lines of theirs, are those of the edit of that box, and a
    // diagram's words are told together.
    const box = c.kind === "added" ? (is?.kind === "box" ? is.line : is?.under) : c.kind === "text" ? was?.line : undefined;
    // Notes without words have no line of theirs.
    const notes = was === undefined && c.part === "notes" ? old.lines.find((l) => l.kind === "notes" && l.slideId === (c.oldSlideId ?? c.slideId))?.line : undefined;
    if (notes !== undefined) return (asked.within.get(notes) ?? []).slice(-1);
    return box == null ? [] : [...new Set(asked.within.get(box) ?? [])].slice(c.kind === "added" ? -1 : 0);
  });
  // Of two lines that changed places either is the one that moved: the edit that moved the other made the difference. What
  // is left on the line an edit names, or under it, is that edit's too, where no difference is.
  const idle = [...asked.named].filter(([k]) => !by.some((ks) => ks.includes(k)));
  for (const { edit, values } of asked.columns)
    // A column put in where another went out is the one that was there with other words.
    if (idle.some(([k]) => k === edit)) all.forEach((c, i) => c.cell !== undefined && c.now !== null && olds.get(c.oldLine ?? "")?.under === asked.named.get(edit)?.under && values.includes(c.now) && (by[i] = [...(by[i] ?? []), edit]));
  for (const [edit, l] of idle)
    all.forEach((c, i) => {
      if (by[i]?.length !== 0) return;
      const [was, is] = [olds.get(c.oldLine ?? ""), news.get(c.line ?? "")];
      const its = was ?? is;
      const isBeside = asked.moves.has(edit) && c.kind === "moved" && its?.kind === l.kind && (l.kind === "slide" || (its.slideId === l.slideId && its.under === l.under));
      const isOn = [was, is].some((x) => x !== undefined && x.slideId === l.slideId && (x.line === l.line || x.under === l.line || (c.kind !== "place" && x.line === l.under)));
      if (isBeside || isOn) by[i] = [edit];
    });
  // What stands on many slides has no line: each is told where it stands, in the order of the edits that asked for it.
  for (const { edit, kind, said } of asked.onMasters) {
    const i = all.findIndex((c, k) => c.part === null && c.kind === kind && by[k]?.length === 0 && (c.was ?? c.what ?? "").includes(said));
    if (i >= 0) by[i] = [edit];
  }
  return by;
}

/** The edit that took a line out: the one that names it, one like it beside it, or what it stands under. */
function takenBy(l: Laid, { gone, named }: Written): number | undefined {
  const like = [...gone].find(([w]) => w.under === l.under && w.text === l.text && w.slideId === l.slideId);
  const holder = [...named].find(([, n]) => n.line === l.under && n.slideId === l.slideId);
  return gone.get(l) ?? like?.[1] ?? holder?.[0];
}

/** What of a line stays when a save lays it out anew: its words, without its names and places. */
const words = (text: string): string => text.replace(/\{[a-z0-9]+\} ?/gu, "").replace(/ · x \S+ y \S+ w \S+ h \S+/u, "").replace(/^# slide \d+/u, "# slide").trim();

/** The edits each line of the file given back comes from: the files written, in their order, are its slides. */
function attributed(now: LaidDeck, asked: Written): (l: Laid) => readonly number[] | undefined {
  const out = new Map<Laid, readonly number[]>();
  const files = [...asked.from.keys()].filter((f) => f.startsWith("slides/")).sort();
  const slides = [...Map.groupBy(now.lines, (l) => l.slide).values()];
  files.forEach((f, i) => {
    const [from, own] = [asked.from.get(f) ?? [], slides[i] ?? []];
    if (from.every((ks) => ks.length === 0)) return;
    const texts = (asked.files.get(f) ?? "").replace(/\n$/u, "").split("\n").map(words);
    paired(texts, own.map((l) => words(l.text))).forEach((k, j) => {
      const [edits, l] = [k === null ? undefined : from[k], own[j]];
      if (edits !== undefined && edits.length > 0 && l !== undefined) out.set(l, edits);
    });
  });
  return (l) => out.get(l);
}
