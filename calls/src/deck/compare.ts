// The differences between two decks as a caller has them, and, where edits made them, which edit made each.
import { withIds } from "../change-id.ts";
import { paired } from "./align.ts";
import { aspectsOf } from "./aspects.ts";
import { differences, type Difference } from "./differ.ts";
import type { Written } from "./edits.ts";
import type { Laid } from "./lines.ts";
import type { LaidDeck } from "./open.ts";
import type { DeckChange, DeckMasterLine } from "./types.ts";

/** The edits as they were written, and each comment one of them made or changed. */
export interface Asked extends Written {
  readonly remarks: ReadonlyMap<string, number>;
}

/** The differences between two decks, as a caller has them, and those that edits made each with its edit. */
export function changesOf(old: LaidDeck, now: LaidDeck, asked: Asked | null): { readonly changes: DeckChange[]; readonly made: ReadonlySet<number> } {
  const all = differences(old, now);
  const by = asked === null ? all.map(() => []) : editsOf(all, now, asked);
  const at = new Map(now.lines.map((l, k) => [l, k] as const));
  const changes = all.map((d, i): Omit<DeckChange, "id"> => {
      const l = (d.now ?? d.was) as Laid;
      const [was, is] = d.texts ?? [d.was?.text ?? null, d.now?.text ?? null];
      const edit = by[i]?.at(-1);
      return {
        kind: d.kind,
        part: l.part,
        line: l.line,
        ...(d.cellNow === undefined ? {} : { cell: d.cellNow }),
        slide: l.slide,
        slideId: l.slideId,
        shape: l.shape,
        oldLine: d.was?.line ?? null,
        oldSlide: d.was?.slide ?? null,
        oldSlideId: d.was?.slideId ?? null,
        oldShape: d.was?.shape ?? null,
        ...(d.now === null || (d.kind !== "added" && d.kind !== "moved") ? {} : { after: now.lines[(at.get(d.now) ?? 0) - 1]?.line ?? null }),
        was,
        now: is,
        ...(d.what === undefined ? {} : { what: d.what }),
        ...(asked === null ? {} : edit === undefined ? { followed: true as const } : { edit }),
      };
    });
  const drawn = mastersDiffer(old, now, asked);
  return { changes: withIds([...drawn, ...changes]), made: new Set([...by.flat(), ...drawn.flatMap((c) => c.edit ?? [])]) };
}

/** What stands otherwise on many slides, by their masters and layouts; it stands on no slide itself. */
function mastersDiffer(old: LaidDeck, now: LaidDeck, asked: Asked | null): Omit<DeckChange, "id">[] {
  const said = (kind: DeckChange["kind"], was: DeckMasterLine | undefined, is: DeckMasterLine | undefined, texts: readonly [string | null, string | null], edit: number | undefined): Omit<DeckChange, "id"> => ({
    ...{ kind, part: null, line: (is ?? was)?.line ?? null, slide: null, slideId: null, shape: null },
    ...{ oldLine: was?.line ?? null, oldSlide: null, oldSlideId: null, oldShape: null, was: texts[0], now: texts[1] },
    ...(asked === null ? {} : edit === undefined ? { followed: true as const } : { edit }),
  });
  const olds = new Map(old.masters.map((m) => [m.line, m] as const));
  const place = (m: DeckMasterLine): string => aspectsOf({ kind: "box", mark: "" }, m.text).place;
  return [
    ...now.masters.flatMap((m) => {
      const was = olds.get(m.line);
      if (was === undefined) return [said("added", undefined, m, [null, m.text], undefined)];
      return [
        ...(was.words === m.words ? [] : [said("text", was, m, [was.words, m.words], asked?.claims.get(`${m.line}:words`))]),
        ...(place(was) === place(m) ? [] : [said("place", was, m, [place(was), place(m)], asked?.claims.get(`${m.line}:place`))]),
      ];
    }),
    ...old.masters.filter((m) => !now.masters.some((x) => x.line === m.line)).map((m) => said("removed", m, undefined, [m.text, null], asked?.offMasters.get(m.line))),
  ];
}

/** The edit that has the part of the file a difference is of: a cell, a box's words or its place, where a line stands. */
function claimed(d: Difference, { claims, columns }: Asked): number | undefined {
  const line = d.was?.line ?? "";
  if (d.column !== undefined) return columns.find((c) => d.texts?.[1] === `| ${c.values.join(" | ")} |`)?.edit;
  if (d.cell !== undefined) return claims.get(`${d.cell}:cell`);
  const of: Partial<Record<Difference["kind"], readonly string[]>> = { text: ["words", "text"], place: ["place"], moved: ["where"], format: ["picture", "slide", "text", "chart"] };
  return (of[d.kind] ?? []).flatMap((what) => claims.get(`${line}:${what}`) ?? [])[0];
}

/** The edits each difference comes from, in their order. */
function editsOf(all: readonly Difference[], now: LaidDeck, asked: Asked): (readonly number[])[] {
  const written = attributed(now, asked);
  const by = all.map((d): readonly number[] => {
    if (d.remark !== undefined) {
      // A comment goes with its answers, or with its slide, and stands at the slide since its box went.
      const edit = asked.remarks.get(d.remark.id) ?? (d.now === null ? asked.remarks.get(d.remark.thread) : undefined) ?? (d.was === null ? undefined : takenBy(d.was, asked));
      return edit === undefined ? [] : [edit];
    }
    const claim = claimed(d, asked);
    if (claim !== undefined) return [claim];
    // What a box's place or a table's size became by itself is no edit's.
    if (d.kind === "place") return [];
    const own = d.now === null ? undefined : written(d.now);
    if (own !== undefined) return own;
    const before = d.was === null ? undefined : asked.on.get(d.was.line);
    const taken = d.was === null || d.now !== null ? undefined : takenBy(d.was, asked);
    if (before !== undefined || taken !== undefined) return before ?? [taken ?? 0];
    // Words that came to stand on the box's own line, or on lines of theirs, are those of the edit of that box.
    const l = d.now ?? d.was;
    return l === null || d.kind !== "added" || l.kind === "box" || l.kind === "slide" ? [] : (asked.within.get(l.under ?? "")?.slice(-1) ?? []);
  });
  // Of two lines that changed places either is the one that moved: the edit that moved the other made the difference. What
  // is left on the line an edit names, or under it, is that edit's too, where no difference is.
  const idle = [...asked.named].filter(([k]) => !by.some((ks) => ks.includes(k)));
  // A column put in where another went out is the one that was there with other words.
  for (const { edit, values } of asked.columns)
    if (idle.some(([k]) => k === edit)) all.forEach((d, i) => d.cell !== undefined && d.was?.under === asked.named.get(edit)?.under && values.includes(d.texts?.[1] ?? "") && (by[i] = [...(by[i] ?? []), edit]));
  for (const [edit, l] of idle)
    all.forEach((d, i) => {
      if (by[i]?.length !== 0) return;
      const its = d.was ?? d.now;
      const isBeside = asked.moves.has(edit) && d.kind === "moved" && its?.kind === l.kind && (l.kind === "slide" || (its.slideId === l.slideId && its.under === l.under));
      const isOn = [d.was, d.now].some((x) => x !== null && x.slideId === l.slideId && (x.line === l.line || x.under === l.line || (d.what?.startsWith("column ") === true && x.line === l.under)));
      if (isBeside || isOn) by[i] = [edit];
    });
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
