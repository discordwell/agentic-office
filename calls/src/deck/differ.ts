// What is different between two decks, line by line, each difference once: words, places and looks, each by itself, and
// lines that came, went or moved. Slides are paired by their ids in the file and boxes by theirs, which stay when a deck
// is changed and saved; what stands under a box by its words, in its order.
import { aspectsOf, factsSaid, kindIn, readIn, without } from "./aspects.ts";
import { inOrder, paired } from "./align.ts";
import type { Laid } from "./lines.ts";
import { looksOf } from "./looks.ts";
import type { LaidDeck } from "./open.ts";
import { movedPairs, tablesDiffer } from "./tables.ts";
import type { DeckChange } from "./types.ts";

/** A difference, with the line on each side it is on. */
export interface Difference {
  readonly kind: DeckChange["kind"];
  readonly was: Laid | null;
  readonly now: Laid | null;
  /** What each side says of it, where that is not the whole line. */
  readonly texts?: readonly [string | null, string | null];
  readonly what?: string;
  /** Of a table's cell: its name on each side; of a column that went, that of its first cell. */
  readonly cell?: string;
  readonly cellNow?: string;
  /** Of a column that came: its place, from 0. */
  readonly column?: number;
  /** Of a comment or an answer: its id, and that of the comment it stands under. */
  readonly remark?: { readonly id: string; readonly thread: string };
}

/** What is different between the comments of two decks, which are told apart by their ids. */
function commentsDiffer(old: LaidDeck, now: LaidDeck): Difference[] {
  const all = ({ lines }: LaidDeck) =>
    new Map(lines.flatMap((on) => (on.comments ?? []).flatMap((c) => [{ id: c.id, text: c.text, settled: c.settled }, ...c.answers.map((a) => ({ id: a.id, text: a.text, settled: null }))].map((x) => [x.id, { ...x, on, thread: c.id }] as const))));
  const [olds, news] = [all(old), all(now)];
  const out: Difference[] = [];
  for (const [id, is] of news) {
    const was = olds.get(id);
    const tell = (what?: string): void => void out.push({ kind: "comment", was: was?.on ?? null, now: is.on, texts: [was?.text ?? null, is.text], ...(what === undefined ? {} : { what }), remark: { id, thread: is.thread } });
    if (was === undefined) tell();
    else {
      if (was.text !== is.text) tell();
      if (was.settled !== is.settled) tell(is.settled ? "settled" : "opened again");
      if (is.settled !== null && (was.on.slideId !== is.on.slideId || was.on.shape !== is.on.shape)) tell(is.on.kind === "slide" ? "on the slide now" : `on ${is.on.line} now`);
    }
  }
  for (const [id, was] of olds) if (!news.has(id)) out.push({ kind: "comment", was: was.on, now: null, texts: [was.text, null], remark: { id, thread: was.thread } });
  return out;
}

/** Lines that each say one thing of a chart, by what they say; a series of a new name for the one at its place whose name is gone. */
function byKey(was: readonly string[], now: readonly string[]): (number | null)[] {
  const series = (keys: readonly string[], others: readonly string[]): number[] => keys.flatMap((k, i) => (k.startsWith(':series "') && !others.includes(k) ? [i] : []));
  const [gone, came] = [series(was, now), series(now, was)];
  return now.map((k, j) => {
    const i = was.indexOf(k);
    return i >= 0 ? i : (gone[came.indexOf(j)] ?? null);
  });
}

/** A box's words as the one paragraph they are, before what stands under it. */
const asParagraph = (box: Laid, lines: readonly Laid[]): readonly Laid[] =>
  box.words === null || box.words === "" ? lines : [{ ...box, kind: "paragraph", under: box.line, text: aspectsOf(box, box.text).words ?? "", mark: "" }, ...lines];

/** Whether a box is elsewhere by as much as its group. */
const isAlong = (was: Laid, is: Laid, dx: number, dy: number): boolean => {
  const near = (x = 0, y = 0): boolean => Math.abs(x - y) < 0.1;
  const [a, b] = [was.box, is.box];
  return a !== null && b !== null && near(a[0] + dx, b[0]) && near(a[1] + dy, b[1]) && near(a[2], b[2]) && near(a[3], b[3]);
};

/** A line that shows a reader nothing: an alt text, a chart's title or notes without words. */
const isBlank = (l: Laid): boolean => (l.kind === "alt" || l.kind === "chart" || l.kind === "notes") && /:\s*$/u.test(l.text);

/** Each line's text with the {name} of another line or a cell in it as that one's place, which stays when names do not. */
function placedText({ lines }: LaidDeck): (l: Laid) => string {
  const at = new Map<string, string>();
  const rows = new Map<string, number>();
  for (const l of lines) {
    if (l.kind === "box") at.set(l.line, `#${l.shape}`);
    if (l.kind !== "row") continue;
    const r = rows.get(l.under ?? "") ?? 0;
    rows.set(l.under ?? "", r + 1);
    l.cells?.forEach((c, k) => at.set(c.cell, `#${r}.${k}`));
  }
  return (l) => (l.text.includes("{") ? l.text.replace(/\{([a-z0-9]+)\}/gu, (all, name: string) => at.get(name) ?? all) : l.text);
}

/** What a box's line says of all its paragraphs together, or a table's of all its cells, which changes with any of them. */
const OF_ALL: readonly RegExp[] = [/^text \d/u, /^words /u, /^(?:\w[\w ]* )?fonts? /iu, /^languages? /u, /^letter spacing /u, /^line /u, /pt (?:before|after)$/u, /^(?:centered|left-aligned|right-aligned|justified)$/u, /pt under its placeholder/u, /^cell (?:fills|text) /u, /^lines /u];
const isOfAll = (f: string): boolean => OF_ALL.some((is) => is.test(f));
const inchesOf = (facts: readonly string[]): string[] => (/^widths (.*) in$/u.exec(facts.find((f) => f.startsWith("widths ")) ?? "")?.[1] ?? "").split(", ");

export function differences(old: LaidDeck, now: LaidDeck): Difference[] {
  const [oldLook, nowLook] = [looksOf(old.layout, old.lines), looksOf(now.layout, now.lines)];
  const [oldText, nowText] = [placedText(old), placedText(now)];
  const out: Difference[] = [];

  /** What a line says otherwise by itself; `inner`: what is different under it, which is not told again. */
  const own = (was: Laid, is: Laid, inner: readonly Difference[] = []): Difference[] => {
    const [a, b] = [aspectsOf(was, oldText(was)), aspectsOf(is, nowText(is))];
    const [x, y] = [aspectsOf(was, was.text), aspectsOf(is, is.text)];
    const isPlace = a.place !== b.place;
    const isWords = readIn(a) !== readIn(b);
    const columns = inner.filter((d) => d.what?.startsWith("column ") === true);
    const isTold = (f: string): boolean => {
      if (isOfAll(f)) return inner.some((d) => d.kind !== "format" || d.cell !== undefined);
      if (!f.startsWith("widths ") || columns.length === 0) return false;
      // The widths of the columns that stay are as they were, but for those that came and went.
      const [p, q] = [inchesOf(a.facts), inchesOf(b.facts)];
      return p.length > q.length ? q.every((w) => p.includes(w)) : p.every((w) => q.includes(w));
    };
    const facts = [a, b].map((s) => s.facts.filter((f) => !isTold(f))) as [string[], string[]];
    const said = [kindIn(a) === kindIn(b) || kindIn(a).startsWith("#") ? null : `${kindIn(x)} → ${kindIn(y)}`, factsSaid(facts[0], facts[1])].filter((t) => t !== null).join(", ");
    const isLook = said !== "" || (!isWords && (a.words !== b.words || a.label !== b.label || oldLook.of(was) !== nowLook.of(is)));
    const isShown = kindIn(a) === kindIn(b) && a.label !== b.label && said === "" && was.kind === "box" && oldLook.of(was) === nowLook.of(is) && a.words === b.words;
    const texts = (parts: Parameters<typeof without>[1]): Pick<Difference, "texts"> => (was.kind === "box" ? { texts: [without(x, parts), without(y, parts)] } : {});
    return [
      ...(isWords ? [{ kind: "text" as const, was, now: is, ...texts({ place: isPlace, facts: said !== "" }) }] : []),
      ...(isPlace ? [{ kind: "place" as const, was, now: is, texts: [x.place, y.place] as const }] : []),
      // A chart's title and its points, and how many rows a table has, stand on lines of their own.
      ...(isLook && !isShown ? [{ kind: "format" as const, was, now: is, ...texts({ place: isPlace, words: isWords }), ...(said === "" ? {} : { what: said }) }] : []),
    ];
  };

  const under = (lines: readonly Laid[], l: Laid): readonly Laid[] => lines.filter((x) => x.under === l.line);
  /** Paragraphs under a pair of boxes, or in a slide's notes. */
  const paragraphs = (x: readonly Laid[], y: readonly Laid[]): Difference[] => {
    // A number before a paragraph's words is its place in the list, not its own.
    const text = (l: Laid): string => l.text.slice(l.mark.length);
    const { at, moved } = movedPairs(x.map(text), y.map(text));
    return [
      ...y.flatMap((l, k): Difference[] => {
        const i = at[k];
        const was = i == null ? undefined : x[i];
        if (was === undefined) return [{ kind: "added", was: null, now: l }];
        return [...(moved.has(k) ? [{ kind: "moved" as const, was, now: l }] : []), ...own(was, l)];
      }),
      ...x.flatMap((l, i): Difference[] => (at.includes(i) ? [] : [{ kind: "removed", was: l, now: null }])),
    ];
  };
  /** A chart's lines, and the texts for people who do not see a box. */
  const named = (x: readonly Laid[], y: readonly Laid[]): Difference[] => {
    const key = (l: Laid): string => l.line.slice(l.line.indexOf(":"));
    const at = byKey(x.map(key), y.map(key));
    const known = at.flatMap((i, k) => (i === null ? [] : [[i, k] as const]));
    const stays = new Set([...inOrder(known.map(([i]) => i))].map((n) => known[n]?.[1]));
    return [
      ...y.flatMap((l, k): Difference[] => {
        const i = at[k];
        const was = i == null ? undefined : x[i];
        if (was === undefined) return isBlank(l) ? [] : [{ kind: "added", was: null, now: l }];
        return [...(stays.has(k) ? [] : [{ kind: "moved" as const, was, now: l }]), ...(was.text === l.text ? [] : [{ kind: "text" as const, was, now: l }])];
      }),
      ...x.flatMap((l, i): Difference[] => (at.includes(i) || isBlank(l) ? [] : [{ kind: "removed", was: l, now: null }])),
    ];
  };

  /** Boxes gone from a slide, which may stand on another now. */
  const gone: Laid[] = [];
  const came: Laid[] = [];
  /** What is different under a pair of boxes, but for the boxes in a group. */
  const inside = (was: Laid, l: Laid, u: readonly Laid[], v: readonly Laid[]): Difference[] => {
    const of = (ls: readonly Laid[], kind: Laid["kind"]): Laid[] => ls.filter((p) => p.kind === kind);
    const rows = [of(u, "row"), of(v, "row")] as const;
    const cells = rows[0].length + rows[1].length === 0 ? [] : tablesDiffer({ table: was, rows: rows[0], look: oldLook.of, cellLooks: oldLook.cells }, { table: l, rows: rows[1], look: nowLook.of, cellLooks: nowLook.cells });
    // A box of one paragraph has its words on its own line, and one of several on lines of theirs: both are its
    // paragraphs. Its own line shows no bullet, and none of the empty ones that are left when its last words go.
    const [p, q] = [of(u, "paragraph"), of(v, "paragraph")];
    const isParted = p.length > 0 !== q.length > 0;
    const asLines = (box: Laid, ls: readonly Laid[]): Laid[] => (ls.length > 0 ? ls : asParagraph(box, [])).filter((x) => x.text.trim() !== "").map((x) => ({ ...x, text: x.text.slice(x.mark.length), mark: "" }));
    const lines = isParted ? paragraphs(asLines(was, p), asLines(l, q)) : paragraphs(p, q);
    const isNamed = (x: Laid): boolean => x.kind === "chart" || x.kind === "alt";
    return [...cells, ...lines, ...named(u.filter(isNamed), v.filter(isNamed))];
  };
  const boxes = (a: readonly Laid[], b: readonly Laid[], x: readonly Laid[], y: readonly Laid[]): Difference[] => {
    const left = new Set(x);
    const pairs = y.flatMap((l): (readonly [Laid, Laid])[] => {
      const was = [...left].find((w) => w.shape === l.shape);
      if (was === undefined) return came.push(l), [];
      left.delete(was);
      return [[was, l]];
    });
    gone.push(...left);
    const stays = inOrder(pairs.map(([was]) => x.indexOf(was)));
    return pairs.flatMap(([was, l], k): Difference[] => {
      const [u, v] = [under(a, was), under(b, l)];
      const inner = inside(was, l, u, v);
      const isParted = u.some((p) => p.kind === "paragraph") !== v.some((p) => p.kind === "paragraph");
      // The words of a box that has lines of paragraphs on one side alone are told as these.
      const mine = own(was, l, inner).filter((d) => !(isParted && d.kind === "text"));
      const [dx, dy] = [(l.box?.[0] ?? 0) - (was.box?.[0] ?? 0), (l.box?.[1] ?? 0) - (was.box?.[1] ?? 0)];
      // A group that went elsewhere took its boxes along, which is told by its own line.
      const members = boxes(a, b, u.filter((m) => m.kind === "box"), v.filter((m) => m.kind === "box")).filter((d) => d.kind !== "place" || (dx === 0 && dy === 0) || d.was === null || d.now === null || !isAlong(d.was, d.now, dx, dy));
      return [...(stays.has(k) ? [] : [{ kind: "moved" as const, was, now: l }]), ...mine, ...inner, ...members];
    });
  };

  const [olds, news] = [old, now].map(({ lines }) => Map.groupBy(lines, (l) => l.slideId)) as [Map<number, Laid[]>, Map<number, Laid[]>];
  const [oldIds, nowIds] = [[...olds.keys()], [...news.keys()]];
  const shared = nowIds.filter((id) => olds.has(id));
  const steady = inOrder(shared.map((id) => oldIds.indexOf(id)));
  const top = (ls: readonly Laid[]): Laid[] => ls.filter((l) => l.kind === "box" && l.under === null);
  const whole = (kind: "added" | "removed", ls: readonly Laid[]): void => {
    for (const l of ls) if (!isBlank(l)) out.push(kind === "added" ? { kind, was: null, now: l } : { kind, was: l, now: null });
  };
  // A slide read once for both decks (read-once.ts) has every part it is drawn from in the same bytes.
  const [oldSlides, nowSlides] = [old, now].map((s) => new Map(s.layout.filed.deck.slides.map((x) => [x.key as number, x] as const))) as [Map<number, unknown>, Map<number, unknown>];
  const isSame = (id: number, a: readonly Laid[], b: readonly Laid[]): boolean => oldSlides.get(id) === nowSlides.get(id) && a.length === b.length && a.every((l, k) => l.kind === "slide" || l.text === b[k]?.text);
  const elsewhere = (was: Laid, l: Laid): Difference => ({ kind: "moved", was, now: l, what: `slide ${was.slide} → slide ${l.slide}` });
  for (const id of nowIds) {
    const [a, b] = [olds.get(id), news.get(id) ?? []];
    if (a === undefined) {
      whole("added", b);
      continue;
    }
    const [head, is] = [a, b].map((ls) => ls.find((l) => l.kind === "slide"));
    if (head !== undefined && is !== undefined) out.push(...(steady.has(shared.indexOf(id)) ? [] : [elsewhere(head, is)]), ...own(head, is));
    if (isSame(id, a, b)) continue;
    out.push(...boxes(a, b, top(a), top(b)));
    const notes = (ls: readonly Laid[]): Laid[] => ls.filter((l) => l.part === "notes" && l.kind === "paragraph");
    out.push(...paragraphs(notes(a), notes(b)));
  }
  for (const id of oldIds) if (!news.has(id)) whole("removed", olds.get(id) ?? []);
  // A box that went from one slide and stands on another as it was is one that moved.
  const content = (side: LaidDeck, l: Laid): string => [l, ...side.lines.filter((x) => x.under === l.line)].map((x) => x.text).join("\n");
  for (const l of came) {
    const [was] = gone.splice(Math.max(0, gone.findIndex((w) => content(old, w) === content(now, l))), gone.some((w) => content(old, w) === content(now, l)) ? 1 : 0);
    if (was !== undefined) out.push(elsewhere(was, l));
    else whole("added", [l, ...within(now.lines, l)]);
  }
  for (const w of gone) whole("removed", [w, ...within(old.lines, w)]);
  return inDeck([...out, ...commentsDiffer(old, now)], old, now);
}

/** Every line under a box, however far in. */
const within = (lines: readonly Laid[], l: Laid): Laid[] => lines.filter((x) => x.under === l.line).flatMap((x) => [x, ...(x.kind === "box" ? within(lines, x) : [])]);

/** In the order of the lines now, a line that went where it stood. */
function inDeck(all: readonly Difference[], old: LaidDeck, now: LaidDeck): Difference[] {
  const [was, is] = [old, now].map(({ lines }) => new Map(lines.map((l, k) => [l, k] as const))) as [Map<Laid, number>, Map<Laid, number>];
  const slideNow = new Map(now.lines.map((l) => [l.slideId, l.slide] as const));
  const key = (d: Difference): readonly [number, number] => (d.now !== null ? [d.now.slide, is.get(d.now) ?? 0] : [slideNow.get(d.was?.slideId ?? 0) ?? d.was?.slide ?? 0, (d.was === null ? 0 : (was.get(d.was) ?? 0)) - 0.5]);
  return [...all].sort((a, b) => key(a)[0] - key(b)[0] || key(a)[1] - key(b)[1]);
}
