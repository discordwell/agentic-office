// What is different between two decks, line by line, each difference once: words and facts, lines that came, went or
// moved, and looks that no line's text says. Slides are paired by their ids in the file and boxes by theirs, which stay
// when a deck is changed and saved; what stands under a box by its words, in its order.
import { digest } from "@agentic-office/crypto/keyless";
import { wordsAt } from "@agentic-office/service/ao/deck";
import { inOrder, likeness, paired } from "./align.ts";
import type { Written } from "./edits.ts";
import type { Laid } from "./lines.ts";
import { looksOf } from "./looks.ts";
import type { LaidDeck } from "./open.ts";
import type { DeckChange } from "./types.ts";

/** A difference, with the line on each side it is on. */
export interface Difference {
  readonly kind: DeckChange["kind"];
  readonly was: Laid | null;
  readonly now: Laid | null;
  /** Of a comment: its words on each side, and what else of it changed. */
  readonly comment?: { readonly id: string; readonly thread: string; readonly was: string | null; readonly now: string | null; readonly what?: string };
}

/** What is different between the comments of two decks, which are told apart by their ids. */
function commentsDiffer(old: LaidDeck, now: LaidDeck): Difference[] {
  const all = ({ lines }: LaidDeck) =>
    new Map(lines.flatMap((on) => (on.comments ?? []).flatMap((c) => [{ id: c.id, text: c.text, settled: c.settled }, ...c.answers.map((a) => ({ id: a.id, text: a.text, settled: null }))].map((x) => [x.id, { ...x, on, thread: c.id }] as const))));
  const [olds, news] = [all(old), all(now)];
  const out: Difference[] = [];
  for (const [id, is] of news) {
    const was = olds.get(id);
    const tell = (what?: string): void => void out.push({ kind: "comment", was: was?.on ?? null, now: is.on, comment: { id, thread: is.thread, was: was?.text ?? null, now: is.text, ...(what === undefined ? {} : { what }) } });
    if (was === undefined) tell();
    else {
      if (was.text !== is.text) tell();
      if (was.settled !== is.settled) tell(is.settled ? "settled" : "opened again");
      if (is.settled !== null && (was.on.slideId !== is.on.slideId || was.on.shape !== is.on.shape)) tell(is.on.kind === "slide" ? "on the slide now" : `on ${is.on.line} now`);
    }
  }
  for (const [id, was] of olds) if (!news.has(id)) out.push({ kind: "comment", was: was.on, now: null, comment: { id, thread: was.thread, was: was.text, now: null } });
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
  box.words === null || box.words === "" ? lines : [{ ...box, kind: "paragraph", under: box.line, text: box.text.slice(wordsAt(box.text) + 2), mark: "" }, ...lines];

/** Whether a box is as it was but for its place, which is as much elsewhere as its group's. */
const isAlong = (was: Laid, is: Laid, dx: number, dy: number): boolean => {
  const at = / · x \S+ y \S+ w \S+ h \S+/u;
  const near = (x = 0, y = 0): boolean => Math.abs(x - y) < 0.1;
  const [a, b] = [was.box, is.box];
  return a !== null && b !== null && was.text.replace(at, "") === is.text.replace(at, "") && near(a[0] + dx, b[0]) && near(a[1] + dy, b[1]) && near(a[2], b[2]) && near(a[3], b[3]);
};

/** A line that shows a reader nothing: an alt text, a chart's title or notes without words. */
const isBlank = (l: Laid): boolean => (l.kind === "alt" || l.kind === "chart" || l.kind === "notes") && /:\s*$/u.test(l.text);

const grouped = (lines: readonly Laid[], key: (l: Laid) => string): ReadonlyMap<string, readonly Laid[]> => Map.groupBy(lines, key);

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

/** What a box's line says of all its paragraphs together, which changes with any of them. */
const OF_ALL: readonly RegExp[] = [/^text \d/u, /^words /u, /^(?:\w[\w ]* )?fonts? /iu, /^languages? /u, /^letter spacing /u, /^line /u, /pt (?:before|after)$/u, /^(?:centered|left-aligned|right-aligned|justified)$/u, /pt under its placeholder/u];
/** A box's line without that, and without its words. */
const headOf = (text: string): string => {
  const at = wordsAt(text);
  // A chart's title and how many points it has stand on lines of its own.
  const head = (at < 0 ? text.replace(/:\s*$/u, "") : text.slice(0, at)).replace(/^((?:[\w ]+ · )?chart, [^"·]*?)(?:, "(?:[^"\\]|\\.)*")?, \d+ series × \d+ categories/u, "$1");
  return head.split(" · ").filter((f) => !OF_ALL.some((is) => is.test(f))).join(" · ");
};

export function differences(old: LaidDeck, now: LaidDeck): Difference[] {
  const [oldLook, nowLook] = [looksOf(old.layout, old.lines), looksOf(now.layout, now.lines)];
  const [oldText, nowText] = [placedText(old), placedText(now)];
  const out: Difference[] = [];
  const both = (was: Laid, is: Laid, isMoved: boolean): void => {
    if (isMoved) out.push({ kind: "moved", was, now: is });
    else if (oldText(was) !== nowText(is)) out.push({ kind: "text", was, now: is });
    else if (oldLook(was) !== nowLook(is)) out.push({ kind: "format", was, now: is });
  };
  const [olds, news] = [old, now].map(({ lines }) => grouped(lines, (l) => String(l.slideId))) as [ReadonlyMap<string, readonly Laid[]>, ReadonlyMap<string, readonly Laid[]>];
  /** Boxes gone from a slide, which may stand on another now. */
  const gone: Laid[] = [];
  const came: Laid[] = [];
  const under = (lines: readonly Laid[], l: Laid): readonly Laid[] => lines.filter((x) => x.under === l.line);
  /** What stands under a pair of boxes, or in a slide's notes. */
  const inside = (a: readonly Laid[], b: readonly Laid[]): void => {
    for (const isWords of [true, false]) {
      const [x, y] = [a, b].map((ls) => ls.filter((l) => l.kind !== "box" && (l.kind === "paragraph" || l.kind === "row") === isWords)) as [Laid[], Laid[]];
      // A number before a paragraph's words is its place in the list, not its own.
      const text = (l: Laid): string => (l.kind === "paragraph" ? l.text.slice(l.mark.length) : isWords ? l.text : l.line.slice(l.line.indexOf(":")));
      const at = isWords ? paired(x.map(text), y.map(text)) : byKey(x.map(text), y.map(text));
      const used = new Set(at);
      const left = x.filter((_, k) => !used.has(k));
      // Series are told apart by their names, wherever they stand.
      const known = at.flatMap((i, k) => (i === null ? [] : [[i, k] as const]));
      const stays = new Set([...inOrder(known.map(([i]) => i))].map((n) => known[n]?.[1]));
      /** The same words further up or down are the same line, moved; so are words much like them. */
      const from = (l: Laid): Laid | undefined => {
        if (text(l).trim() === "" || isBlank(l) || !isWords) return undefined;
        const same = left.findIndex((w) => text(w) === text(l));
        const near = left.map((w) => likeness(text(w), text(l)));
        const k = same >= 0 ? same : Math.max(...near) >= 0.6 ? near.indexOf(Math.max(...near)) : -1;
        return k < 0 ? undefined : left.splice(k, 1)[0];
      };
      const news = y.flatMap((l, k) => (at[k] == null ? [l] : []));
      const exact = new Set(news.filter((l) => left.some((w) => text(w) === text(l))));
      const moved = new Map([...news.filter((l) => exact.has(l)), ...news.filter((l) => !exact.has(l))].flatMap((l) => {
        const was = from(l);
        return was === undefined ? [] : [[l, was] as const];
      }));
      y.forEach((l, k) => {
        const i = at[k];
        const was = i == null ? moved.get(l) : x[i];
        if (was !== undefined) both(was, l, i == null || !stays.has(k));
        else if (!isBlank(l)) out.push({ kind: "added", was: null, now: l });
      });
      for (const w of left) if (!isBlank(w)) out.push({ kind: "removed", was: w, now: null });
    }
  };
  const boxes = (a: readonly Laid[], b: readonly Laid[], x: readonly Laid[], y: readonly Laid[]): void => {
    const left = new Set(x);
    const pairs = y.flatMap((l): (readonly [Laid, Laid])[] => {
      const was = [...left].find((w) => w.shape === l.shape);
      if (was === undefined) return came.push(l), [];
      left.delete(was);
      return [[was, l]];
    });
    gone.push(...left);
    const stays = inOrder(pairs.map(([was]) => x.indexOf(was)));
    pairs.forEach(([was, l], k) => {
      const isMoved = !stays.has(k);
      const [u, v] = [under(a, was), under(b, l)];
      const from = out.length;
      both(was, l, isMoved);
      const own = out.length > from;
      // A box of one paragraph has its words on its own line, and one of several on lines of theirs: both are its paragraphs.
      // The box's own line shows no bullet of the paragraph, so neither side's is compared.
      const isParted = u.some((p) => p.kind === "paragraph") !== v.some((p) => p.kind === "paragraph");
      const bulletless = (p: Laid): Laid => (p.kind === "paragraph" ? { ...p, text: p.text.slice(p.mark.length), mark: "" } : p);
      const [x, y] = [[was, u] as const, [l, v] as const].map(([box, lines]) => (lines.some((p) => p.kind === "paragraph") ? lines.map(bulletless) : asParagraph(box, lines))) as [readonly Laid[], readonly Laid[]];
      // Empty paragraphs of a box whose last words went stay in it, and it shows none of them.
      const worded = (ls: readonly Laid[]): readonly Laid[] => ls.filter((p) => p.kind !== "paragraph" || p.text.trim() !== "");
      inside(isParted ? worded(x) : u, isParted ? worded(y) : v);
      const inner = out.slice(from + (own ? 1 : 0));
      const isOnce = (d: Difference): boolean => (d.now ?? d.was)?.kind === "paragraph" && d.kind === "format";
      // What a line says of all its paragraphs is told once: by them where their words changed, else by it.
      if (own && !isMoved && headOf(oldText(was)) === headOf(nowText(l)) && (isParted || inner.some((d) => (d.now ?? d.was)?.kind === "chart" || ((d.now ?? d.was)?.kind === "paragraph" && !isOnce(d))))) out.splice(from, 1);
      else if (own && out[from]?.kind === "text") out.splice(from + 1, inner.length, ...inner.filter((d) => !isOnce(d)));
      boxes(a, b, u.filter((m) => m.kind === "box"), v.filter((m) => m.kind === "box"));
      // A group that went elsewhere took its boxes along, which is told by its own line.
      const [dx, dy] = [(l.box?.[0] ?? 0) - (was.box?.[0] ?? 0), (l.box?.[1] ?? 0) - (was.box?.[1] ?? 0)];
      if (dx !== 0 || dy !== 0)
        for (let i = out.length - 1; i > from; i--) {
          const { kind, was: x, now: y } = out[i] as Difference;
          if (kind === "text" && x?.box != null && y?.box != null && x.kind === "box" && isAlong(x, y, dx, dy)) out.splice(i, 1);
        }
    });
  };
  const [oldIds, nowIds] = [[...olds.keys()], [...news.keys()]];
  const shared = nowIds.filter((id) => olds.has(id));
  const steady = inOrder(shared.map((id) => oldIds.indexOf(id)));
  const top = (ls: readonly Laid[]): Laid[] => ls.filter((l) => l.kind === "box" && l.under === null);
  const whole = (kind: "added" | "removed", ls: readonly Laid[]): void => {
    for (const l of ls) if (!isBlank(l)) out.push(kind === "added" ? { kind, was: null, now: l } : { kind, was: l, now: null });
  };
  for (const id of nowIds) {
    const [a, b] = [olds.get(id), news.get(id) ?? []];
    if (a === undefined) {
      whole("added", b);
      continue;
    }
    const [head, own] = [a, b].map((ls) => ls.find((l) => l.kind === "slide"));
    if (head !== undefined && own !== undefined) {
      both(head, own, !steady.has(shared.indexOf(id)));
    }
    boxes(a, b, top(a), top(b));
    inside(a.filter((l) => l.part === "notes" && l.kind === "paragraph"), b.filter((l) => l.part === "notes" && l.kind === "paragraph"));
  }
  for (const id of oldIds) if (!news.has(id)) whole("removed", olds.get(id) ?? []);
  // A box that went from one slide and stands on another as it was is one that moved.
  const content = (side: LaidDeck, l: Laid): string => [l, ...side.lines.filter((x) => x.under === l.line)].map((x) => x.text).join("\n");
  for (const l of came) {
    const at = gone.findIndex((w) => content(old, w) === content(now, l));
    if (at >= 0) out.push({ kind: "moved", was: gone.splice(at, 1)[0] ?? null, now: l });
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

/** The edits as they were written, and each comment one of them made or changed. */
export interface Asked extends Written {
  readonly remarks: ReadonlyMap<string, number>;
}

/** The differences between two decks, as a caller has them, and those that edits made each with its edit. */
export function changesOf(old: LaidDeck, now: LaidDeck, asked: Asked | null): { readonly changes: DeckChange[]; readonly made: ReadonlySet<number> } {
  const all = differences(old, now);
  const by = asked === null ? all.map(() => []) : editsOf(all, now, asked);
  const nth = new Map<string, number>();
  const changes = all.map((d, i): DeckChange => {
    const l = (d.now ?? d.was) as Laid;
    const [was, is] = d.comment === undefined ? [d.was?.text ?? null, d.now?.text ?? null] : [d.comment.was, d.comment.now];
    // One id for a change and for taking it back: what one direction adds the other removes.
    const said = JSON.stringify([d.kind === "removed" ? "added" : d.kind, l.part, l.slideId, d.comment === undefined ? l.shape : d.comment.id, [was, is].sort()]);
    const k = nth.get(said) ?? 0;
    nth.set(said, k + 1);
    const edit = by[i]?.at(-1);
    return {
      id: digest("sha256", new TextEncoder().encode(`${said} ${k}`)).slice("sha256:".length, "sha256:".length + 12),
      kind: d.kind,
      part: l.part,
      line: l.line,
      oldLine: d.was?.line ?? null,
      slide: l.slide,
      slideId: l.slideId,
      shape: l.shape,
      was,
      now: is,
      ...(d.comment?.what === undefined ? {} : { what: d.comment.what }),
      ...(asked === null ? {} : edit === undefined ? { followed: true as const } : { edit }),
    };
  });
  return { changes, made: new Set(by.flat()) };
}

/** The edits each difference comes from, in their order. */
function editsOf(all: readonly Difference[], now: LaidDeck, asked: Asked): (readonly number[])[] {
  const written = attributed(now, asked);
  const by = all.map((d): readonly number[] => {
    // A comment goes with its answers.
    const remark = d.comment === undefined ? undefined : (asked.remarks.get(d.comment.id) ?? (d.now === null ? asked.remarks.get(d.comment.thread) : undefined));
    if (remark !== undefined) return [remark];
    // It went with its slide, or stands at the slide since its box went.
    if (d.comment !== undefined) return d.was === null ? [] : [takenBy(d.was, asked)].filter((k) => k !== undefined);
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
  for (const [edit, l] of idle)
    all.forEach((d, i) => {
      if (by[i]?.length !== 0) return;
      const its = d.was ?? d.now;
      const isBeside = asked.moves.has(edit) && d.kind === "moved" && its?.kind === l.kind && (l.kind === "slide" || (its.slideId === l.slideId && its.under === l.under));
      const isOn = [d.was, d.now].some((x) => x !== null && x.slideId === l.slideId && (x.line === l.line || x.under === l.line));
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
