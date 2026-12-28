// Each line a save sent, against the file read back after it: a receipt says a line was written only when the deck
// on disk holds it. A line is found by its anchor, or, for a new one, among the units the file holds now that the
// folder did not before, and compared exactly: words, level, box, cells, the head's facts. Words that differ only
// where the file holds a no-break space for a space, or the other way, were written: the receipt says how the file
// spells them. A new or copied slide's file is held when the slide is in the file; its lines are not compared one by
// one. Bold or italic that a shared look gives every word of a unit prints nowhere on its line (core/pieces text.ts),
// so where a save changed such a look, or the line types a mark all its words have, the agent's line and the file's are
// compared without those marks.
import type { Mark } from "@agentic-office/contracts";
import { dropOf, markedText, matchText, parseInline } from "@agentic-office/contracts/marks";
import {
  allPieces,
  FOOTER_KEY,
  footerSaid,
  headOf,
  NUMBERS_KEY,
  parseSlide,
  plainOf,
  rowsOf,
  SIZE_KEY,
  sizeOf,
  unnumbered,
  type ChartNode,
  type HeadNode,
  type InchBox,
  type ParaNode,
  type PieceNode,
  type SlideDoc,
} from "@agentic-office/service/ao/deck";
import { isConnector } from "./arrows.ts";
import { laidIn, movedOn } from "./box-move.ts";
import { arrowUnheld } from "./held-arrow.ts";
import { isDeletion, isHeight, sameInch, type Change } from "./change.ts";
import { isMasterOp } from "./diff-master.ts";
import { themesOf } from "./diff-theme.ts";
import { knownOf, type DeckBase, type Layout } from "./folder.ts";
import { partsGone, unlinked } from "./gone-links.ts";
import { cardsOf } from "./group-cards.ts";
import { groundHeld } from "./ground.ts";
import { grownFrom } from "./group-grown.ts";
import { factSet, type FactSet } from "./held-fact.ts";
import { masterUnheld } from "./held-master.ts";
import { chartLookUnheld, formatUnheld, isChartLook } from "./held-look.ts";
import { givenFacts, offOf } from "./own-looks.ts";
import { asWritten } from "./placeholders.ts";
import { idleMarks, type Idle, type Unprinted } from "./unprinted.ts";
import { altOf } from "./new-picture.ts";
import { isPicturePlace } from "./place-picture.ts";
import { formLine } from "./placeholder-form.ts";
import { ALL_WORDS } from "./diff-props.ts";
import { lookIsHeld } from "./starter-look.ts";
import { BULLET, bulletGiven, bulletOff } from "./diff-paras.ts";
import { bulletHeld } from "./held-bullet.ts";

/** Where the save's lines are read: the agent's files, the base they were laid out from, the file laid out now. */
export interface ReadBack {
  readonly agent: ReadonlyMap<string, string>;
  readonly base: DeckBase;
  readonly disk: Layout;
  /** Each new slide's file, with the anchor its add gave. */
  readonly made: ReadonlyMap<string, string>;
  /** The anchors of the new pieces the save made, which the agent's lines of them now carry. */
  readonly pieces: readonly string[];
  /** The members the save laid out again with their rows (laidIn). */
  readonly laid?: ReadonlySet<string>;
}

/** The pieces an agent's line may name: the base's, and the new ones the save made. */
const knownMine = (r: ReadBack): ReturnType<typeof knownOf> => {
  const k = knownOf(r.base, undefined, r.agent);
  return { ...k, pieces: new Set([...k.pieces, ...r.pieces]) };
};

/** A line the file does not hold, with what it holds instead: `now`, null where it holds nothing of the line. */
export interface Unheld {
  readonly change: Change;
  readonly why: string;
  readonly now: string | null;
}

/** A line the file holds with no-break spaces where the line has spaces, or the other way round. */
export interface Respelled {
  readonly change: Change;
  readonly now: string;
}

type Found =
  | { readonly holds: true; readonly spelled?: string; readonly idle?: readonly Idle[] }
  | { readonly holds: false; readonly now: string | null };
const HELD: Found = { holds: true };
const not = (now: string | null): Found => ({ holds: false, now });
const is = (same: boolean, now: string | null): Found => (same ? HELD : not(now));
/** U+00A0 and ⍽ are one character; a space and a no-break space are one spacing. */
const one = (s: string): string => s.replace(/ /gu, "⍽");
const spacing = (s: string): string => s.replace(/[⍽ ]/gu, " ");
/**
 * The marks a line's words are compared without: those on every word that a shared look gave or took in this save
 * (`moved`), and those every word of the file's line has and it leaves unprinted, by its anchor; and without the links to
 * the slides `gone` with this save.
 */
interface Unmarked {
  readonly moved: readonly Mark[];
  readonly unprinted: Unprinted;
  readonly gone: ReadonlySet<string>;
}
const MARKED: Unmarked = { moved: [], unprinted: new Map(), gone: new Set() };
/**
 * A line's words as a save writes them, however they are typed (`<b>Dogs</b>` as `**Dogs**`, `\\|` as `|`), without the
 * marks in `moved` that every one of its words carries, and without any mark the file's line leaves `unshown`.
 */
function bare(line: string, moved: readonly Mark[], unshown: readonly Mark[], gone: ReadonlySet<string> = MARKED.gone): string {
  const tokens = unlinked(parseInline(line).tokens, gone);
  return markedText(tokens, [...new Set([...dropOf(tokens, moved), ...unshown])]);
}
/**
 * Words compared exactly, but for the marks `u` leaves out, `at` the anchor of the file's line; words the same but for
 * no-break spaces are written, as the file spells them.
 */
const words = (
  mine: string,
  now: string | null | undefined,
  u: Unmarked = MARKED,
  at: string | null = null,
): Found => {
  if (now == null) return not(null);
  const anchor = at ?? "";
  const unshown = u.unprinted.get(anchor) ?? [];
  const [a, b] = [bare(mine, u.moved, unshown, u.gone), bare(now, u.moved, unshown)];
  if (spacing(a) !== spacing(b)) return not(now);
  const idle = idleMarks(mine, now, anchor, unshown);
  return { holds: true, ...(one(a) === one(b) ? {} : { spelled: now }), ...(idle.length === 0 ? {} : { idle }) };
};

/** The marks a shared look gives every word of its unit (core/pieces views.ts givenMarks), by theme.md's word. */
const GIVEN: readonly (readonly [Mark, string])[] = [
  ["b", "bold"],
  ["i", "italic"],
];
/** theme.md's lines of the looks the deck's pieces share. */
function looksOf(theme: string): string[] {
  const lines = theme.split("\n");
  const at = lines.findIndex((l) => l.startsWith("The looks the deck's pieces share"));
  const end = lines.findIndex((l, i) => i > at && l.trim() === "");
  return at < 0 ? [] : lines.slice(at + 1, end < 0 ? undefined : end);
}
/** The marks a shared look gave or took between the layout before the save and the file read back after it. */
function movedOf(before: string, after: string): Mark[] {
  const [was, now] = [looksOf(before), looksOf(after)];
  const named = (ls: readonly string[], word: string): string =>
    ls.filter((l) => l.includes(word)).join("\n");
  return GIVEN.flatMap(([m, word]) => (named(was, word) === named(now, word) ? [] : [m]));
}

/** Whether a line's words are the ones the file read back after a save holds, as `words` compares them. */
export function sameWords(
  base: DeckBase,
  disk: Layout,
): (mine: string, now: string, at: string | null) => boolean {
  const moved = movedOf(base.files["theme.md"] ?? "", disk.files.get("theme.md")?.text ?? "");
  const unmarked = { moved, unprinted: disk.unprinted, gone: partsGone(base, disk.base) };
  return (mine, now, at) => words(mine, now, unmarked, at).holds;
}

/** A line's words without the bullet or dash typed before them where the file's have none: the line's bullet (diff-paras.ts). */
const unbulleted = (mine: string, now: string): string => (bulletOff(now) === now ? bulletOff(mine) : mine);

const anchorsIn = (texts: Iterable<string>): Set<string> =>
  new Set([...texts].flatMap((t) => [...t.matchAll(/\{([a-z0-9]+)\}/gu)].map((m) => m[1] ?? "")));

const boxText = (b: InchBox | null): string =>
  b === null
    ? "no box"
    : `x ${b.x.toFixed(2)} y ${b.y.toFixed(2)} w ${b.w.toFixed(2)} h ${b.h.toFixed(2)}`;

type Para = ParaNode & { readonly box: string | null };

/** Every paragraph of a slide, with the box it sits in: a piece's anchor or the notes'. */
const parasOf = (doc: SlideDoc): Para[] => [
  ...allPieces(doc.pieces).flatMap((p) => p.paras.map((x) => ({ ...x, box: p.anchor }))),
  ...(doc.notes?.paras ?? []).map((x) => ({ ...x, box: doc.notes?.anchor ?? null })),
];

interface Sides {
  readonly mine: SlideDoc;
  readonly disk: SlideDoc;
  /** Anchors the base held: a unit of the file without one is new since the folder was laid out. */
  readonly old: ReadonlySet<string>;
  /**
   * The box numbers the change set (a move's x and y, a size's w and h): only these are compared, since a words
   * change or a row the save rescaled may refit the rest.
   */
  readonly place: Readonly<Partial<Record<"x" | "y" | "w" | "h", number>>>;
  /** The fact a change sets on a piece's line (`text 24 pt`, `widths 2.00 in`), which the line then shows. */
  readonly fact?: FactSet | undefined;
  /** The form of the fact a change takes off a piece's line, which the line then shows none of (own-looks.ts). */
  readonly off?: ((fact: string) => boolean) | undefined;
  /** The facts the change's piece has from its layout, stating none of its own. */
  readonly given?: readonly string[];
  /** The unit the change names first: a cell's words are read back from that cell alone. */
  readonly target?: string | undefined;
  /** The anchors the change takes to its line from another (a row moved here, read back as a new row). */
  readonly carried?: readonly string[] | undefined;
  /** The marks a line's words are compared without. */
  readonly unmarked: Unmarked;
}

/** The numbers a deck.place op sets: its move's x and y and its size's w and h, as inches. */
function placed(op: Readonly<Record<string, unknown>>): Sides["place"] {
  const out: Partial<Record<"x" | "y" | "w" | "h", number>> = {};
  for (const part of [op.move, op.size])
    if (typeof part === "object" && part !== null)
      for (const [k, v] of Object.entries(part))
        if ((k === "x" || k === "y" || k === "w" || k === "h") && typeof v === "number") out[k] = v;
  return out;
}

const isNew = (s: Sides, a: string | null): boolean => a !== null && !s.old.has(a);
const wordsOf = (p: PieceNode): string => p.text ?? p.paras[0]?.text ?? "";
const nameOf = (p: PieceNode): string => p.label.split(" · ")[0] ?? "";

/** Every word of the line in one look, bold or italic, as the words it was copied from or made like give it. */
export const inLook = (mine: string, now: string): boolean =>
  !mine.includes("*") && /^(\*{1,3})[^*]+\1$/u.test(now) && spacing(now.replaceAll("*", "")) === spacing(mine);

/** The words of a line at `at`: as typed, or, new in the file, all in the bold or italic of the words it was made like. */
const lineWords = (s: Sides, mine: string, now: string, at: string | null): Found =>
  isNew(s, at) && inLook(mine, now) ? HELD : words(mine, now, s.unmarked, at);

/** A piece line: an anchored piece's box and words; a new piece among the pieces the file holds new. */
function pieceHeld(s: Sides, p: PieceNode): Found {
  const disk = allPieces(s.disk.pieces);
  if (p.anchor === null) {
    // A placeholder's line fills the slide's own placeholder of that name, unless its words name a form (`content:
    // table`); any other new line makes a piece.
    const form = p.kind === "placeholder" && formLine(p) !== null;
    const fills = p.kind === "placeholder" && !form;
    const fresh = disk.filter((x) => (fills ? nameOf(x) === p.label : isNew(s, x.anchor)));
    // A picture's line names its image file, a drawing's may hold its SVG, a form's its form: the file shows none as words.
    const said = p.kind === "picture" || p.kind === "drawing" || form ? "" : (p.text ?? "");
    const hit =
      said === "" || fresh.some((x) => lineWords(s, unbulleted(said, wordsOf(x)), wordsOf(x), x.anchor).holds);
    return is(fresh.length > 0 && hit, null);
  }
  const d = disk.find((x) => x.anchor === p.anchor);
  // An image put in an empty picture place is a piece of its own, known by what it shows.
  if (d === undefined)
    return is(isPicturePlace(nameOf(p)) && disk.some((x) => isNew(s, x.anchor) && x.alt !== null && x.alt.text === altOf(p)), null);
  if (isConnector(d.label)) {
    const beside = (said: string, x: PieceNode): boolean => lineWords(s, said, wordsOf(x), x.anchor).holds;
    const now = arrowUnheld(p, d, disk.filter((x) => isNew(s, x.anchor)), beside);
    return now === undefined ? HELD : not(now);
  }
  const box = d.box;
  const off = Object.entries(s.place).some(([k, v]) => box === null || !sameInch(box[k as "x"], v));
  const grown = s.place.w === undefined && s.place.h === undefined && p.box !== null && grownFrom(p.box, d);
  if (off && !grown) return not(boxText(box));
  // What its layout gives it is written by the piece stating none.
  if (s.fact !== undefined && !(s.given ?? []).some(s.fact.shows)) {
    const { key, is: ofIts, shows } = s.fact;
    const now = d.facts.find(ofIts);
    if (now === undefined || !shows(now)) return not(now ?? `no ${key} of its own`);
  }
  const left = s.off === undefined ? undefined : d.facts.find(s.off);
  if (left !== undefined) return not(left);
  // A place or fact is what its own change sets: words refused beside it are another's. A table's line holds none.
  if (s.fact !== undefined || s.off !== undefined || Object.keys(s.place).length > 0 || d.rows.length > 0) return HELD;
  // A picture's line names its image file, a drawing's its SVG, and a new piece's line may name its form (`content: chart column`): no words of it.
  const form = /(?:^| · )(?:picture|drawing)\b/u.test(p.label) || (isNew(s, p.anchor) && formLine(p) !== null);
  if (p.text === null || p.text === "" || form) return HELD;
  return lineWords(s, unbulleted(p.text, wordsOf(d)), wordsOf(d), d.anchor);
}

/** A piece's paragraphs that hold words. */
const textsOf = (x: PieceNode): string[] =>
  [x.text ?? "", ...x.paras.map((y) => y.text)].filter((t) => t !== "");

/** A copied piece's one paragraph, or how many it has: the words of several are read line by line (copy-lines.ts). */
function copyHeld(s: Sides, p: PieceNode): Found {
  const d = allPieces(s.disk.pieces).find((x) => x.anchor === p.anchor);
  const [mine, now] = [textsOf(p), d === undefined ? [] : textsOf(d)];
  if (d === undefined) return not(null);
  if (mine.length !== now.length) return not(now.join(" / "));
  if (mine.length !== 1 || inLook(mine[0] ?? "", now[0] ?? "")) return HELD;
  return words(mine[0] ?? "", now[0], s.unmarked, d.anchor);
}

/** A paragraph line: an anchored one's words, level and box; a new one among the paragraphs the file holds new. */
function paraHeld(s: Sides, box: string | null, x: Para): Found {
  const all = parasOf(s.disk);
  if (x.anchor === null) {
    const fresh = all.filter((y) => isNew(s, y.anchor) && (box === null || y.box === box));
    // A number typed before the words is the line's number where its place draws one, its words elsewhere.
    for (const said of new Set([x.text, unnumbered(x)])) {
      const hit = fresh.map((y) => lineWords(s, said, y.text, y.anchor)).find((f) => f.holds);
      if (hit !== undefined) return hit;
    }
    return not(null);
  }
  const d = all.find((y) => y.anchor === x.anchor);
  // A title or notes whose one paragraph has no words show no line for it.
  if (d === undefined) return is(x.text.trim() === "" && !all.some((y) => y.box === box && y.text.trim() !== ""), null);
  const said = lineWords(s, unbulleted(x.text, d.text), d.text, d.anchor);
  if (!said.holds) return said;
  if (d.level !== x.level) return not(`level ${d.level}`);
  return d.box === box ? said : not(`{${x.anchor}} under {${d.box ?? ""}}`);
}

/** A new line among a group's members, with the lines under it: a member the file holds new there, with their words. */
function memberHeld(s: Sides, group: PieceNode, line: number): Found {
  const card = cardsOf(group, null).find((x) => x.lines.includes(line));
  const d = allPieces(s.disk.pieces).find((x) => x.anchor === group.anchor);
  const fresh = (d?.members ?? []).filter((m) => isNew(s, m.anchor));
  return is(
    fresh.some((m) => {
      const now = textsOf(m);
      return (
        now.length === (card?.texts.length ?? 0) &&
        now.every((t, i) => {
          const mine = card?.texts[i] ?? "";
          return words(mine, t, s.unmarked).holds || inLook(mine, t);
        })
      );
    }),
    null,
  );
}

type Row = PieceNode["rows"][number];
const textOf = (r: Row): string => r.cells.map((c) => c.text).join(" | ");
/** A row's cells against the file's, cell by cell, as a shared look gives a cell's words their marks. */
function sameRow(s: Sides, mine: Row, now: Row): Found {
  const each = mine.cells.map((c, i) => {
    const d = now.cells[i];
    return words(c.text, d?.text, s.unmarked, d?.anchor);
  });
  if (mine.cells.length !== now.cells.length || each.some((f) => !f.holds)) return not(textOf(now));
  const idle = each.flatMap((f) => (f.holds ? (f.idle ?? []) : []));
  const spelled = each.some((f) => f.holds && f.spelled !== undefined);
  return { holds: true, ...(spelled ? { spelled: textOf(now) } : {}), ...(idle.length === 0 ? {} : { idle }) };
}

/** A row line: an anchored row's cells by its first anchored cell; a new row among the rows the file holds new. */
function rowHeld(s: Sides, table: PieceNode, row: PieceNode["rows"][number]): Found {
  const disk = allPieces(s.disk.pieces);
  const tables =
    table.anchor === null
      ? disk.filter((x) => isNew(s, x.anchor))
      : disk.filter((x) => x.anchor === table.anchor);
  const first =
    row.cells.find((x) => x.anchor !== null && !(s.carried ?? []).includes(x.anchor))?.anchor ??
    null;
  const rows = tables.flatMap((t) => t.rows);
  // A cell's words are their own change: the cells beside it may be refused.
  const cell = row.cells.find((x) => x.anchor !== null && x.anchor === s.target);
  if (cell !== undefined) {
    const now = rows.flatMap((r) => r.cells).find((x) => x.anchor === cell.anchor)?.text;
    return words(cell.text, now, s.unmarked, cell.anchor);
  }
  if (first === null) {
    const fresh = rows.filter((r) => r.cells.every((c) => isNew(s, c.anchor) || c.anchor === null));
    const hit = fresh.find((r) => sameRow(s, row, r).holds);
    return hit === undefined ? not(null) : sameRow(s, row, hit);
  }
  const match = rows.find((r) => r.cells.some((x) => x.anchor === first));
  return match === undefined ? not(null) : sameRow(s, row, match);
}

/** A chart's title, categories, axis title or label line, or a series' name; its values are read back by readback.ts. */
function chartHeld(s: Sides, p: PieceNode, line: number): Found {
  const mine = p.chart;
  const disk = allPieces(s.disk.pieces);
  const d = (
    p.anchor === null
      ? disk.find((x) => isNew(s, x.anchor) && x.chart !== null)
      : disk.find((x) => x.anchor === p.anchor)
  )?.chart;
  if (mine === null || d == null) return not(null);
  // A chart's title holds no marks, so its line shows a * as it is, which a save is given with a backslash before it.
  if (mine.title?.line === line) return matchText(mine.title.text) === d.title?.text ? HELD : words(mine.title.text, d.title?.text);
  if (mine.categories?.line === line)
    return words(mine.categories.list.join(" · "), d.categories?.list.join(" · "));
  const series = mine.series.find((x) => x.line === line);
  if (series !== undefined) {
    const of = (c: ChartNode): number => c.series.filter((x) => plainOf(x.name) === plainOf(series.name)).length;
    return is(of(d) >= of(mine), d.series.map((x) => x.name).join(" · "));
  }
  const label = mine.labels.find((l) => l.line === line);
  // Its line may call it by the name its series had until now.
  if (label !== undefined) {
    const at = d.labels.filter((l) => l.point === label.point);
    return words(label.text, (at.find((l) => l.series === label.series) ?? at.find((l) => plainOf(l.text) === plainOf(label.text)))?.text);
  }
  const axis = mine.axes.find((a) => a.line === line);
  return axis === undefined
    ? HELD
    : words(axis.text, d.axes.find((a) => a.axis === axis.axis)?.text);
}

/** The names a long chart's file of points gives its categories and series; its values are read back by readback.ts. */
function rowsHeld(r: ReadBack, c: Change, chart: string): Found {
  const names = (files: ReadonlyMap<string, string>, b: DeckBase, known: ReturnType<typeof knownOf>): string | undefined => {
    const file = b.slides.find((s) => s.anchor === c.slide)?.file ?? "";
    const it = allPieces(parseSlide(files.get(file) ?? "", known, b.layouts).pieces).find((p) => p.anchor === chart)?.chart;
    return it == null ? undefined : [...(it.categories?.list ?? []), ...it.series.map((s) => s.name)].join(" · ");
  };
  const now = names(new Map([...r.disk.files].map(([f, x]) => [f, x.text])), r.disk.base, knownOf(r.disk.base));
  const mine = names(r.agent, r.base, knownMine(r));
  return mine === undefined ? HELD : words(mine, now);
}

/** The head line's facts against the file's; `hidden` left out for a copy, which the save's second pass hides. */
function headHeld(s: Sides, hidden = true): Found {
  const [m, d] = [s.mine.head, s.disk.head];
  if (m === null || d === null) return HELD;
  const same =
    (m.layout === null || m.layout === d.layout) &&
    (m.section === null || m.section === d.section) &&
    (!hidden || m.hidden === d.hidden);
  const section = d.section === null ? "" : ` · section "${d.section}"`;
  return is(same, `layout "${d.layout ?? ""}"${section}${d.hidden ? " · hidden" : ""}`);
}

const chartLines = (p: PieceNode): (number | undefined)[] =>
  p.chart === null
    ? []
    : [
        p.chart.title?.line,
        p.chart.categories?.line,
        ...p.chart.axes.map((a) => a.line),
        ...p.chart.series.map((x) => x.line),
        ...p.chart.labels.map((x) => x.line),
      ];

/** The unit on line n of the agent's file, compared with the file. */
function lineHeld(s: Sides, n: number): Found {
  if (n === 1 && s.mine.head !== null) return headHeld(s);
  for (const p of allPieces(s.mine.pieces)) {
    if (p.line === n) return pieceHeld(s, p);
    const para = p.paras.find((x) => x.line === n);
    if (para !== undefined && p.members.length > 0) return memberHeld(s, p, n);
    if (para !== undefined) return paraHeld(s, p.anchor, { ...para, box: p.anchor });
    const row = p.rows.find((r) => r.line === n);
    if (row !== undefined) return rowHeld(s, p, row);
    if (p.alt?.line === n) {
      return words(
        p.alt.text,
        allPieces(s.disk.pieces).find((x) => x.anchor === p.anchor)?.alt?.text,
      );
    }
    if (p.altTitle?.line === n)
      return words(
        p.altTitle.text,
        allPieces(s.disk.pieces).find((x) => x.anchor === p.anchor)?.altTitle?.text,
      );
    if (chartLines(p).includes(n)) return chartHeld(s, p, n);
  }
  const box = s.mine.notes?.anchor ?? null;
  const note = s.mine.notes?.paras.find((x) => x.line === n);
  return note === undefined ? HELD : paraHeld(s, box, { ...note, box });
}

/**
 * A change that deletes what its anchor names: a piece or paragraph, a slide, a table's row or column. Its line is the
 * base's, which the agent's file may give to another unit, so it is read back by its anchor alone.
 */
/** A deletion: the anchor it named is on no line of the file now. */
function goneHeld(r: ReadBack, c: Change): Found {
  const a = c.anchors[0] ?? "";
  if (c.tool === "deck.slides") return is(!r.disk.base.slides.some((x) => x.anchor === a), null);
  return is(!anchorsIn([...r.disk.files.values()].map((f) => f.text)).has(a), null);
}

/** A slide moved: it follows the slide its op named, or starts the deck, past the new slides added after it. */
function movedHeld(r: ReadBack, c: Change): Found {
  const order = r.disk.base.slides.map((x) => x.anchor).filter((a) => ![...r.made.values()].includes(a));
  const at = order.indexOf(c.anchors[0] ?? "");
  const after = typeof c.op.after === "string" ? c.op.after : "start";
  const want = after === "start" ? 0 : order.indexOf(after) + 1;
  return is(at >= 0 && at === want, at < 0 ? null : `slide ${at + 1}`);
}

/**
 * deck.md's properties as the agent wrote them, against the file's; a slide size to the hundredth of an inch, a
 * footer's words, and whether slides show their number.
 */
function propsHeld(r: ReadBack, c: Change): Found {
  const mine = (r.agent.get("deck.md") ?? "").split("\n")[(c.at.line ?? 0) - 1] ?? "";
  const key = /^(title|author|language|slide size|footer|slide numbers|look):/u.exec(mine)?.[1];
  if (key === undefined) return HELD;
  const lines = (r.disk.files.get("deck.md")?.text ?? "").split("\n");
  const now = lines.find((l) => l.startsWith(`${key}:`)) ?? null;
  const value = (l: string): string => l.slice(key.length + 1).trim();
  if (key === "look") return is(lookIsHeld(c, now), now);
  if (key === FOOTER_KEY)
    return is(now !== null && footerSaid(value(now)) === footerSaid(value(mine)), now);
  if (key === NUMBERS_KEY)
    return is(now !== null && /^on\b/iu.test(value(now)) === /^on\b/iu.test(value(mine)), now);
  const asked = key === "language" ? mine.trimEnd().replace(ALL_WORDS, "") : mine.trimEnd();
  if (key !== SIZE_KEY) return is(now !== null && value(now) === value(asked), now);
  const [a, b] = [sizeOf(mine.slice(key.length + 1)), sizeOf(now?.slice(key.length + 1) ?? "")];
  return is(a !== null && b !== null && sameInch(a.w, b.w) && sameInch(a.h, b.h), now);
}

/** A theme's colours as the agent wrote them, against the theme.md the file now lays out. */
function themeHeld(r: ReadBack, c: Change): Found {
  const to = typeof c.op.theme === "object" && c.op.theme !== null ? c.op.theme : {};
  const master = typeof c.op.master === "string" ? c.op.master : null;
  const disk = themesOf(r.disk.files.get("theme.md")?.text ?? "");
  const t = disk.find((x) => x.master === master) ?? disk[0];
  const wrong = Object.entries(to).filter(
    ([slot, v]) => t?.colours.get(slot)?.toUpperCase() !== String(v),
  );
  return is(wrong.length === 0, wrong.map(([s]) => `${s} ${t?.colours.get(s) ?? ""}`).join(" · "));
}

/** A new or copied slide's line: the slide is in the file, and its head line's facts are the file's. */
function madeHeld(
  r: ReadBack,
  c: Change,
  made: string,
  old: ReadonlySet<string>,
  copy: boolean,
): Found {
  const slide = r.disk.base.slides.find((x) => x.anchor === made);
  const now = slide === undefined ? undefined : r.disk.files.get(slide.file)?.text;
  if (now === undefined) return not(null);
  if (c.at.line !== 1) return HELD;
  const sides: Sides = {
    mine: parseSlide(r.agent.get(c.at.file) ?? "", knownMine(r), r.base.layouts),
    disk: parseSlide(now, knownOf(r.disk.base), r.disk.base.layouts),
    old,
    place: {},
    unmarked: MARKED,
  };
  return headHeld(sides, !copy);
}

const masterAnchors = (b: DeckBase): ReadonlySet<string> =>
  new Set(b.masters.pieces.flatMap(([, own]) => own));

/** The first line of a slide's file as the file on disk lays it out. */
function headAt(r: ReadBack, anchor: string | null): HeadNode | null {
  const slide = r.disk.base.slides.find((x) => x.anchor === anchor);
  const text = slide === undefined ? undefined : r.disk.files.get(slide.file)?.text;
  return text === undefined ? null : headOf(text.split("\n", 1)[0] ?? "");
}

function heldOne(
  r: ReadBack,
  c: Change,
  old: ReadonlySet<string>,
  copies: ReadonlySet<string>,
  unmarked: Unmarked,
): Found {
  if (isMasterOp(c)) {
    const holds = masterUnheld(c, masterAnchors(r.base), r.disk);
    return is(holds === null, holds);
  }
  if (isDeletion(c)) return goneHeld(r, c);
  const made = r.made.get(c.at.file);
  if (c.tool === "deck.slides" && "background" in c.op) return groundHeld(c.op.ground, headAt(r, made ?? c.slide));
  if (made !== undefined) return madeHeld(r, c, made, old, copies.has(c.at.file));
  if (c.tool === "deck.slides" && "move" in c.op) return movedHeld(r, c);
  // A deleted ⚑ line's change names the base's line, where the agent's file holds another unit.
  if (c.at.line === null || "match" in c.op) return HELD;
  const bullet = bulletHeld(c, knownOf(r.disk.base).bullets);
  if (bullet !== null) return is(bullet.holds, bullet.now);
  if (c.at.file === "deck.md") return propsHeld(r, c);
  if (c.at.file === "theme.md") return themeHeld(r, c);
  const points = rowsOf(c.at.file);
  if (points !== null) return rowsHeld(r, c, points);
  const text = r.agent.get(c.at.file);
  if (text === undefined) return HELD;
  // A section's op names its slide by the file's head line.
  const anchor = c.slide ?? /^#\s*\{([a-z0-9]+)\}/u.exec(text)?.[1];
  const slide = r.disk.base.slides.find((x) => x.anchor === anchor);
  const now = slide === undefined ? undefined : r.disk.files.get(slide.file)?.text;
  if (now === undefined) return not(null);
  const sides: Sides = {
    mine: asWritten(c, parseSlide(text, knownMine(r), r.base.layouts)),
    disk: parseSlide(now, knownOf(r.disk.base), r.disk.base.layouts),
    old,
    place: isHeight(c) ? { h: Number(c.op.height) } : c.tool !== "deck.place" || movedOn(c, r.laid) ? {} : placed(c.op),
    fact: factSet(c),
    off: offOf(c),
    given: givenFacts(r.disk, c.anchors[0]),
    target: c.anchors[0],
    carried: c.carries,
    unmarked,
  };
  const look = isChartLook(c) ? chartLookUnheld(sides.disk, c) : null;
  if (isChartLook(c)) return is(look === null, look);
  const copied = "copy" in c.op || ("row" in c.op && c.makes !== undefined);
  const copy = copied ? allPieces(sides.mine.pieces).find((p) => p.line === c.at.line) : undefined;
  // What a piece copied whole holds otherwise than its lines, the save's next pass writes (whole-lines.ts).
  if (copy !== undefined && c.whole !== undefined)
    return is(allPieces(sides.disk.pieces).some((p) => p.anchor === copy.anchor), null);
  if (copy !== undefined) return copyHeld(sides, copy);
  const format = formatUnheld(sides.disk, c);
  return format === null ? lineHeld(sides, c.at.line) : not(format);
}

/** Bold or italic a line types on words that have it already, which the file's line shows without its marks. */
export interface Already extends Idle {
  readonly change: Change;
}

/** The mark a line's bold or italic change sets or takes off (emphasis.ts): one a change. */
const markOf = (c: Change): "b" | "i" | null =>
  c.tool !== "doc.format" ? null : "bold" in c.op ? "b" : "italic" in c.op ? "i" : null;

/**
 * The changes the file does not hold, each with what it holds instead. `unchanged`: the changes the engine found
 * the draft already holds. Bold or italic a line types on words that all have it, which the file prints nowhere on the
 * line, is answered once as already so, unless the save set it there.
 */
export function unheldOf(
  r: ReadBack,
  written: readonly Change[],
  unchanged: readonly Change[],
): { readonly unheld: Unheld[]; readonly respelled: Respelled[]; readonly already: Already[] } {
  const changes = [...written, ...unchanged];
  // A line given its bullet is read as drawing it, so its words are compared without it.
  const drawn = changes.flatMap((c) => {
    const a = bulletGiven(c);
    return a === null ? [] : [[a, BULLET] as const];
  });
  const rb = { ...r, base: { ...r.base, bullets: [...r.base.bullets, ...drawn] }, laid: laidIn(written) };
  const old = anchorsIn(Object.values(r.base.files));
  const copies = new Set(changes.filter((c) => "duplicate" in c.op).map((c) => c.at.file));
  const moved = movedOf(r.base.files["theme.md"] ?? "", r.disk.files.get("theme.md")?.text ?? "");
  const unmarked = { moved, unprinted: r.disk.unprinted, gone: partsGone(r.base, r.disk.base) };
  // The marks said of each unit, by its anchor: one the save set there is its own change's.
  const told = new Set(written.flatMap((c) => (markOf(c) === null ? [] : [`${c.anchors[0]} ${markOf(c)}`])));
  const unheld: Unheld[] = [];
  const respelled: Respelled[] = [];
  const already: Already[] = [];
  for (const change of changes) {
    const f = heldOne(rb, change, old, copies, unmarked);
    for (const x of f.holds ? (f.idle ?? []) : []) {
      const key = `${x.anchor} ${x.mark}`;
      if (!told.has(key)) already.push({ change, ...x });
      told.add(key);
    }
    if (f.holds && f.spelled !== undefined) respelled.push({ change, now: f.spelled });
    if (f.holds) continue;
    const why =
      f.now === null
        ? "the file read back after the save does not hold it"
        : `the file read back after the save holds ${JSON.stringify(f.now)} there`;
    unheld.push({ change, why, now: f.now });
  }
  return { unheld, respelled, already };
}
