// What a save's boxes break where the deck's do not. A word a box made or narrowed breaks inside itself, as one wider
// than the box breaks, named with what gives it room. A body line a box leaves one or two words alone on: in a box the
// save made, or made narrower, a paragraph of four words or more that now ends on a line of one or two, and did not at
// the box's old width, as cards narrowed to take one more leave "month" alone. And a new or rewritten paragraph that
// takes more lines than any other in its box, where every other takes one and its words before the save took one, or
// a cell than any other in its column, as a new risk wrapped where the deck's are one line each: a wrap the file had
// is not the save's, nor is one in pieces ao composed. A save's layout names each with a ⚑ under its piece, which names
// the width that shows it on one line and says it may stay (one-line.ts); a title is title_break's
// (core/pieces/look.ts), a composed piece's heading and label compose's own (compose/needs.ts).
import { brokenWord, layoutBody, packMetrics, type BodyFit } from "@agentic-office/service/core/fit";
import { COMPOSED, plainText } from "@agentic-office/service/core/pieces";
import type {
  DeckModel,
  ParagraphModel,
  PieceModel,
  SlideModel,
  TextBody,
} from "@agentic-office/service/core/pml";
import { cellText, oneLine, plainOf, widthsFact } from "@agentic-office/service/ao/deck";
import type { PieceView } from "@agentic-office/contracts";
import type { Emu } from "@agentic-office/types";
import type { SlideFit } from "./drawn.ts";
import { oneLineWidth, stayOr } from "./one-line.ts";
import { linesOf, unitSplit } from "./unit-split.ts";
import type { OversAtOpen } from "./onto-nothing.ts";

const IN = 914_400;
const TITLES: ReadonlySet<string> = new Set(["title", "ctrTitle"]);
/** A paragraph of fewer words breaks as it may. */
const WORDS = 4;
const PIECE = /^( *)\{([a-z0-9]+)\} .*? · x [\d.-]+ y [\d.-]+ w ([\d.]+) h /u;
const CELL = /\{([a-z0-9]+)\} ((?:[^|\\]|\\.)*?) \|/gu;

/** What the folder's files held before a save: each piece's width, its lines' words, and each table cell's words. */
export interface Before {
  /** In EMU, by the piece's anchor. */
  readonly widths: ReadonlyMap<string, number>;
  /** Each piece's own line and the lines under it, by its anchor. */
  readonly lines: ReadonlyMap<string, readonly string[]>;
  /** Each cell's words as its row line wrote them, by the cell's anchor. */
  readonly cells: ReadonlyMap<string, string>;
  /** The anchors the save's changed lines name. */
  readonly changed: ReadonlySet<string>;
  /** How far past its box each piece's words ran at ao open, by its anchor (onto-nothing.ts). */
  readonly overs: OversAtOpen;
  /** The ⚑ of the deck's own habits its files did not show (uneven.ts), by the piece's anchor. */
  readonly quiet: ReadonlyMap<string, readonly string[]>;
}

/**
 * The pieces' widths, lines and cells before the save, from the folder's files then, and the anchors its changes name.
 */
export function beforeOf(
  files: readonly string[],
  changed: ReadonlySet<string> = new Set(),
  overs: OversAtOpen = new Map(),
  unshown: readonly string[] = [],
): Before {
  const widths = new Map<string, number>();
  const lines = new Map<string, string[]>();
  const cells = new Map<string, string>();
  for (const t of files) {
    const open: { depth: number; anchor: string }[] = [];
    for (const raw of t.split("\n")) {
      const depth = (/^ */u.exec(raw)?.[0].length ?? 0) / 2;
      while (open.length > 0 && (open.at(-1)?.depth ?? 0) >= depth && raw.trim() !== "") open.pop();
      const head = PIECE.exec(raw);
      if (head !== null) {
        const anchor = head[2] ?? "";
        widths.set(anchor, Math.round(Number(head[3]) * IN));
        open.push({ depth, anchor });
      }
      const owner = open.at(-1)?.anchor;
      if (owner !== undefined) lines.set(owner, [...(lines.get(owner) ?? []), raw.trim()]);
      if (raw.trim().startsWith("| "))
        for (const m of raw.matchAll(CELL)) cells.set(m[1] ?? "", m[2] ?? "");
    }
  }
  const quiet = new Map<string, string[]>();
  for (const k of unshown) {
    const [, anchor = "", flag = ""] = /^\{([a-z0-9]+)\} .*?(⚑ .*)$/u.exec(k) ?? [];
    quiet.set(anchor, [...(quiet.get(anchor) ?? []), flag]);
  }
  return { widths, lines, cells, changed, overs, quiet };
}

/** The one or two words a paragraph of WORDS or more leaves alone on its last line; null where it leaves none. */
function alone(lines: readonly string[] | null): string | null {
  if (lines === null || lines.length < 2) return null;
  const words = (s: string): string[] => s.split(/\s+/u).filter((w) => w !== "");
  const last = words(lines.at(-1) ?? "");
  return words(lines.join(" ")).length >= WORDS && last.length >= 1 && last.length <= 2
    ? last.join(" ")
    : null;
}

/**
 * The ⚑ lines of piece `p` at `path` on `slide`, its text laid in `body`, where it is new (`was` null) or narrower than
 * `was` EMU before the save.
 */
export function loneWords(
  deck: DeckModel,
  slide: SlideModel,
  at: { readonly p: PieceModel; readonly path: readonly number[]; readonly body: BodyFit },
  was: number | null,
): string[] {
  const { p, path, body } = at;
  if (TITLES.has(p.placeholder?.type ?? "") || p.text === null) return [];
  if (was !== null && p.box.w >= was - IN / 200) return [];
  const old =
    was === null
      ? null
      : layoutBody(
          p.text,
          { ...body.box, w: was as Emu },
          deck,
          slide,
          { piece: path },
          packMetrics(),
        );
  return p.text.paragraphs.flatMap((para, i) => {
    const text = plainText(para);
    const split = unitSplit({ deck, slide, p, path, body }, i, text, old?.counts[i] ?? null);
    const broken = brokenWord(text, body.layout.counts[i] ?? []);
    if (broken !== null && (old === null || brokenWord(text, old.counts[i] ?? []) === null))
      return [
        `⚑ "${oneLine(text)}" breaks "${broken}" inside the word, which is wider than its box: give it a larger w, a smaller \`text N pt\`, or a shorter word`,
        ...(split === null ? [] : [split]),
      ];
    const now = alone(linesOf(text, body.layout.counts[i] ?? []));
    if (now === null || (old !== null && alone(linesOf(text, old.counts[i] ?? [])) !== null))
      return split === null ? [] : [split];
    return [
      `⚑ "${oneLine(text)}" leaves "${oneLine(now)}" alone on its last line: a box made or narrowed here takes its room from the gaps between boxes first`,
      ...(split === null ? [] : [split]),
    ];
  });
}

/** Whether a paragraph's words stand on one of the piece's lines before the save. */
const heldBefore = (text: string, lines: readonly string[]): boolean => {
  const words = oneLine(text);
  return lines.some((l) => l === words || l.endsWith(` ${words}`));
};

const LONGER = (what: string, n: number, others: string, answer: string): string =>
  `${what} takes ${n} lines where every other ${others} takes one: ${answer}`;

/** A paragraph's words on its line before the save, by its anchor, with no anchor, bullet or marks; null if none. */
function wordsBefore(
  anchor: string | null,
  bullet: string | null,
  before: readonly string[],
): string | null {
  const head = `{${anchor ?? ""}} `;
  const line = anchor === null ? undefined : before.find((l) => l.startsWith(head));
  if (line === undefined) return null;
  const rest = line.slice(head.length);
  const words =
    bullet !== null && rest.startsWith(`${bullet} `) ? rest.slice(bullet.length + 1) : rest;
  return unmarked(words);
}

/** Words as a line writes them, read plain: no bold or italic marks, the notation's signs as their characters. */
const unmarked = (words: string): string =>
  plainOf(words.replace(/\*\*(.+?)\*\*/gu, "$1").replace(/\*(.+?)\*/gu, "$1"));

/** Paragraph i of `text` with its runs as one run of `words`, in its first run's look. */
function withWords(text: TextBody, i: number, words: string): TextBody {
  const para = text.paragraphs[i];
  const first = para?.runs.find((r) => r.kind === "text");
  if (para === undefined || first === undefined) return text;
  const one: ParagraphModel = { ...para, runs: [{ ...first, text: words }] };
  return { ...text, paragraphs: text.paragraphs.map((x, k) => (k === i ? one : x)) };
}

/** The line breaks typed in a text: its own, and those between its paragraphs. */
const typedBreaks = (paras: readonly ParagraphModel[]): number =>
  paras.length - 1 + paras.reduce((n, x) => n + x.runs.filter((run) => run.kind === "break").length, 0);

interface LineCtx {
  readonly deck: DeckModel;
  readonly slide: SlideModel;
  readonly path: readonly number[];
  readonly view: PieceView;
}

/**
 * The ⚑ lines of a text piece's paragraphs the save wrote anew that wrap onto another line than the breaks typed in
 * them make, where every other paragraph of the box takes one line and the paragraph's words before the save, in the
 * same box, took one.
 */
function longerLines(
  c: LineCtx,
  p: PieceModel,
  body: BodyFit,
  before: readonly string[] | null,
): string[] {
  if (TITLES.has(p.placeholder?.type ?? "") || p.text === null) return [];
  const text = p.text;
  const views = c.view.units.flatMap((u) => u.paragraphs);
  const paras = text.paragraphs.map((para, i) => ({
    text: plainText(para),
    n: (body.layout.counts[i] ?? []).length,
    typed: typedBreaks([para]),
  }));
  if (paras.length < 2) return [];
  /** Whether paragraph i's words before the save took more than one line in this box. */
  const wrapped = (i: number): boolean => {
    const v = views.length === paras.length ? views[i] : undefined;
    const old =
      before === null || v === undefined ? null : wordsBefore(v.anchor, v.bullet, before);
    if (old === null) return false;
    const at = { piece: c.path };
    const laid = layoutBody(withWords(text, i, old), body.box, c.deck, c.slide, at, packMetrics());
    return (laid.counts[i] ?? []).length > 1;
  };
  /** The words of paragraph i on one line: the piece's w that lays them so. */
  const answer = (i: number): string => {
    const at = { piece: c.path };
    const lines = (w: number): number => {
      const box = { ...body.box, w: w as Emu };
      return (layoutBody(text, box, c.deck, c.slide, at, packMetrics()).counts[i] ?? []).length;
    };
    const one = oneLineWidth(p, c.path, c.slide.pieces, c.deck.size.cx, body.box.w, lines);
    return stayOr(one, "box", (w) => `w ${((p.box.w + w - body.box.w) / IN).toFixed(2)}`);
  };
  return paras.flatMap((x, i) =>
    x.n > 1 + x.typed &&
    x.text.trim() !== "" &&
    (before === null || !heldBefore(x.text, before)) &&
    paras.every((y, j) => j === i || y.n <= 1) &&
    !wrapped(i)
      ? [`⚑ ${LONGER(`"${oneLine(x.text)}"`, x.n, "line in its box", answer(i))}`]
      : [],
  );
}

/** The lines a body's paragraphs take, all told. */
const linesIn = (counts: readonly (readonly unknown[])[]): number =>
  counts.reduce((n, c) => n + c.length, 0);

const WIDTHS = / · widths ([\d.]+(?:, [\d.]+)*) in\b/u;

/** How much wider, in EMU, each of the table's columns was before the save, by its line then; 0 where unknown. */
function widened(p: PieceModel, line: string | undefined): (k: number) => number {
  const cols = p.table?.cols ?? [];
  const was = (WIDTHS.exec(line ?? "")?.[1] ?? "").split(", ").map((w) => Number(w) * IN);
  return (k) => {
    const d = was.length === cols.length ? (was[k] ?? 0) - (cols[k] ?? 0) : 0;
    // The line gives a width to the hundredth of an inch.
    return Math.abs(d) < IN / 100 || !Number.isFinite(d) ? 0 : d;
  };
}

/**
 * The ⚑ lines of a table's cells that wrap past the lines typed in them where every other cell of the column takes one, and
 * whose words or column the save changed while the cell's words before the save, at its column's width then, took
 * one; `cells` are the table's cell fits.
 */
function longerCells(
  c: LineCtx,
  p: PieceModel,
  cells: readonly BodyFit[],
  before: Before,
): string[] {
  const fits = new Map(
    cells.flatMap((b) => (b.cell === undefined ? [] : [[b.cell.join(), b] as const])),
  );
  const wider = widened(p, before.lines.get(c.view.anchor)?.[0]);
  /** Whether the cell's words before the save took more than one line in its column then. */
  const wrapped = (anchor: string, r: number, k: number): boolean => {
    const old = before.cells.get(anchor);
    const body = p.table?.rows[r]?.cells[k]?.text;
    const fit = fits.get(`${r},${k}`);
    if (old === undefined || old.includes(" ¶ ") || body == null || fit === undefined) return false;
    const at = { piece: c.path, cell: [r, k] as const };
    const words = withWords(body, 0, unmarked(old));
    const then = { ...fit.box, w: (fit.box.w + wider(k)) as Emu };
    const laid = layoutBody(words, then, c.deck, c.slide, at, packMetrics());
    return linesIn(laid.counts) > 1;
  };
  /** The cell's words on one line: the table's widths with its column wide enough to lay them so. */
  const answer = (r: number, k: number): string => {
    const body = p.table?.rows[r]?.cells[k]?.text;
    const fit = fits.get(`${r},${k}`);
    if (body == null || fit === undefined) return stayOr(null, "table", String);
    const at = { piece: c.path, cell: [r, k] as const };
    const lines = (w: number): number => {
      const box = { ...fit.box, w: w as Emu };
      return linesIn(layoutBody(body, box, c.deck, c.slide, at, packMetrics()).counts);
    };
    const one = oneLineWidth(p, c.path, c.slide.pieces, c.deck.size.cx, fit.box.w, lines);
    const cols = p.table?.cols ?? [];
    return stayOr(one, "table", (w) =>
      widthsFact(cols.map((x, j) => (j === k ? x + w - fit.box.w : x) / IN)),
    );
  };
  const out: string[] = [];
  const rows = c.view.table ?? [];
  for (let k = 0; k < (rows[0]?.length ?? 0); k++) {
    const column = rows.flatMap((row, r) => {
      const cell = row[k];
      const fit = fits.get(`${r},${k}`);
      const n = fit === undefined ? 1 : linesIn(fit.layout.counts);
      const typed = typedBreaks(p.table?.rows[r]?.cells[k]?.text?.paragraphs ?? []);
      return cell === undefined ? [] : [{ ...cell, r, n, typed }];
    });
    if (column.length < 2) continue;
    for (const x of column)
      if (
        x.n > 1 + Math.max(0, x.typed) &&
        (before.cells.get(x.anchor) !== cellText(x.text) || wider(k) !== 0) &&
        column.every((y) => y === x || y.n <= 1) &&
        !wrapped(x.anchor, x.r, k)
      ) {
        const what = `cell {${x.anchor}} "${cellText(x.text)}"`;
        out.push(`⚑ ${LONGER(what, x.n, "cell of its column", answer(x.r, k))}`);
      }
  }
  return out;
}

/**
 * Each piece's ⚑ lines on the deck's fitted slides: words a box made or narrowed leaves alone, and new lines longer
 * than their siblings; `before` holds each piece's width and words before the save.
 */
export function loneOf(
  deck: DeckModel,
  fits: readonly (SlideFit | null)[],
  viewOf: (p: PieceModel) => PieceView | null,
  before: Before,
): Map<PieceModel, string[]> {
  const out = new Map<PieceModel, string[]>();
  for (const sf of fits) {
    if (sf === null) continue;
    const bodies = new Map<string, BodyFit>();
    const cells = new Map<string, BodyFit[]>();
    for (const b of sf.fit.bodies) {
      const key = b.path.join(".");
      if (b.cell === undefined) bodies.set(key, b);
      else cells.set(key, [...(cells.get(key) ?? []), b]);
    }
    for (const [p, path] of sf.all) {
      const view = viewOf(p);
      if (view === null) continue;
      // ao's own composed pieces are laid out by it: their lines' lengths are its, not the agent's.
      const composed =
        path.length > 1 && COMPOSED.has(sf.slide.pieces[path[0] ?? -1]?.name ?? "");
      const body = bodies.get(path.join("."));
      const lines = [
        ...(body === undefined
          ? []
          : [
              ...loneWords(
                deck,
                sf.slide,
                { p, path, body },
                before.widths.get(view.anchor) ?? null,
              ),
              ...(composed
                ? []
                : longerLines(
                    { deck, slide: sf.slide, path, view },
                    p,
                    body,
                    before.lines.get(view.anchor) ?? null,
                  )),
            ]),
        ...longerCells(
          { deck, slide: sf.slide, path, view },
          p,
          cells.get(path.join(".")) ?? [],
          before,
        ),
      ];
      if (lines.length > 0) out.set(p, lines);
    }
  }
  return out;
}
