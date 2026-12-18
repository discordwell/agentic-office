// One piece of a slide compared with the base: its own words, its box, its alt text, a departure's ⚑ line
// deleted (match), its header row, then its paragraphs, rows and chart.
import { plainOf, wordEdit, type InchBox, type PieceNode } from "@agentic-office/service/ao/deck";
import { beforeAfter, change, q, sameInch, type At, type Change, type Problem } from "./change.ts";
import { TEXT_SIZE, WIDTHS } from "./departs.ts";
import { chartChanges } from "./diff-chart.ts";
import { cellColourChanges } from "./diff-cells.ts";
import { chartLookChanges } from "./diff-chart-look.ts";
import { colourChanges } from "./diff-colours.ts";
import { boxChanges, type ParaBase } from "./diff-paras.ts";
import { rowAdds } from "./diff-row.ts";
import { tableChanges } from "./diff-table.ts";
import { withEmphasis } from "./emphasis.ts";

export interface PieceCtx {
  readonly file: string;
  readonly slide: string;
  /** Each piece's name in the file, by anchor: what an op's expect names it by. */
  readonly names: ReadonlyMap<string, string>;
  readonly paras: ReadonlyMap<string, ParaBase>;
  readonly gone: ReadonlySet<string>;
  /** Anchors of the pieces that are members of a group. */
  readonly members: ReadonlySet<string>;
  /** deck.md's usual colours of a text piece, `words X on Y`, which a line that names none has. */
  readonly usual: string | null;
}

/** A ⚑ line that deleting puts its piece back: a departure from the deck's look or place, or a shrink. */
export const isUndoable = (flag: string): boolean =>
  flag.endsWith("(delete this line to put it back)") || /^⚑ shrunk to \d+%/u.test(flag);

/** A table line's fact when its first row is not marked as the header row. */
const UNMARKED = /\bno header row marked\b/u;

function ownWords(
  c: PieceCtx,
  a: string,
  at: At,
  base: PieceNode,
  now: PieceNode,
  problems: Problem[],
): Change[] {
  // An empty placeholder's line has no words and no `: `: words written after one fill it.
  const empty =
    base.text === null && base.paras.length === 0 && base.rows.length === 0 && base.chart === null;
  const was = base.text ?? (empty ? "" : null);
  if (now.text === null || was === now.text) return [];
  // A piece whose words are on lines under it, or that holds none, takes no words after its line's `: `.
  if (was === null) {
    problems.push({
      at,
      why:
        base.paras.length > 0
          ? `{${a}}'s words are on the lines under it, not after its line's \`: \`: write ${q(now.text)} on a line of its own under it, indented as those are`
          : `{${a}} takes no words after its line's \`: \`, so ${q(now.text)} has nowhere to go`,
    });
    return [];
  }
  if (was === "")
    return [
      change(
        at,
        `{${a}}: ${q(now.text)}`,
        "doc.insert",
        { anchor: a, where: "start", blocks: [{ text: now.text }] },
        [a],
        c.slide,
      ),
    ];
  return withEmphasis(at, a, c.slide, [was, now.text], [
    change(
      at,
      `{${a}}: ${beforeAfter(was, now.text)}`,
      "doc.edit",
      { anchor: a, ...wordEdit(was, now.text) },
      [a],
      c.slide,
    ),
  ]);
}

/** A box's change as deck.place calls: a move, a size, and a centring on the slide, each axis as the line writes it. */
function boxMove(
  c: PieceCtx,
  a: string,
  at: At,
  b: InchBox,
  n: InchBox,
  picture: boolean,
): Change[] {
  const [cx, cy] = [n.centred?.x === true, n.centred?.y === true];
  const mx = !cx && !sameInch(b.x, n.x);
  const my = !cy && !sameInch(b.y, n.y);
  const wide = !sameInch(b.w, n.w);
  const tall = !sameInch(b.h, n.h);
  const target = {
    targets: [{ anchor: a, expect: c.names.get(a) ?? "" }],
    ...(c.members.has(a) ? { member: true } : {}),
  };
  const out: Change[] = [];
  if (mx || my || wide || tall) {
    // A picture given one new side keeps its aspect; any other piece takes the box as written.
    const keepAspect = picture && !(wide && tall);
    const size =
      wide || tall
        ? { size: { ...(wide ? { w: n.w } : {}), ...(tall ? { h: n.h } : {}), keepAspect } }
        : {};
    const move = mx || my ? { move: { ...(mx ? { x: n.x } : {}), ...(my ? { y: n.y } : {}) } } : {};
    const said = [
      mx || my ? `moved to x ${n.x.toFixed(2)} y ${n.y.toFixed(2)}` : "",
      wide || tall ? `sized to w ${n.w.toFixed(2)} h ${n.h.toFixed(2)}` : "",
    ];
    out.push(
      change(
        at,
        `{${a}} ${said.filter((x) => x !== "").join(", ")}`,
        "deck.place",
        { ...target, ...move, ...size },
        [a],
        c.slide,
      ),
    );
  }
  if (cx)
    out.push(
      change(
        at,
        `{${a}} centred across the slide`,
        "deck.place",
        { ...target, align: "center", to: "slide" },
        [a],
        c.slide,
      ),
    );
  if (cy)
    out.push(
      change(
        at,
        `{${a}} centred down the slide`,
        "deck.place",
        { ...target, align: "middle", to: "slide" },
        [a],
        c.slide,
      ),
    );
  return out;
}

/**
 * A piece line's facts from its departures (departs.ts): a new `text N pt` sets the piece's text size, a table's
 * `cell fills` and `cell text` its cells' colours (diff-cells.ts), and a new `words X on Y` or `fill X` its own
 * colours (diff-colours.ts). A fact the folder shows only is read as nothing: a line copied from another piece carries
 * that piece's. A table's `widths` go after its columns change (pieceChanges).
 */
function factChanges(
  c: PieceCtx,
  a: string,
  at: At,
  base: PieceNode,
  now: PieceNode,
  problems: Problem[],
): Change[] {
  const target = { anchor: a, expect: c.names.get(a) ?? "", slide: c.slide };
  return [
    ...sizeChange(c, a, at, base, now, problems),
    ...colourChanges(at, target, { base, now, usual: c.usual }, problems),
    ...cellColourChanges(at, target, { base, now }, problems),
  ];
}

/**
 * A table line's new `widths 2.00, 3.00 in`: each column's width, the table as wide as their sum. It counts the columns
 * the save leaves, as the agent's rows have them, since it is sent after a column the same save adds or deletes.
 */
function widthsChange(
  c: PieceCtx,
  a: string,
  at: At,
  base: PieceNode,
  now: PieceNode,
  problems: Problem[],
): Change[] {
  const of = (p: PieceNode): string | undefined => p.facts.find((f) => f.startsWith("widths "));
  const [was, is] = [of(base), of(now)];
  if (is === undefined || is === was) return [];
  const list = WIDTHS.exec(is)?.[1]?.split(", ").map(Number);
  const columns = (now.rows[0] ?? base.rows[0])?.cells.length ?? 0;
  if (list?.length !== columns) {
    problems.push({
      at,
      why: `${q(is)} is not ${columns} widths: write one width in inches a column, as \`widths 2.00, 3.50 in\``,
    });
    return [];
  }
  return [
    change(
      at,
      `{${a}} columns set to ${list.map((w) => w.toFixed(2)).join(", ")} in`,
      "deck.table",
      { table: a, expect: c.names.get(a) ?? "", widths: list },
      [a],
      c.slide,
    ),
  ];
}

/** A piece line's new `text N pt`: its text's size. */
function sizeChange(
  c: PieceCtx,
  a: string,
  at: At,
  base: PieceNode,
  now: PieceNode,
  problems: Problem[],
): Change[] {
  const size = (p: PieceNode): string | undefined => p.facts.find((f) => /^text \d/u.test(f));
  const [was, is] = [size(base), size(now)];
  if (is === undefined || is === was) return [];
  if (base.chart !== null) {
    problems.push({
      at,
      why: `{${a}} is a chart: each of its texts has its size on its \`text size:\` line, as \`legend 18 pt\``,
    });
    return [];
  }
  const pt = TEXT_SIZE.exec(is)?.[1];
  if (pt === undefined) {
    problems.push({ at, why: `${q(is)} is no text size: write one size, as \`text 24 pt\`` });
    return [];
  }
  const said = `{${a}} text set to ${pt} pt`;
  // A table's text is its cells': deck.table sets each and sizes the rows to it.
  if (base.rows.length > 0)
    return [
      change(
        at,
        said,
        "deck.table",
        { table: a, expect: c.names.get(a) ?? "", size: Number(pt) },
        [a],
        c.slide,
      ),
    ];
  return [
    change(
      at,
      said,
      "deck.style",
      {
        set: { size: Number(pt) },
        targets: [{ anchor: a, expect: c.names.get(a) ?? "" }],
        departure: true,
      },
      [a],
      c.slide,
    ),
  ];
}

function looks(
  c: PieceCtx,
  a: string,
  at: At,
  base: PieceNode,
  now: PieceNode,
  problems: Problem[],
): Change[] {
  const out: Change[] = [];
  // A deleted `alt:` line empties the alt text, as an emptied one does.
  const nowAlt = now.alt?.text ?? (base.alt === null ? null : "");
  const target = { anchor: a, expect: c.names.get(a) ?? "" };
  if (nowAlt !== null && nowAlt !== (base.alt?.text ?? ""))
    out.push(
      change(
        { file: c.file, line: now.alt?.line ?? at.line },
        `{${a}} alt text: ${q(nowAlt)}`,
        "deck.picture",
        { ...target, alt: plainOf(nowAlt) },
        [a],
        c.slide,
      ),
    );
  // A deleted `alt title:` line takes the title out. The description goes as the line has it, as the target needs one.
  const title = now.altTitle?.text ?? "";
  if (title !== (base.altTitle?.text ?? ""))
    out.push(
      change(
        { file: c.file, line: now.altTitle?.line ?? at.line },
        `{${a}} alt title: ${q(title)}`,
        "deck.picture",
        { ...target, alt: plainOf(nowAlt ?? base.alt?.text ?? ""), altTitle: plainOf(title) },
        [a],
        c.slide,
      ),
    );
  // A flag is its paragraph and its words: three paragraphs may carry the same words.
  const key = (f: { readonly paragraph: string | null; readonly text: string }): string =>
    `${f.paragraph ?? ""}|${f.text}`;
  const kept = new Set(now.flags.map(key));
  const undone = base.flags.filter((f) => isUndoable(f.text) && !kept.has(key(f)));
  if (undone.length > 0)
    out.push(
      change(
        { file: c.file, line: undone[0]?.line ?? null },
        `{${a}} put back to its look and place (${undone.length === 1 ? "a ⚑ line" : `${undone.length} ⚑ lines`} deleted)`,
        "deck.style",
        { match: [a] },
        [a],
        c.slide,
      ),
    );
  out.push(...factChanges(c, a, at, base, now, problems));
  const [had, has] = [
    !base.facts.some((f) => UNMARKED.test(f)),
    !now.facts.some((f) => UNMARKED.test(f)),
  ];
  if (base.rows.length > 0 && had !== has)
    out.push(
      change(
        at,
        `{${a}} first row ${has ? "marked" : "no longer marked"} as the header`,
        "deck.table",
        { table: a, expect: c.names.get(a) ?? "", header: has },
        [a],
        c.slide,
      ),
    );
  return out;
}

/**
 * The box a table's line can write: a table is drawn at its rows' own heights, and the engine sizes no table's frame
 * by its height, so a new h is named as not written with why and the rest of the line goes.
 */
function tableBox(a: string, at: At, base: PieceNode, now: InchBox, problems: Problem[]): InchBox {
  if (base.box === null || base.rows.length === 0 || sameInch(base.box.h, now.h)) return now;
  problems.push({
    at,
    why: `{${a}} is a table, drawn at its rows' own heights: a save moves a table and sets its widths, never its frame's height, so its h stays ${base.box.h.toFixed(2)}`,
  });
  return { ...now, h: base.box.h };
}

/** The changes of one piece that stays; members are compared on their own. */
export function pieceChanges(
  c: PieceCtx,
  base: PieceNode,
  now: PieceNode,
  problems: Problem[],
): Change[] {
  const a = base.anchor ?? "";
  const at = { file: c.file, line: now.line };
  const boxCtx = {
    file: c.file,
    slide: c.slide,
    box: a,
    paras: c.paras,
    gone: c.gone,
    whole: false,
  };
  return [
    ...ownWords(c, a, at, base, now, problems),
    ...(base.box !== null && now.box !== null
      ? boxMove(
          c,
          a,
          at,
          base.box,
          tableBox(a, at, base, now.box, problems),
          /\bpicture\b/u.test(base.label),
        )
      : []),
    ...looks(c, a, at, base, now, problems),
    // A group holds no paragraphs: its new lines add pieces to a row of its members.
    ...(base.members.length > 0
      ? rowAdds(c, base, now, problems)
      : boxChanges(boxCtx, base.paras, now.paras, problems)),
    ...(base.rows.length > 0
      ? tableChanges({ file: c.file, slide: c.slide, table: a }, base.rows, now.rows, problems)
      : []),
    ...widthsChange(c, a, at, base, now, problems),
    ...charts(c, a, base, now, problems),
  ];
}

/** A chart's words and data, then its look: two ops, which the save sends in calls of their own. */
function charts(
  c: PieceCtx,
  a: string,
  base: PieceNode,
  now: PieceNode,
  problems: Problem[],
): Change[] {
  if (base.chart === null || now.chart === null) return [];
  const ctx = { file: c.file, slide: c.slide, chart: a, expect: c.names.get(a) ?? "" };
  return [
    ...chartChanges({ ...ctx, alt: base.alt?.text ?? "" }, base.chart, now.chart, problems),
    ...chartLookChanges(ctx, base.chart, now.chart, problems),
  ];
}
