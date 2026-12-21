// One piece of a slide compared with the base: its own words, its box, its alt text, a departure's ⚑ line
// deleted (match), its header row, then its paragraphs, rows and chart.
import { plainOf, wordEdit, type InchBox, type PieceNode } from "@agentic-office/service/ao/deck";
import { beforeAfter, change, q, sameInch, type At, type Change, type Problem } from "./change.ts";
import { noSize, TEXT_SIZE } from "./departs.ts";
import { unwrittenFacts } from "./unwritten-facts.ts";
import { headTitle } from "./chart-head.ts";
import { chartChanges } from "./diff-chart.ts";
import { cellColourChanges, movesOf } from "./diff-cells.ts";
import { chartLookChanges } from "./diff-chart-look.ts";
import { colourChanges, coloursGone, coloursStay } from "./diff-colours.ts";
import { boxChanges, type ParaBase } from "./diff-paras.ts";
import { rowAdds } from "./diff-row.ts";
import { tableChanges, type CellBase } from "./diff-table.ts";
import { tableBox, tableHeight, tableWidths } from "./diff-table-box.ts";
import { withEmphasis } from "./emphasis.ts";
import { putBacks, putsBack } from "./put-back.ts";
import type { UsualBack } from "./usual-colours.ts";

export interface PieceCtx {
  readonly file: string;
  readonly slide: string;
  /** Each piece's name in the file, by anchor: what an op's expect names it by. */
  readonly names: ReadonlyMap<string, string>;
  readonly paras: ReadonlyMap<string, ParaBase>;
  readonly gone: ReadonlySet<string>;
  /** Anchors of the pieces that are members of a group. */
  readonly members: ReadonlySet<string>;
  /** Each table cell of the base, by anchor. */
  readonly cells: ReadonlyMap<string, CellBase>;
  /** Each cell anchor on a row line of the folder now, with the piece the line is under (diff-table.ts cellsUnder). */
  readonly cellsNow: ReadonlyMap<string, string>;
  /** deck.md's usual colours of a text piece, `words X on Y`, which a line that names none has. */
  readonly usual: string | null;
  /** What a line that names no colours asks of a piece whose line names some, by its anchor (usual-colours.ts). */
  readonly usualBacks: Readonly<Record<string, UsualBack>>;
  /** What deck.md says is behind a text piece with no fill of its own, which a new line's fill is told from. */
  readonly behind: string | null;
}

/** A table line's fact when its first row is not marked as the header row. */
const UNMARKED = /\bno header row marked\b/u;

/**
 * A piece whose words the base holds on lines under it, written in the one-line form with no line left under it: its
 * first paragraph gone from the folder takes the words, so they are an edit of it, not words after a `: ` it lacks.
 */
function oneLine(c: PieceCtx, base: PieceNode, now: PieceNode): PieceNode {
  if (now.text === null || base.text !== null || base.paras.length === 0 || now.paras.length > 0)
    return now;
  const first = base.paras.find((x) => x.anchor !== null && c.gone.has(x.anchor));
  const para = { anchor: first?.anchor ?? null, level: first?.level ?? 0 };
  return {
    ...now,
    text: null,
    paras: [{ ...para, text: now.text, line: now.line, unbulleted: false }],
  };
}

/**
 * A piece whose words the base holds on its line, written with none there and new lines under it: the first takes the
 * words' place, an edit of its one paragraph, and the others follow it.
 */
function linesUnder(base: PieceNode, now: PieceNode): PieceNode {
  const [first, ...rest] = now.paras;
  if (base.text === null || base.paras.length > 0 || now.text !== null) return now;
  if (first === undefined || first.anchor !== null) return now;
  return { ...now, text: first.text, paras: rest };
}

/** `held`: the paragraphs deleted under the piece that the save does not delete, since its words are refused. */
function ownWords(
  c: PieceCtx,
  a: string,
  at: At,
  base: PieceNode,
  now: PieceNode,
  held: readonly string[],
  problems: Problem[],
): Change[] {
  // An empty placeholder's line has no words and no `: `: words written after one fill it.
  const empty =
    base.text === null && base.paras.length === 0 && base.rows.length === 0 && base.chart === null;
  const was = base.text ?? (empty ? "" : null);
  // Words taken off the line with no line under it to take them stay, and the receipt says so.
  if (now.text === null && was !== null && was !== "" && now.paras.length === 0) {
    problems.push({
      at,
      why: `{${a}} keeps its words ${q(was)}: a piece's words stand after its line's \`: \` or on lines under it; delete its line to delete the piece`,
    });
    return [];
  }
  if (now.text === null || was === now.text) return [];
  // A piece whose words are on lines under it, or that holds none, takes no words after its line's `: `.
  if (was === null) {
    const back =
      held.length === 0
        ? ""
        : `; ${held.map((h) => `{${h}}`).join(" and ")}, deleted under it, ${held.length === 1 ? "is" : "are"} not deleted either`;
    problems.push({
      at,
      why:
        base.paras.length > 0
          ? `{${a}}'s words are on the lines under it, not after its line's \`: \`: write ${q(now.text)} on a line of its own under it, indented as those are${back}`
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
    // The line's place and size where it changes them, as written and as the file holds them.
    const sides = (m: InchBox): [string, string] => [
      mx || my ? `x ${m.x.toFixed(2)} y ${m.y.toFixed(2)}` : "",
      wide || tall ? `w ${m.w.toFixed(2)} h ${m.h.toFixed(2)}` : "",
    ];
    const [place, sized] = sides(n);
    const said = [place && `moved to ${place}`, sized && `sized to ${sized}`].filter((x) => x !== "");
    const op = { ...target, ...move, ...size };
    const moved = change(at, `{${a}} ${said.join(", ")}`, "deck.place", op, [a], c.slide);
    out.push({ ...moved, was: sides(b).filter((x) => x !== "").join(" ") });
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
 * colours (diff-colours.ts). A fact the folder shows only is named where the line gains it (unwritten-facts.ts). A
 * table's `widths` and w go after its columns change (pieceChanges, diff-table-box.ts).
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
  problems.push(...unwrittenFacts(a, at, base, now));
  return [
    ...sizeChange(c, a, at, base, now, problems),
    ...colourChanges(at, target, { base, now, usual: c.usual, back: c.usualBacks[a] }, problems),
    ...cellColourChanges(at, target, { base, now, moves: movesOf(a, c.cells, c.cellsNow) }, problems),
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
  // A size deleted alone takes none away: the text keeps it, which the line not written says.
  if (is === undefined && was !== undefined && base.chart === null && !putsBack(base, now))
    problems.push({
      at,
      why: `{${a}} stays ${was}: a deleted size sets none; write \`text N pt\` on its line with the size it should have`,
    });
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
    problems.push({ at, why: noSize(is, "text 24 pt") });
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
  out.push(...putBacks(at, { ...target, slide: c.slide }, base, now, problems));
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

/** The changes of one piece that stays; members are compared on their own. */
export function pieceChanges(
  c: PieceCtx,
  base: PieceNode,
  written: PieceNode,
  problems: Problem[],
): Change[] {
  const a = base.anchor ?? "";
  const at = { file: c.file, line: written.line };
  const now = linesUnder(base, oneLine(c, base, written));
  // Words refused while lines under the piece are deleted: neither is written, so the piece stays as the file holds it.
  const refused = now.text !== null && base.text === null && base.paras.length > 0;
  const held = refused
    ? base.paras.flatMap((x) => (x.anchor !== null && c.gone.has(x.anchor) ? [x.anchor] : []))
    : [];
  // Neither those nor the paragraph the one-line form's words edit is deleted.
  const kept = new Set([...held, ...now.paras.flatMap((x) => (x.anchor === null ? [] : [x.anchor]))]);
  const boxCtx = {
    file: c.file,
    slide: c.slide,
    box: a,
    paras: c.paras,
    gone: kept.size === 0 ? c.gone : new Set([...c.gone].filter((x) => !kept.has(x))),
    whole: false,
    notes: false,
  };
  const from = problems.length;
  const table = { anchor: a, expect: c.names.get(a) ?? "", slide: c.slide };
  const changes = [
    ...ownWords(c, a, at, base, now, held, problems),
    ...(base.box !== null && now.box !== null
      ? boxMove(
          c,
          a,
          at,
          base.box,
          tableBox(base, now.box),
          /\bpicture\b/u.test(base.label),
        )
      : []),
    ...looks(c, a, at, base, now, problems),
    // A group holds no paragraphs: its new lines add pieces to a row of its members.
    ...(base.members.length > 0
      ? rowAdds(c, base, now, problems)
      : boxChanges(boxCtx, base.paras, now.paras, problems)),
    ...(base.rows.length > 0
      ? tableChanges({ ...c, table: a, piece: base, now }, base.rows, now.rows, problems)
      : []),
    ...tableWidths(table, at, base, now, problems),
    ...tableHeight(table, at, base, now),
    ...charts(c, a, base, now, problems),
  ];
  if (changes.length === 0 && problems.length === from && coloursGone(base, now))
    problems.push(coloursStay(at, a, base));
  return changes;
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
  const chart = headTitle(c.file, base, now, now.chart, problems);
  return [
    ...chartChanges({ ...ctx, alt: base.alt?.text ?? "" }, base.chart, chart, problems),
    ...chartLookChanges(ctx, base.chart, now.chart, problems),
  ];
}
