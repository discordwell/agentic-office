// One piece of a slide compared with the base: its own words, its box, its alt text, a departure's ⚑ line
// deleted (match), its header row, then its paragraphs, rows and chart.
import {
  plainOf,
  wordEdit,
  type InchBox,
  type ParaNode,
  type PieceNode,
  type SlideSize,
} from "@agentic-office/service/ao/deck";
import { boxMove } from "./box-move.ts";
import { afterWords, change, q, sameInch, type At, type Change, type Problem } from "./change.ts";
import { imageAsked, newImage, type ImageCtx } from "./new-image.ts";
import { fillsPlace, pictureInPlace } from "./place-picture.ts";
import { chartParas } from "./chart-strays.ts";
import { factsAsked, nothingAsked, sameKind } from "./facts.ts";
import { charts } from "./chart-piece.ts";
import { sizeChange } from "./diff-size.ts";
import { cellColourChanges, movesOf } from "./diff-cells.ts";
import { colourChanges } from "./diff-colours.ts";
import { behindAt } from "./new-piece.ts";
import { boxChanges, BULLET, bulletAsked, bulletChange, type ParaBase, typedBullet } from "./diff-paras.ts";
import { rowAdds } from "./diff-row.ts";
import { tableChanges, type CellBase } from "./diff-table.ts";
import { tableBox, tableHeight, tableWidths } from "./diff-table-box.ts";
import { cropChanges, cropGiven } from "./diff-crop.ts";
import { boxLooks } from "./diff-outline.ts";
import { tableLines } from "./diff-table-lines.ts";
import { withEmphasis } from "./emphasis.ts";
import type { CodedColumn } from "./states.ts";
import { wordsChanged } from "./links.ts";
import { fontChanges } from "./diff-font.ts";
import { paraChanges } from "./diff-para.ts";
import { linkChanges, linkIn } from "./piece-link.ts";
import { isEmpty } from "./placeholder-form.ts";
import { putBacks } from "./put-back.ts";
import type { CopiedCells } from "./repeats.ts";
import type { UsualBack } from "./usual-colours.ts";

export interface PieceCtx extends ImageCtx {
  readonly file: string;
  /** Each piece's name in the file, by anchor: what an op's expect names it by. */
  readonly names: ReadonlyMap<string, string>;
  readonly paras: ReadonlyMap<string, ParaBase>;
  readonly gone: ReadonlySet<string>;
  /** The slide's pieces as its file has them now. */
  readonly standing: readonly PieceNode[];
  readonly size: SlideSize | null;
  /** The pieces that are members of a group, each with the groups that hold it, the nearest first. */
  readonly members: ReadonlyMap<string, readonly string[]>;
  /** The slide's groups that this save moves or sizes on their own lines (box-move.ts). */
  readonly groupsMoved?: ReadonlySet<string>;
  /** Each table cell of the base, by anchor. */
  readonly cells: ReadonlyMap<string, CellBase>;
  /** Each cell anchor on a row line of the folder now, with the piece the line is under (diff-table.ts cellsUnder). */
  readonly cellsNow: ReadonlyMap<string, string>;
  /** The anchors that stand on lines where none is read (still-typed.ts). */
  readonly typed: ReadonlySet<string>;
  /** The cells a new row's or column's were copied from with their anchors (repeats.ts). */
  readonly copied: CopiedCells;
  /** The columns of the base's tables whose cells' colours go with their words (states.ts). */
  readonly coded: readonly CodedColumn[];
  /** deck.md's usual colours of a text piece, `words X on Y`, which a line that names none has. */
  readonly usual: string | null;
  /** What a line that names no colours asks of a piece whose line names some, by its anchor (usual-colours.ts). */
  readonly usualBacks: Readonly<Record<string, UsualBack>>;
  /** What deck.md says is behind a text piece with no fill of its own, which a new line's fill is told from. */
  readonly behind: string | null;
  /** The colours behind the slides' placeholders that have no fill of their own, by the placeholder's name. */
  readonly grounds: Readonly<Record<string, readonly string[]>>;
  /** The text pieces with a fill of their own; null where the folder does not say. */
  readonly filled: ReadonlySet<string> | null;
  /** Every ⚑ line the folder showed, by its words (line-says.ts). */
  readonly flags: ReadonlySet<string>;
  /** Each layout's placeholders, by its name. */
  readonly layouts: Readonly<Record<string, readonly string[]>>;
}

/** A table line's fact when its first row is not marked as the header row. */
const UNMARKED = /\bno header row marked\b/u;

/**
 * A piece's line that ends in a bare `:` over lines of its own gives no words: they are on those lines, as on a new
 * piece's, and the folder shows the line with no colon.
 */
function noBareColon(base: PieceNode, now: PieceNode): PieceNode {
  const [first] = now.paras;
  if (now.text !== "" || first === undefined) return now;
  return base.text === null || first.anchor === null ? { ...now, text: null } : now;
}

/**
 * A piece whose words the base holds on lines under it, written with words on its own line and none of those left under
 * it: its first paragraph gone from the folder takes them, so they are an edit of it, not words after a `: ` it lacks,
 * and new lines under it follow.
 */
function oneLine(c: PieceCtx, base: PieceNode, now: PieceNode): PieceNode {
  if (now.text === null || base.text !== null || base.paras.length === 0) return now;
  if (now.paras.some((x) => x.anchor !== null) || !(now.paras.length === 0 || base.paras.every((x) => x.anchor === null || c.gone.has(x.anchor)))) return now;
  const first = base.paras.find((x) => x.anchor !== null && c.gone.has(x.anchor));
  const para = { anchor: first?.anchor ?? null, level: first?.level ?? 0 };
  return {
    ...now,
    text: null,
    paras: [{ ...para, text: now.text, line: now.line, unbulleted: false, number: null }, ...now.paras],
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

/**
 * `lead`: the new line whose words the piece's line takes; `held`: the paragraphs deleted under the piece that the save
 * does not delete, since its words are refused.
 */
function ownWords(
  c: PieceCtx,
  a: string,
  at: At,
  base: PieceNode,
  now: PieceNode,
  lead: ParaNode | undefined,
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
  if (fillsPlace(base, now)) {
    const put = pictureInPlace(at, { anchor: a, slide: c.slide, after: null }, now, problems);
    return put === null ? [] : [put];
  }
  const image = imageAsked(c, base, now);
  if (image !== null) return [newImage(at, { anchor: a, expect: c.names.get(a) ?? "", slide: c.slide, size: c.size, onlyAsked: c.onlyAsked }, image, base, now)];
  if (now.text === null || (was === now.text && lead?.bulleted !== true)) return [];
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
  // A bullet typed before the words is the paragraph's, whichever line they stand on.
  const { bullet, words } = was.startsWith(BULLET) ? { bullet: false, words: now.text } : typedBullet(now.text);
  const asked = lead === undefined ? (bullet ? { bullet: BULLET } : {}) : bulletAsked(lead, c.paras);
  if (was === "")
    return [
      change(
        at,
        `{${a}}: ${q(now.text)}`,
        "doc.insert",
        { anchor: a, where: "start", blocks: [{ text: words, ...asked }] },
        [a],
        c.slide,
      ),
    ];
  const given = asked.bullet === BULLET ? [bulletChange(at, a, BULLET, "given its bullet", c.names.get(a) ?? "", c.slide)] : [];
  if (words === was) return given;
  const edited = withEmphasis(at, a, c.slide, [was, words], [
    change(
      at,
      `{${a}}: ${wordsChanged(was, words)}`,
      "doc.edit",
      { anchor: a, ...wordEdit(was, words) },
      [a],
      c.slide,
    ),
  ]);
  return [...given, ...edited];
}

/**
 * A piece line's facts from its departures (departs.ts): a new `text N pt` or `font X` sets the piece's text size or
 * typeface, one taken off the line goes from the piece (own-looks.ts), a table's
 * `cell fills` and `cell text` its cells' colours (diff-cells.ts), and a new `words X on Y` or `fill X` its own
 * colours (diff-colours.ts). A fact no save writes there never comes here (facts.ts). A table's `widths` and w go
 * after its columns change (pieceChanges, diff-table-box.ts).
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
    ...linkChanges(at, { ...target, name: `{${a}}` }, linkIn(base.facts), linkIn(now.facts)),
    ...fontChanges(c, a, at, base, now, problems),
    ...paraChanges(c, a, at, base, now, problems),
    ...colourChanges(at, target, { base, now, usual: c.usual, back: c.usualBacks[a], behind: behindAt(c, base.label), filled: c.filled?.has(a) }, problems),
    ...boxLooks(at, target, base, now, problems),
    ...cropChanges(at, target, base, now, problems, imageAsked(c, base, now) !== null),
    ...tableLines(target, at, base, now, problems),
    ...cellColourChanges(at, target, { base, now, moves: movesOf(a, c.cells, c.cellsNow) }, problems),
  ];
}

/**
 * What a line with no anchor asks, beside its words, of the empty placeholder `slot` it fills: the facts it names and
 * its box; what it does not name stays. A fact not written leaves the words written, so no line is kept for it.
 */
export function filledLooks(c: PieceCtx, slot: PieceNode, line: PieceNode, problems: Problem[]): Change[] {
  const [a, at] = [slot.anchor ?? "", { file: c.file, line: line.line }];
  const stay = slot.facts.filter((f) => !line.facts.some((x) => sameKind(f, x)));
  const own: Problem[] = [];
  const { now } = factsAsked(a, at, slot, { ...line, facts: [...stay, ...line.facts] }, own);
  const out = [
    ...(slot.box !== null && line.box !== null ? boxMove(c, at, slot, slot.box, line.box, cropGiven(slot, line)) : []),
    ...factChanges(c, a, at, slot, now, own),
  ];
  problems.push(...own.map((x) => ({ ...x, at: { file: c.file, line: null } })));
  return out;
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
  // The alt text of a new image goes with it.
  if (nowAlt !== null && nowAlt !== (base.alt?.text ?? "") && imageAsked(c, base, now) === null && !fillsPlace(base, now))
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
  out.push(...putBacks(at, { ...target, slide: c.slide, flags: c.flags }, base, now, problems));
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
  const lines = oneLine(c, base, noBareColon(base, written));
  const under = linesUnder(base, lines);
  const lead = under === lines ? undefined : lines.paras[0];
  const from = problems.length;
  const { now, measured } = factsAsked(a, at, base, under, problems);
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
  const table = { anchor: a, expect: c.names.get(a) ?? "", slide: c.slide };
  const changes = [
    ...ownWords(c, a, at, base, now, lead, held, problems),
    ...(base.box !== null && now.box !== null
      ? boxMove(c, at, base, base.box, tableBox(base, now.box), cropGiven(base, now))
      : []),
    ...looks(c, a, at, base, now, problems),
    // A group holds no paragraphs: its new lines add pieces to a row of its members.
    ...(base.members.length > 0
      ? rowAdds(c, base, now, problems)
      : boxChanges(
          boxCtx,
          base.paras,
          base.chart === null ? now.paras : chartParas(c.file, now, problems),
          problems,
        )),
    ...(base.rows.length > 0
      ? tableChanges({ ...c, table: a, piece: base, now }, base.rows, now.rows, problems)
      : []),
    ...tableWidths(table, at, base, now, problems),
    ...tableHeight(table, at, base, now),
    ...charts(c, a, base, now, problems),
  ];
  if (changes.length === 0 && problems.length === from)
    problems.push(...nothingAsked(a, at, base, now, measured));
  return isEmpty(base) && !isEmpty(now) ? afterWords(changes) : changes;
}
