// One slide that stays, its file compared with the base: each piece that stays (pieceChanges), each piece gone from the
// whole folder (doc.delete), new blocks (blocks.ts), the order of its pieces' lines (the slide's reading order,
// deck.place order), its notes, and a new layout with where its placeholders go.
import { allPieces, type PieceNode, type SlideDoc, type Stray } from "@agentic-office/service/ao/deck";
import { afterWords, change, q, unanchored, type Change, type Problem } from "./change.ts";
import { blockLines, newBlocks } from "./blocks.ts";
import { groupsMoved } from "./box-move.ts";
import { boxChanges, bulletAsked, keptInOrder, type ParaBase } from "./diff-paras.ts";
import { filledLooks, pieceChanges, type PieceCtx } from "./diff-piece.ts";
import { COMES, FOOT, relaidWhy, standsWhy } from "./comes.ts";
import { misplaced } from "./misplaced.ts";
import { arrowAsked } from "./arrow-asked.ts";
import { isConnector } from "./arrows.ts";
import { boxesMade, holdsWhy, notTaken, placeholderMade, shapeWhy } from "./placeholders.ts";
import { formFill, formsOwn, isEmpty, overEmpty, picturesPlaced } from "./placeholder-form.ts";
import { nameOf } from "./kinds.ts";
import { shiftsRefused } from "./shifts.ts";
import { noLayout } from "./layout-name.ts";
import { labelWhys, layoutNow } from "./line-says.ts";
import { namesShape } from "./new-shape.ts";
import { shapeCopy } from "./shape-copy.ts";
import type { ShapeLooks } from "./shape-looks.ts";
import { heldBack, waitingForNew } from "./replaces.ts";
import { inLineOrder, withCopied } from "./stacking.ts";
import { FIELD_WHY, typesNumber, wordsKept } from "./typed-field.ts";
import { anchorsUnder } from "./waits.ts";
import { elsewhere, type Homes } from "./elsewhere.ts";
import { wholeCopies, type WholeCtx } from "./whole-copy.ts";

export interface SlideCtx extends PieceCtx, WholeCtx {
  /** Where each piece is now, by anchor: the file it is in. */
  readonly piecesNow: ReadonlyMap<string, string>;
  /** The pieces whose lines stand on a new or a copied slide's file, by anchor. */
  readonly onNew: ReadonlySet<string>;
  /** Each base piece's slide, by anchor. */
  readonly homes: Homes;
  readonly title: string | null;
  /** The slide number, date and footer placeholders each layout places; null where the base does not say. */
  readonly footers: Readonly<Record<string, readonly string[]>> | null;
  /** The base's slides' files that hold a piece of each kind, by its name (placeholders.ts `kindsHeld`). */
  readonly held: ReadonlyMap<string, readonly string[]>;
  /** The deck's own looks of its shapes (shape-looks.ts). */
  readonly looks: ShapeLooks;
  /** The words deck.md's `footer:` gives every footer, as this save leaves it. */
  readonly footer: string;
}

/**
 * Each piece on no line of the folder now; a group's members go with it, so only a staying group's are named. A piece
 * whose paragraphs moved to another goes after the slides' other ops, since its delete takes its paragraphs with it.
 * A piece whose line is on another slide's file stays: that line is refused there (elsewhere.ts). One whose line, or a
 * member's, is on a new slide's file waits for that line, which a new slide may take or refuse.
 */
function deletions(c: SlideCtx, base: SlideDoc): Change[] {
  const out: Change[] = [];
  const visit = (ps: readonly PieceNode[]): void => {
    for (const p of ps) {
      const a = p.anchor ?? "";
      const where = c.piecesNow.get(a);
      // Its paragraphs and cells on other lines now, which those lines take elsewhere, and its members written out
      // of it on this slide's lines (regrouped).
      const moved = allPieces([p]).flatMap((x) => [
        ...x.paras.flatMap((r) => (r.anchor !== null && !c.gone.has(r.anchor) ? [r.anchor] : [])),
        ...x.rows.flatMap((r) =>
          r.cells.flatMap((y) => (y.anchor !== null && c.cellsNow.has(y.anchor) ? [y.anchor] : [])),
        ),
        ...(x === p || x.anchor === null || c.piecesNow.get(x.anchor) !== c.file ? [] : [x.anchor]),
      ]);
      const waits = [...moved, ...allPieces([p]).flatMap((x) => (c.onNew.has(x.anchor ?? "") ? [x.anchor ?? ""] : []))];
      if (where === undefined)
        out.push({
          ...change(
            { file: c.file, line: p.line },
            // A line still there with nothing after it is a place left empty (blank-fields.ts).
            `{${a}} ${p.label} ${c.lines.some((l) => l.startsWith(`{${a}} `)) ? "left out, as it is empty" : "deleted"}`,
            "doc.delete",
            { anchor: a, expect: c.names.get(a) ?? p.label },
            [a],
            c.slide,
            moved.length > 0 ? "" : null,
          ),
          ...(waits.length > 0 ? { waits } : {}),
        });
      else visit(p.members);
    }
  };
  visit(base.pieces);
  return out;
}

/** Each anchored piece's group, by anchor: the group whose member line it is, or null at the slide's top level. */
const groupsOf = (ps: readonly PieceNode[], group: string | null = null): Map<string, string | null> =>
  new Map(
    ps.flatMap((p) =>
      p.anchor === null ? [] : [[p.anchor, group] as const, ...groupsOf(p.members, p.anchor)],
    ),
  );

/**
 * Each piece whose lines are written out of its group, into one, or into another: a save moves no piece between
 * groups, so its lines are named, and hold the piece, which its group's deletion then waits for.
 */
function regrouped(file: string, base: SlideDoc, now: SlideDoc, problems: Problem[]): void {
  const [was, is] = [groupsOf(base.pieces), groupsOf(now.pieces)];
  for (const p of allPieces(now.pieces)) {
    const a = p.anchor ?? "";
    const [from, to] = [was.get(a), is.get(a) ?? null];
    if (from === undefined || from === to) continue;
    const [what, back] =
      from === null
        ? [`no member of the group {${to ?? ""}}`, "at the slide's top level"]
        : [`a member of the group {${from}}`, `under the group's line {${from}}, as its other members`];
    problems.push({
      at: { file, line: p.line, lines: blockLines([p]) },
      why: `{${a}} is ${what}: a save moves no piece out of its group or into one: write its lines back ${back}, or delete them and write a new piece with its words where it goes`,
      holds: anchorsUnder([p]),
    });
  }
}

/** The lines a person moved, told by the one each now stands after: `{a1b2c3} now read after {d4e5f6}`. */
function movedSaid(moved: readonly string[], order: readonly string[]): string {
  const [first, ...more] = moved;
  const before = order[order.indexOf(first ?? "") - 1];
  if (more.length > 0) return `${moved.map((a) => `{${a}}`).join(", ")} now read in their lines' order`;
  return `{${first ?? ""}} now read ${before === undefined ? "first" : `after {${before}}`}`;
}

/** The top-level pieces in the order of their lines, where one moved: one op, which lists all from the first that moved. */
function readingOrder(c: SlideCtx, base: SlideDoc, now: SlideDoc): Change[] {
  const nowOrder = now.pieces.flatMap((p) => (p.anchor === null ? [] : [p.anchor]));
  const baseIndex = new Map(base.pieces.map((p, i) => [p.anchor ?? "", i] as const));
  const staying = nowOrder.filter((a) => baseIndex.has(a));
  const kept = keptInOrder(staying.map((a) => baseIndex.get(a) ?? 0));
  if (kept.size === staying.length) return [];
  const moved = staying.filter((_, i) => !kept.has(i));
  const listed = staying.slice(staying.indexOf(moved[0] ?? ""));
  return [
    change(
      { file: c.file, line: now.pieces.find((p) => p.anchor === moved[0])?.line ?? null },
      movedSaid(moved, staying),
      "deck.place",
      { targets: listed.map((a) => ({ anchor: a, expect: c.names.get(a) ?? "" })), order: "listed" },
      listed,
      c.slide,
    ),
  ];
}

/** A new layout, with each placeholder piece whose name changed put in the placeholder it now names. */
function relayout(c: SlideCtx, base: SlideDoc, now: SlideDoc, problems: Problem[]): Change[] {
  const to = now.head?.layout ?? null;
  if (to === null || to === base.head?.layout) return [];
  const at = { file: c.file, line: 1 };
  const places = c.layouts[to];
  if (places === undefined) {
    problems.push({ at, why: noLayout(c.layouts, to) });
    return [];
  }
  const put: Record<string, string> = {};
  for (const p of now.pieces) {
    const b = base.pieces.find((x) => x.anchor === p.anchor);
    const [was, is] = [b?.label.split(" · ")[0], p.label.split(" · ")[0]];
    if (p.anchor !== null && is !== undefined && was !== is && places.includes(is))
      put[p.anchor] = is;
  }
  const where = Object.entries(put)
    .map(([a, ph]) => `{${a}} to ${ph}`)
    .join(", ");
  return [
    change(
      at,
      `layout "${base.head?.layout ?? ""}" → "${to}"${where === "" ? "" : `, ${where}`}`,
      "deck.slides",
      { layout: c.slide, expect: titleIn(now, base, c.title), to, put },
      [c.slide],
      c.slide,
    ),
  ];
}

function notesChanges(c: SlideCtx, base: SlideDoc, now: SlideDoc, problems: Problem[]): Change[] {
  const box = base.notes?.anchor ?? null;
  if (box === null) return [];
  const { file, slide, paras, gone } = c;
  const ctx = { file, slide, box, paras, gone, whole: false, notes: true };
  return boxChanges(ctx, base.notes?.paras ?? [], now.notes?.paras ?? [], problems);
}

/** The base's empty placeholder that a line `label: words` with no anchor fills. */
const emptySlot = (base: SlideDoc, label: string): PieceNode | undefined =>
  base.pieces.find((b) => b.anchor !== null && b.label.split(" · ")[0] === label && isEmpty(b));

/**
 * A new line `title: words` on a slide that stays: the words of the slide's empty placeholder of that name, as a new
 * slide's line gives them; on a slide that keeps its layout and lacks that placeholder, the placeholder made with them
 * (placeholders.ts). When the head line's new layout has one, the relayout adds it empty, so the save's next pass
 * writes it.
 * `base` holds the base's pieces the file still names; `whole`, all of them.
 */
function placeholderFill(
  c: SlideCtx,
  base: SlideDoc,
  whole: SlideDoc,
  now: SlideDoc,
  p: PieceNode,
  going: ReadonlySet<string>,
  problems: Problem[],
): Change[] {
  const at = { file: c.file, line: p.line, lines: blockLines([p]) };
  const slot = emptySlot(base, p.label);
  const texts = [p.text ?? "", ...p.paras.map((x) => x.text)].filter((x, i) => i > 0 || x !== "");
  const to = now.head?.layout ?? base.head?.layout ?? null;
  const relaid = to !== base.head?.layout;
  // The slide's own one, whose line is deleted while a line holds its words, stays until that line is written.
  const own = whole.pieces.find(
    (x) => x.anchor !== null && x.label.split(" · ")[0] === p.label && !base.pieces.includes(x),
  );
  const held = own !== undefined && anchorsUnder([own]).some((a) => a !== own.anchor && !c.gone.has(a));
  if (slot?.anchor == null && texts.length > 0 && !relaid && held) {
    problems.push({ at, why: holdsWhy(p.label, own.anchor ?? "") });
    return [];
  }
  const into = { file: c.file, slide: c.slide, after: null, behind: c.behind, pieces: now.pieces };
  const has = (c.layouts[to ?? ""] ?? []).includes(p.label);
  const built = formFill(into, p, { slot, relaid: relaid ? (has ? "has" : "lacks") : null }, problems);
  if (built !== null) return built;
  if (slot?.anchor == null && (texts.length > 0 || FOOT.has(p.label)) && !relaid) {
    const made = placeholderMade(c, base, now, p, going, problems);
    if (typeof made !== "string") return made;
    problems.push({ at, why: made });
    return [];
  }
  // A slide's own number, date or footer stays under a layout that places one (placeholders.ts comesBack) and goes
  // with a layout the new one places none of.
  if (relaid && COMES.has(p.label) && c.footers !== null && !(c.footers[to ?? ""] ?? []).includes(p.label)) {
    const own = whole.pieces.some((x) => x.label.split(" · ")[0] === p.label);
    problems.push({ at, why: relaidWhy(p.label, to ?? "", c.layouts, own) });
    return [];
  }
  if (relaid && has && slot?.anchor == null) {
    // A place its line leaves empty asks nothing: the layout adds it so.
    const waits = { at, why: `it is written once this slide has its new layout "${to ?? ""}"`, later: "layout" as const };
    if (texts.length > 0 || p.rows.length > 0) problems.push(waits);
    return [];
  }
  if (slot?.anchor == null || texts.length === 0) {
    // Rows under a placeholder's name: a table's whose anchor the line lost, else a new table's, which only a `table`
    // line makes, taking the largest free part of an empty placeholder.
    const table = ["table", ...p.facts.filter((f) => !/^table\b/u.test(f))].join(" · ");
    const under = anchorsUnder([p]);
    const lost = whole.pieces.find((x) => x.anchor !== null && anchorsUnder([x]).some((a) => under.includes(a)));
    const empty = slot?.anchor == null ? "" : `, which takes the largest free part of the empty ${p.label} placeholder`;
    problems.push({
      at,
      why: COMES.has(p.label)
        ? standsWhy(p.label)
        : lost !== undefined
          ? `the rows under this line are those of {${lost.anchor ?? ""}}: write its anchor back at the line's start, \`{${lost.anchor ?? ""}} ${p.label} · …\`, to change it`
          : p.rows.length > 0
            ? `a new table on a slide that stands is a \`table\` line with its rows under it${empty}: write \`${table}\` in place of this line`
            : `this slide has no empty ${p.label} placeholder to take the words: write them on the line of the piece that holds them, change the slide's layout on its head line, or write a text box`,
    });
    return [];
  }
  const blocks = [
    ...(p.text === null || p.text === "" ? [] : [{ text: p.text, level: 1 }]),
    ...p.paras.map((x) => ({ text: x.text, level: x.level, ...bulletAsked(x, c.paras) })),
  ];
  return [
    change(
      at,
      `{${slot.anchor}} ${p.label}: ${q(texts.join(" / "))}`,
      "doc.insert",
      { anchor: slot.anchor, where: "start", blocks },
      [slot.anchor],
      c.slide,
    ),
    ...afterWords(filledLooks(c, slot, p, problems)),
  ];
}

/**
 * Why a line is not read: one a paragraph's anchor heads says so, with the line to write for its words; a slide
 * number, date or footer line of another slide's, beside this slide's own, is to delete; one any other anchor the deck
 * lacks heads is a new piece's, whose anchor is to delete.
 */
function strayWhy(c: SlideCtx, doc: SlideDoc, s: Stray): string {
  const a = s.piece?.anchor ?? null;
  const para = a === null ? undefined : c.paras.get(a);
  const label = s.piece?.label.split(" · ")[0] ?? "";
  const own = COMES.has(label)
    ? doc.pieces.find((p) => p.anchor !== null && p.anchor !== a && p.label.split(" · ")[0] === label)
    : undefined;
  if (own !== undefined)
    return `${s.why}: this slide's own ${label} is {${own.anchor ?? ""}}, on line ${own.line}: delete this line`;
  if (s.piece === undefined || a === null) return s.why;
  if (para === undefined) return `${s.why}: a new piece's line has no anchor: ${unanchored(a ?? "")}`;
  const words = s.piece.text ?? s.piece.paras[0]?.text ?? para.text;
  const write = (c.layouts[doc.head?.layout ?? ""] ?? []).includes(label)
    ? `write \`${label}: ${words}\` with no anchor in its place`
    : "write the line with no anchor";
  return `{${a ?? ""}} is the anchor of a paragraph, not of a piece: ${write}, and delete the paragraph's line to take its words out of {${para.box}}`;
}

/** The slide without the pieces whose lines a placeholder op writes, or names as not written, whole. */
const without = (doc: SlideDoc, done: ReadonlySet<string>): SlideDoc =>
  done.size === 0 ? doc : { ...doc, pieces: doc.pieces.filter((p) => !done.has(p.anchor ?? "")) };

/** Whether a piece of `p`'s kind is among those the save copies here whole, on a line above it. */
const kindComes = (taken: ReturnType<typeof wholeCopies>, folder: SlideDoc, p: PieceNode): boolean =>
  taken.copies.length > 0 &&
  folder.pieces.some((x) => x.line < p.line && nameOf(x) === nameOf(p) && taken.copies.some((k) => k.at.line === x.line));

const comesWhy = (name: string): string =>
  `it is written as a copy of the ${name} whose lines stand above it, once that is on the slide`;

export function slideChanges(
  c: SlideCtx,
  whole: SlideDoc,
  folder: SlideDoc,
  problems: Problem[],
): Change[] {
  const taken = wholeCopies(c, elsewhere(c.file, c.slide, folder, c.homes, problems));
  const formed = formsOwn(whole, shiftsRefused(c.file, misplaced(c.file, whole, taken.now, problems), problems));
  const mine = overEmpty(whole, picturesPlaced(whole, formed, c.layouts));
  // An empty placeholder a form is typed over is here too (overEmpty), and not deleted.
  const here = new Map([...mine.pieces.flatMap((p) => (p.anchor === null ? [] : [[p.anchor, c.file] as const])), ...c.piecesNow]);
  // A placeholder whose line this save deletes holds no place and takes no words: a box or a new line may take its place.
  const stays = new Set(mine.pieces.map((p) => p.anchor));
  const kept = { ...whole, pieces: whole.pieces.filter((p) => stays.has(p.anchor)) };
  const boxes = boxesMade(c, kept, mine, problems);
  const [base, now] = [without(whole, boxes.done), without(mine, boxes.done)];
  const nowPieces = new Map(allPieces(now.pieces).map((p) => [p.anchor ?? "", p] as const));
  const staying = allPieces(base.pieces).flatMap((b) => {
    const n = nowPieces.get(b.anchor ?? "");
    return n === undefined ? [] : [[b, n] as const];
  });
  const from = problems.length;
  // A line that names no placeholder is a copy of a shape above it (shape-copy.ts), a shape of its own by its name
  // (new-shape.ts), or a piece a save does not add, refused here, holding what it replaces. The copies go last line first, as each is drawn right in
  // front of the piece above its line.
  const copies: Change[] = [];
  const shapes: PieceNode[] = [];
  const named = now.pieces.filter((p) => {
    if (p.anchor !== null || p.kind !== "placeholder") return false;
    const why = shapeWhy(c.layouts, p, c.held.get(nameOf(p)) ?? [], whole);
    if (why === null) return true;
    const copy = shapeCopy(c, now, p, problems);
    const at = { file: c.file, line: p.line, lines: blockLines([p]) };
    if (copy !== null) copies.unshift(...copy);
    else if (kindComes(taken, folder, p)) problems.push({ at, why: comesWhy(nameOf(p)), later: "piece" });
    else if (namesShape(p, c.layouts)) shapes.push({ ...p, kind: "shape" });
    else problems.push(notTaken(at, p, c.held, why));
    return false;
  });
  const fresh = [...now.pieces.filter((p) => p.anchor === null && p.kind !== "placeholder"), ...shapes];
  // A line not read holds the words on it, which a deletion of them waits for.
  for (const s of now.strays)
    problems.push({
      at: { file: c.file, line: s.line, ...(s.piece?.anchor === null ? { lines: blockLines([s.piece]) } : {}) },
      why: strayWhy(c, now, s),
      ...(s.piece === undefined ? {} : { holds: anchorsUnder([s.piece]) }),
    });
  regrouped(c.file, base, now, problems);
  const own: Problem[] = [];
  const blocks = newBlocks({ ...{ file: c.file, slide: c.slide, after: null, behind: c.behind }, names: c.names, looks: c.looks, pieces: mine.pieces }, fresh, own);
  problems.push(...own);
  // A new piece not added: its line, or one of its block's, is refused, and no change adds it.
  const refused = fresh.filter(
    (p) =>
      own.some((q) => q.at.line === p.line || q.at.lines?.includes(p.line) === true) &&
      !blocks.some((x) => x.at.line === p.line),
  );
  const to = layoutNow(c.layouts, base, now);
  const led = { ...c, groupsMoved: groupsMoved(staying) };
  const changes = [
    ...taken.copies,
    ...staying.flatMap(([b, n]) => {
      if (isConnector(b.label))
        return [
          ...arrowAsked({ ...c, pieces: mine.pieces }, b, n, problems),
          ...pieceChanges(c, b, { ...n, text: null }, problems),
        ];
      const whys = labelWhys(c, b, n, to);
      problems.push(...whys);
      // The rows and series of a table or a chart whose line is refused for the piece it names stay with it.
      if (whys.length > 0 && ((b.rows.length > 0 && n.rows.length === 0) || (b.chart !== null && n.chart === null))) return [];
      if (!typesNumber(n, b)) return pieceChanges(led, b, n, problems);
      problems.push({ at: { file: c.file, line: n.line, lines: blockLines([n]) }, why: FIELD_WHY });
      return pieceChanges(c, b, wordsKept(n, b), problems);
    }),
    ...heldBack(c.file, base, deletions({ ...c, piecesNow: here }, base), refused, problems),
    ...notesChanges(c, base, now, problems),
    ...boxes.changes,
    ...named.flatMap((p) => placeholderFill(c, kept, whole, mine, p, boxes.done, problems)),
    ...readingOrder(c, base, now),
    ...copies,
    ...blocks,
    ...inLineOrder({ file: c.file, slide: c.slide, after: null }, withCopied(c.file, now.pieces.map((p) => shapes.find((x) => x.line === p.line) ?? p), folder.pieces, taken.copies)),
    ...relayout(c, base, now, problems),
  ];
  return waitingForNew(c.file, base, now, changes, problems, from);
}

/**
 * The slide's title as its file holds it now, which a slide op's expect names since the op runs after the save's word
 * edits and fills: its title piece's words, or a `title:` line's that fills `was`'s empty title placeholder; "untitled"
 * for an empty title piece; `base`, the base's title, for a slide with no title piece.
 */
export function titleIn(doc: SlideDoc, was: SlideDoc | undefined, base: string | null): string {
  const piece = doc.pieces.find((p) => p.anchor !== null && p.label.split(" · ")[0] === "title");
  const fills = was !== undefined && emptySlot(was, "title") !== undefined;
  const fill = doc.pieces.find(
    (p) => fills && p.anchor === null && p.kind === "placeholder" && p.label === "title",
  );
  // A title of its own paragraph prints that paragraph under the title's line, not after its colon.
  const words = [piece?.text, piece?.paras[0]?.text, fill?.text, fill?.paras[0]?.text].find(
    (t) => t != null && t !== "",
  );
  if (words != null) return words;
  return piece === undefined ? (base ?? "untitled") : "untitled";
}
