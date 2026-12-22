// A save's writes: the folder's changes as the typed tools' calls in the turn the save runs, one call a tool (one new
// piece or insert a slide in each, rounds.ts), in TOOL_ORDER; then the new slides' follow-ups, each with the anchor its
// slide's add gave; then the new pieces' follow-ups, each with the anchor and name its piece's add gave, the name read
// from its slide (one whose name no read gave is refused, saying why). A refused call drops the change its reason names
// and goes again; one whose reason names none goes again in halves, down to the changes at fault. A deletion that waits
// for a line that takes what it deletes elsewhere is not sent once that line is refused (waits.ts). A new text box
// refused beside an empty placeholder goes again after the new pieces that take it.
import type { DeckApplied, RefusalReason } from "@agentic-office/contracts";
import { doing } from "@agentic-office/service/ao";
import { isMasterOp } from "./diff-master.ts";
import { OPS_KEY, sentAs, stepOf, TOOL_ORDER, type Change, type Step } from "./change.ts";
import type { DeckTool, DeckTurn } from "./engine.ts";
import { pieceNames, resolvedText, saidText, slideNames } from "./made-names.ts";
import { namedOp } from "./named-op.ts";
import { joinedWhy, reasonOf } from "./reasons.ts";
import { lookWhy } from "./typed-look.ts";
import { bySlide, rounds } from "./rounds.ts";
import { restackOf } from "./stacking.ts";
import { beforeRows, roomUnder } from "./table-room.ts";
import { inTurn, placedAfter } from "./stands-after.ts";
import { andCarried, waited, type Holds } from "./waits.ts";

/** Ops a call sends at most: a deck call holds up to 400. */
const CHUNK = 300;

export interface Sent {
  readonly written: readonly Change[];
  /** Ops the engine said the draft already held: the save reads each back from the file all the same. */
  readonly unchanged: readonly Change[];
  readonly refused: readonly { readonly change: Change; readonly why: string }[];
  readonly applied: readonly DeckApplied[];
  /** Each new slide's file, with the anchor its add gave. */
  readonly made: ReadonlyMap<string, string>;
  /** Each new piece an add made, by its key (new-piece.ts), with the anchor its add gave. */
  readonly pieces: ReadonlyMap<string, MadePiece>;
}

/** A new piece an add made: the agent's line it came from, its anchor, and its slide's number, which a read names. */
export interface MadePiece {
  readonly file: string;
  readonly line: number;
  readonly anchor: string;
  /**
   * Its slide as a read's `slides` names it: by anchor in braces, since a read takes an anchor of digits bare as a
   * slide's number, or by number where the add names none (a deletion before it renumbers the slide).
   */
  readonly slide: string;
  /** Every piece at the slide's top level its add made, in order: one, but for a block of pieces in no group. */
  readonly pieces: readonly string[];
}

interface State {
  draft: number;
  /** How many changes the save sends. */
  readonly of: number;
  readonly written: Change[];
  readonly unchanged: Change[];
  readonly refused: { change: Change; why: string }[];
  readonly applied: DeckApplied[];
  readonly made: Map<string, string>;
  readonly pieces: Map<string, MadePiece>;
}

/** The slides a deck.slides call added, each new file with its anchor, in the order of the adds it sent. */
function noteAdds(out: DeckApplied, sent: readonly Change[], made: Map<string, string>): void {
  const adds = sent.filter((c) => "add" in c.op || "duplicate" in c.op);
  const slides = out.slides.filter((s) => s.change === "added" || s.change === "duplicated");
  adds.forEach((c, i) => {
    const s = slides[i];
    const file = c.at.file;
    if (s !== undefined) made.set(file, s.anchor);
  });
}

/**
 * A slide op names its slide by the anchor the layout gave it; its title is only the engine's guard. When the engine
 * holds another title for that slide than the folder computed, the op goes again with the engine's own, once.
 */
function slideTitleFixed(
  tool: DeckTool,
  r: RefusalReason,
  left: readonly Change[],
): Change[] | null {
  if (tool !== "deck.slides" || r.code !== "expected_text_mismatch") return null;
  const k = left.findIndex(
    (c) =>
      c.anchors.includes(r.anchor) &&
      typeof c.op.expect === "string" &&
      c.op.expect !== r.blockText,
  );
  const hit = left[k];
  if (hit === undefined || r.expect !== hit.op.expect) return null;
  return left.map((c, i) => (i === k ? sentAs(c, { op: { ...c.op, expect: r.blockText } }) : c));
}

/** A new picture: deck.picture's `add`, where its other ops are `targets`. */
const isPictureAdd = (c: Change): boolean =>
  c.tool === "deck.picture" && "image" in c.op && "slide" in c.op;

/** deck.style's file and footers ops, which the engine takes only in a call of its own, beside no op that changes text. */
const isFileOp = (c: Change): boolean =>
  c.tool === "deck.style" && ("file" in c.op || "footers" in c.op);
/** A theme op goes first, so a piece's colour written as the theme's new one is held as that theme colour. */
const isThemeOp = (c: Change): boolean => c.tool === "deck.style" && "theme" in c.op;
/**
 * Slide moves go in a call before the new slides': a call adds before it moves, and each new slide goes after the
 * slide before it in the folder's order, which a move of the slides that stay must have put in place first.
 */
const isSlideMove = (c: Change): boolean => c.tool === "deck.slides" && "move" in c.op;
/**
 * Pieces moved, sized and centred go in one call, before a copy, a new card of a row or a new order: a connector between two of them
 * is then led once, from where both stood to where both stand.
 */
const isPlain = (c: Change): boolean =>
  c.tool === "deck.place" && !["copy", "row", "order"].some((k) => k in c.op);

/** The pieces a call made for the adds it sent, each add's by its op. */
function notePieces(out: DeckApplied, sent: readonly Change[], pieces: Map<string, MadePiece>): void {
  const made = Map.groupBy(out.made, (m) => m.op);
  for (const [i, c] of sent.entries()) {
    const op = out.asked[i]?.op;
    const its = op === undefined ? [] : (made.get(op) ?? []);
    const piece = its.find((m) => m.kind === "piece" || m.kind === "member");
    if (c.makes === undefined || c.at.line === null || piece === undefined) continue;
    pieces.set(c.makes, {
      file: c.at.file,
      line: c.at.line,
      anchor: piece.anchor,
      slide: c.slide === null ? String(piece.slide) : `{${c.slide}}`,
      pieces: its.flatMap((m) => (m.kind === "piece" ? [m.anchor] : [])),
    });
  }
}

/**
 * Sends `changes` in one call, again without each op a refusal names. An op refused beside an empty placeholder goes
 * to `waiting`, where one is given, in place of the refused.
 */
async function call(
  t: DeckTurn,
  st: State,
  tool: DeckTool,
  changes: readonly Change[],
  waiting?: Change[],
): Promise<void> {
  const first = changes[0];
  const master = first !== undefined && isMasterOp(first);
  const key = master ? "masters" : first !== undefined && isPictureAdd(first) ? "add" : OPS_KEY[tool];
  let left = changes.map((c) => placedAfter(c, st.made));
  while (left.length > 0) {
    const sent = st.written.length + st.unchanged.length + st.refused.length;
    doing((s) => `${s} s: the deck is being saved, ${sent} of ${st.of} changes made, none in the file yet.`);
    const input =
      key === null
        ? { base: st.draft, ...left[0]?.op, ...(left.length > 1 ? { also: left.slice(1).map((c) => c.op) } : {}) }
        : { base: st.draft, [key]: left.map((c) => (master ? c.op.masters : c.op)) };
    const out = await t.write(tool, input);
    if (out.outcome === "applied") {
      st.draft = out.draft.after;
      st.applied.push(out);
      st.written.push(...left);
      if (tool === "deck.slides") noteAdds(out, left, st.made);
      notePieces(out, left, st.pieces);
      return;
    }
    const fixed = slideTitleFixed(tool, out.reason, left);
    if (fixed !== null) {
      left = fixed;
      continue;
    }
    const why = reasonOf(t, tool, out);
    const k = left.length === 1 ? 0 : namedOp(out.reason, left);
    // A line the engine finds already as it asks: its op goes, to be read back from the file, and the rest is sent again.
    if (out.reason.code === "no_change" && k !== null) {
      const hit = left[k];
      if (hit !== undefined) st.unchanged.push(hit);
      left = left.filter((_, i) => i !== k);
      continue;
    }
    // A reason that names no op of several: each half goes again, down to the ones at fault.
    if (k === null && left.length > 1) {
      const half = Math.ceil(left.length / 2);
      await call(t, st, tool, left.slice(0, half), waiting);
      await call(t, st, tool, left.slice(half), waiting);
      return;
    }
    if (k === null) {
      st.refused.push(...left.map((change) => ({ change, why })));
      return;
    }
    const hit = left[k];
    if (hit !== undefined && waiting !== undefined && out.reason.code === "empty_placeholder")
      waiting.push(hit);
    else if (hit !== undefined)
      st.refused.push({
        change: hit,
        why: out.reason.code === "connected_piece" ? joinedWhy(out.reason, hit) : why,
      });
    left = left.filter((_, i) => i !== k);
  }
}

/** Each round in one call, or in several where it is longer than a call. */
async function inCalls(
  t: DeckTurn,
  st: State,
  tool: DeckTool,
  each: readonly (readonly Change[])[],
  waiting?: Change[],
): Promise<void> {
  for (const round of each)
    for (let i = 0; i < round.length; i += CHUNK) await call(t, st, tool, round.slice(i, i + CHUNK), waiting);
}

/**
 * Each step's changes in TOOL_ORDER. A new text box refused beside an empty placeholder goes again once the new charts
 * and pictures are in, and then the drawings and cards, as one of them may take that placeholder's place; the rest
 * keep their order, which is the order new pieces stack in.
 */
async function byTool(t: DeckTurn, st: State, changes: readonly Change[], holds: Holds): Promise<void> {
  const waiting: Change[] = [];
  for (const step of TOOL_ORDER) {
    await byStep(t, st, step, changes, holds, step === "new text box" ? waiting : undefined);
    const last = step === "deck.shapes";
    if (last || step === "deck.picture")
      await inCalls(t, st, "doc.insert", bySlide(waiting.splice(0)), last ? undefined : waiting);
  }
}

async function byStep(
  t: DeckTurn,
  st: State,
  step: Step,
  changes: readonly Change[],
  holds: Holds,
  waiting: Change[] | undefined,
): Promise<void> {
  // A change that waits for one an earlier call refused is not sent (waits.ts).
  const all = waitedOn(
    st,
    changes.filter((c) => stepOf(c) === step),
    holds,
  );
  const tool = all[0]?.tool;
  if (tool === undefined) return;
  // A new piece is laid out beside what its slide holds, so a slide takes one of them a call.
  const apart = (c: Change): boolean => (OPS_KEY[tool] === null && !isPlain(c)) || c.makes !== undefined;
  for (const mine of [
    all.filter(isMasterOp),
    all.filter((c) => !apart(c) && isThemeOp(c)),
    all.filter((c) => !apart(c) && isSlideMove(c)),
    all.filter(
      (c) =>
        !apart(c) && !isPictureAdd(c) && !isMasterOp(c) && !isFileOp(c) && !isThemeOp(c) && !isSlideMove(c),
    ),
    all.filter((c) => !apart(c) && isFileOp(c)),
    all.filter((c) => !apart(c) && isPictureAdd(c)),
  ])
    await inCalls(t, st, tool, rounds(mine));
  const from = [st.written.length, st.refused.length] as const;
  await inCalls(t, st, tool, bySlide(all.filter(apart)), waiting);
  // The rounds go through the slides again and again: the receipt lists what each slide takes together, as its lines do.
  const at = new Map(all.map((c, i) => [c, i]));
  inOrder(st.written, from[0], (c) => at.get(c) ?? 0);
  inOrder(st.refused, from[1], (r) => at.get(r.change) ?? 0);
}

/** The list from `from` on put in the order of `at`. */
function inOrder<T>(list: T[], from: number, at: (x: T) => number): void {
  list.push(...list.splice(from).sort((a, b) => at(a) - at(b)));
}

/**
 * Each change put to what its tokens stand for, or refused as `why` says when its op holds one left: its slide or
 * piece was not made, or its piece's name is not known.
 */
function resolved(
  st: State,
  changes: readonly Change[],
  names: ReadonlyMap<string, string>,
  why: (c: Change) => string,
): Change[] {
  const out: Change[] = [];
  for (const c of changes) {
    const op = resolvedText(JSON.stringify(c.op), names);
    const put = sentAs(c, {
      what: saidText(c.what, names),
      anchors: c.anchors.map((a) => resolvedText(a, names) ?? a),
      slide: c.slide === null ? null : (resolvedText(c.slide, names) ?? c.slide),
    });
    if (op === null) st.refused.push({ change: put, why: why(c) });
    else out.push({ ...put, op: JSON.parse(op) as Record<string, unknown> });
  }
  return out;
}

/**
 * The changes but the deletions that wait for what a line not written holds (waits.ts), each of those refused: `holds`,
 * the diff's, and the changes refused so far.
 */
function waitedOn(st: State, changes: readonly Change[], holds: Holds): Change[] {
  const out = waited(changes, andCarried(holds, st.refused.map((r) => r.change)));
  st.refused.push(...out.held);
  return out.sent;
}

/** The save's changes, and then the pieces of each slide it adds pieces to drawn in the order of its lines. */
export async function sendAll(
  t: DeckTurn,
  changes: readonly Change[],
  deleted: ReadonlySet<string>,
  draft: number,
  holds: Holds,
): Promise<Sent> {
  const rows = await beforeRows(t, changes);
  const st = await sendChanges(t, changes.filter((c) => c.stack === undefined), deleted, draft, holds);
  await roomUnder(t, st, rows);
  const restacks: Change[] = [];
  for (const c of changes) {
    const slide = c.after === null ? c.slide : st.made.get(c.after);
    if (c.stack === undefined || slide == null) continue;
    const restack = await restackOf(t, c, slide, st.pieces);
    if (restack !== null) restacks.push(restack);
  }
  await inCalls(t, st, "deck.place", bySlide(restacks));
  return st;
}

async function sendChanges(
  t: DeckTurn,
  changes: readonly Change[],
  deleted: ReadonlySet<string>,
  draft: number,
  holds: Holds,
): Promise<State> {
  const st: State = {
    draft,
    of: changes.length,
    written: [],
    unchanged: [],
    refused: [],
    applied: [],
    made: new Map(),
    pieces: new Map(),
  };
  const written = changes.filter((change) => {
    const why = lookWhy(change);
    if (why !== null) st.refused.push({ change, why });
    return why === null;
  });
  const live = waitedOn(
    st,
    written.filter((c) => c.slide === null || !deleted.has(c.slide) || "delete" in c.op),
    holds,
  );
  // A copy is made of the slide as the base holds it, as the copy's file was, before the save changes the original; the
  // slides that stay are in place first, as a copy goes after one of them.
  const copies = live.filter((c) => c.tool === "deck.slides" && "duplicate" in c.op);
  const moves = copies.length === 0 ? [] : live.filter(isSlideMove);
  await byTool(t, st, moves, holds);
  for (const turn of inTurn(copies)) await byTool(t, st, turn, holds);
  // So is a piece's, once the slides that are copied are, and before anything of the piece changes.
  await byTool(t, st, live.filter((c) => c.whole !== undefined), holds);
  await byTool(
    t,
    st,
    live.filter((c) => c.after === null && c.whole === undefined && !copies.includes(c) && !moves.includes(c)),
    holds,
  );
  // After the slides are in place: a new slide's own ops, and the sections, which `after` "" marks.
  const keys = new Set(
    live.flatMap((c) => [...(c.makes === undefined ? [] : [c.makes]), ...(c.fills ?? []).map((f) => f.key)]),
  );
  const later = live.filter((c) => c.after !== null && !keys.has(c.after));
  const why = (c: Change): string => {
    const line = /^(\d+)@/u.exec(c.after ?? "")?.[1];
    return `${line === undefined ? "its slide" : `the new piece on line ${line}, which it goes with,`} was not added, so this was not written`;
  };
  await byTool(t, st, resolved(st, waitedOn(st, later, holds), slideNames(st.made), why), holds);
  // Then a new piece's own facts, once its add has made it.
  const facts = live.filter((c) => c.after !== null && keys.has(c.after));
  if (facts.length === 0) return st;
  const fills = live.flatMap((c) => {
    const slide = st.made.get(c.at.file);
    return slide === undefined ? [] : (c.fills ?? []).map((f) => ({ ...f, slide: `{${slide}}` }));
  });
  // A new arrow names the new pieces at both its ends, and goes after one of them.
  const asked = facts.map((c) => JSON.stringify(c.op)).join("\n");
  const made = await pieceNames(t, new Map([...st.pieces].filter(([key]) => asked.includes(`:${key}`))), fills);
  const names = new Map([...slideNames(st.made), ...made.names]);
  const gone = (c: Change): string => {
    const unknown = made.unknown.get(c.after ?? "");
    return unknown === undefined
      ? "its piece was not added, so this was not written"
      : `its piece was added, but ${unknown}; save again to write this`;
  };
  await byTool(t, st, resolved(st, facts, names, gone), holds);
  return st;
}
