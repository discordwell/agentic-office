// A table that gains rows in a save where something stands under it, or behind it as a panel does: the rows give the
// height, all of them, none less than its text and its margins need, so that the table's foot comes no nearer to what
// stands there than it was. What they cannot give moves what stands under it down, each gap as it was, as far as the
// slide's footer; where that is not enough the row's change says by how much. A table whose own line gives it a place
// or a height is as that line says, and so is a piece under it that the save places. The line to remember under a
// table goes with its foot (core/deck-write/table/follow.ts). A table that loses rows moves nothing.
import type { DeckApplied, PieceView } from "@agentic-office/contracts";
import { sizeOf } from "@agentic-office/service/ao/deck";
import { isHeight, sentAs, type Change } from "./change.ts";
import type { DeckTurn } from "./engine.ts";

const IN = 914_400;
/** Pieces this near only touch, as a slide's boxes are rounded: 0.02 in. */
const TOUCH = IN / 50;
/** Less than this is no change anybody sees: 0.01 in. */
const SEEN = IN / 100;
/** What a slide with no footer keeps clear at its foot. */
const MARGIN = IN / 2;
const FOOTERS: ReadonlySet<string> = new Set(["dt", "ftr", "sldNum"]);

const inch = (emu: number): string => (emu / IN).toFixed(2);

interface Standing {
  readonly pieces: readonly PieceView[];
  readonly height: number;
}
type Box = NonNullable<PieceView["box"]>;
interface Placed {
  readonly piece: PieceView;
  readonly box: Box;
}

async function standingOn(t: DeckTurn, slide: string): Promise<Standing> {
  const out = await t.s.read({ slides: `{${slide}}` }, t.call(), t.render);
  if (!("projection" in out)) return { pieces: [], height: 0 };
  const { header, slides } = out.projection;
  return { pieces: slides.find((s) => s.anchor === slide)?.pieces ?? [], height: (sizeOf(header.size)?.h ?? 0) * IN };
}

const foot = (b: Box): number => b.y + b.h;
const isFooter = (p: PieceView): boolean => FOOTERS.has(p.file.placeholder?.type ?? "");
const isLine = (p: PieceView): boolean => p.file.element === "cxnSp";
const over = (a: Box, b: Box): boolean => a.x < b.x + b.w - TOUCH && b.x < a.x + a.w - TOUCH;

const placedOf = (s: Standing): Placed[] =>
  s.pieces.flatMap((piece) => (piece.box === null || isFooter(piece) || piece.placeholder === "takeaway" ? [] : [{ piece, box: piece.box }]));

/** What stands under the table: each piece below its foot and across from it, or across from one that is. */
function underOf(table: Box, all: readonly Placed[]): Placed[] {
  const under: Placed[] = [];
  for (const p of all.filter((x) => x.box.y >= foot(table) - TOUCH).sort((a, b) => a.box.y - b.box.y))
    if ([table, ...under.filter((x) => !isLine(x.piece)).map((x) => x.box)].some((b) => over(b, p.box))) under.push(p);
  return under;
}

const holds = (out: Box, b: Box): boolean =>
  out.x <= b.x + TOUCH && out.y <= b.y + TOUCH && out.x + out.w >= b.x + b.w - TOUCH && foot(out) >= foot(b) - TOUCH;

/** The lowest the table's foot may stand, so that no gap under it is smaller than it was; null where nothing is there. */
function lowest(was: Box, before: Standing, now: ReadonlyMap<string, PieceView>, table: string): number | null {
  const all = placedOf(before).filter((p) => p.piece.anchor !== table && !isLine(p.piece));
  const of = (p: Placed, side: (b: Box) => number): number[] => {
    const box = now.get(p.piece.anchor)?.box;
    return box == null ? [] : [side(box) - (side(p.box) - foot(was))];
  };
  const at = [
    ...all.filter((p) => p.box.y >= foot(was) - TOUCH && over(was, p.box)).flatMap((p) => of(p, (b) => b.y)),
    ...all.filter((p) => p.piece.table === null && holds(p.box, was) && p.box.h < before.height * 0.95).flatMap((p) => of(p, foot)),
  ];
  return at.length === 0 ? null : Math.max(foot(was), Math.min(...at));
}

/** How far down a slide's content may reach: its footer's top, or a margin from its foot. */
function floorOf(s: Standing): number {
  const tops = s.pieces.flatMap((p) => (isFooter(p) && p.box !== null && p.box.y > s.height / 2 ? [p.box.y] : []));
  return tops.length > 0 ? Math.min(...tops) : s.height - MARGIN;
}

/** What the room step keeps of a turn: the draft its writes go on, and what they applied. */
export interface Turned {
  draft: number;
  readonly written: Change[];
  readonly applied: DeckApplied[];
}

const byAnchor = (s: Standing): Map<string, PieceView> => new Map(s.pieces.map((p) => [p.anchor, p] as const));

/** One op of the turn: whether it is applied, or the reason it is not. */
async function sent(t: DeckTurn, st: Turned, tool: "deck.table" | "deck.place", op: object): Promise<true | string> {
  const out = await t.write(tool, { base: st.draft, ...op });
  if (out.outcome !== "applied") return JSON.stringify(out.reason);
  st.draft = out.draft.after;
  st.applied.push(out);
  return true;
}

/** The height a refusal of a table's height says its rows need, rounded up as the engine's own words round it. */
const leastIn = (why: string): number | null => {
  const m = /h (\d+\.\d\d) or more/u.exec(why)?.[1];
  return m === undefined ? null : Number(m) + 0.005;
};

/** The table's rows sharing `height`, or the height their text needs where that is more. */
async function rowsShare(t: DeckTurn, st: Turned, table: PieceView, height: number): Promise<void> {
  const op = (h: number): object => ({ ops: [{ table: table.anchor, expect: table.file.name, height: h }] });
  const why = await sent(t, st, "deck.table", op(height / IN));
  const least = why === true ? null : leastIn(why);
  if (least !== null && least * IN < (table.box?.h ?? 0) - SEEN) await sent(t, st, "deck.table", op(least));
}

/** `pieces` moved down by `dy`: the pieces in one step, then each line that none of them took along. */
async function movedDown(t: DeckTurn, st: Turned, slide: string, pieces: readonly PieceView[], dy: number): Promise<boolean> {
  const op = (ps: readonly PieceView[]): object => ({ targets: ps.map((p) => ({ anchor: p.anchor, expect: p.file.name })), move: { dx: 0, dy: dy / IN } });
  const solid = pieces.filter((p) => !isLine(p));
  if ((await sent(t, st, "deck.place", op(solid))) !== true) return false;
  const lines = pieces.filter(isLine);
  const now = lines.length === 0 ? new Map<string, PieceView>() : byAnchor(await standingOn(t, slide));
  for (const l of lines) if (now.get(l.anchor)?.box?.y === l.box?.y) await sent(t, st, "deck.place", op([l]));
  return true;
}

/** What a table that gained rows did for the room of what stands under it, as its row's change says it; "" for nothing. */
async function roomMade(t: DeckTurn, st: Turned, slide: string, before: Standing, table: string, placed: ReadonlySet<string>): Promise<string> {
  const was = before.pieces.find((p) => p.anchor === table);
  const grown = byAnchor(await standingOn(t, slide));
  const is = grown.get(table);
  if (was?.box == null || is?.box == null || (is.table?.length ?? 0) <= (was.table?.length ?? 0)) return "";
  const to = lowest(was.box, before, grown, table);
  if (to === null || foot(is.box) <= to + SEEN) return "";
  await rowsShare(t, st, is, to - is.box.y);
  const after = await standingOn(t, slide);
  const [now, box] = [byAnchor(after), byAnchor(after).get(table)?.box];
  if (box == null) return "";
  const gave = box.h < is.box.h - SEEN ? ", its rows all lower to make room for it" : "";
  const by = foot(box) - to;
  if (by <= SEEN) return gave;
  const under = underOf(was.box, placedOf(before)).flatMap((p) => now.get(p.piece.anchor) ?? []);
  const low = Math.max(...under.map((p) => (p.box === null ? 0 : foot(p.box))));
  const room = Math.max(0, floorOf(after) - low);
  const free = under.length > 0 && under.every((p) => !placed.has(p.anchor));
  if (free && by <= room + SEEN && (await movedDown(t, st, slide, under, by)))
    return `${gave}, and what stands under the table ${inch(by)} in further down`;
  const why = under.length === 0 ? "the piece behind it ends there" : free ? `what stands under it can go down ${inch(room)} in` : "the save places what stands under it";
  return `${gave}; ⚑ its rows' text still needs ${inch(by)} in more than the table had, and ${why}: fewer rows, shorter text or a smaller \`text N pt\` on its line`;
}

const addsRow = (c: Change): boolean => c.tool === "deck.table" && "addRow" in c.op;

/** Each slide that `changes` add rows on, as it stands before them. */
export async function beforeRows(t: DeckTurn, changes: readonly Change[]): Promise<ReadonlyMap<string, Standing>> {
  const out = new Map<string, Standing>();
  for (const slide of new Set(changes.filter(addsRow).flatMap((c) => (c.slide === null ? [] : [c.slide])))) out.set(slide, await standingOn(t, slide));
  return out;
}

/** Room made for what stands under each table that gained rows, told on the change of the last row it gained. */
export async function roomUnder(t: DeckTurn, st: Turned, before: ReadonlyMap<string, Standing>): Promise<void> {
  const placed = new Set(st.written.flatMap((c) => (c.tool === "deck.place" || isHeight(c) ? c.anchors : [])));
  for (const [slide, was] of before)
    for (const p of was.pieces) {
      if (p.table === null || placed.has(p.anchor)) continue;
      const cells = new Set(p.table.flat().map((x) => x.anchor as string));
      const last = st.written.findLastIndex((c) => addsRow(c) && c.anchors.some((a) => cells.has(a)));
      const row = st.written[last];
      if (row === undefined) continue;
      const told = await roomMade(t, st, slide, was, p.anchor, placed);
      if (told !== "") st.written[last] = sentAs(row, { what: `${row.what}${told}` });
    }
}
