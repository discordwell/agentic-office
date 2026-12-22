// A line that moves what stands past a place, `everything below y 5.00 moves down 1.30`: the room a person makes for a
// lane, a row or a step. A save reads it as the boxes it gives the slide's pieces: each whole past the place goes, but
// the title, the footer's pieces and one whose own line types another box; a panel that reaches over the place and
// holds what goes, or reaches to the end of all that goes, grows by the step, and of a flow chart in a group its members
// go as a slide's do. The connectors follow what they join.
import { allPieces, parseSlide, type InchBox, type PieceNode, type SlideDoc } from "@agentic-office/service/ao/deck";
import { joinedBy } from "./arrows.ts";
import { sameBox, type Problem } from "./change.ts";
import { COMES } from "./comes.ts";
import { knownOf, type DeckBase } from "./folder.ts";
import { boxText, byAnchor } from "./refits.ts";

const N = String.raw`(\d+(?:\.\d+)?)(?: in)?`;
const SHIFT = new RegExp(`^everything (below y|above y|right of x|left of x) ${N} moves (up|down|left|right)(?: by)? ${N}\\.?$`, "u");

type Axis = "x" | "y";
interface Shift {
  /** The axis the place is on, and whether what goes stands after it. */
  readonly on: Axis;
  readonly after: boolean;
  readonly at: number;
  readonly step: Readonly<Record<Axis, number>>;
}

function shiftOf(line: string): Shift | null {
  const m = SHIFT.exec(line.trim());
  if (m === null) return null;
  const [, past = "", at = "", way = "", by = ""] = m;
  const step = Number(by) * (way === "up" || way === "left" ? -1 : 1);
  return {
    on: past.endsWith("x") ? "x" : "y",
    after: past === "below y" || past === "right of x",
    at: Number(at),
    step: way === "up" || way === "down" ? { x: 0, y: step } : { x: step, y: 0 },
  };
}

const NEAR = 0.006;
const SIZE = { x: "w", y: "h" } as const;
const endOf = (b: InchBox, on: Axis): number => b[on] + b[SIZE[on]];
const past = (b: InchBox, s: Shift): boolean => (s.after ? b[s.on] >= s.at - NEAR : endOf(b, s.on) <= s.at + NEAR);
const within = (b: InchBox, out: InchBox): boolean =>
  (["x", "y"] as const).every((k) => b[k] >= out[k] - NEAR && endOf(b, k) <= endOf(out, k) + NEAR);

/** Whether a shift's own line moves a piece: what a layout places, and a connector led by what it joins, stay. */
const goes = (p: PieceNode): boolean => {
  const kind = p.label.split(" · ")[0] ?? "";
  return kind !== "title" && !COMES.has(kind) && joinedBy(kind).length === 0;
};
/** Whether a piece may grow with what it holds: a shape or a line, no picture, table, chart or group. */
const grows = (p: PieceNode): boolean => p.members.length === 0 && !/\b(?:picture|table|chart|group)\b/u.test(p.label);

/** The pieces a shift takes one by one: a slide's, and of a drawing in a group that reaches over the place, its members. */
const apart = (s: Shift, ps: readonly PieceNode[]): PieceNode[] =>
  ps.flatMap((p) =>
    p.box !== null && !past(p.box, s) && allPieces(p.members).some((m) => joinedBy(m.label).length > 0)
      ? apart(s, p.members)
      : [p],
  );

/** The boxes a shift gives the pieces it is asked for, by anchor. */
function shifted(s: Shift, was: readonly PieceNode[]): Map<string, InchBox> {
  const boxed = apart(s, was).flatMap((p) => (p.anchor === null || p.box === null || !goes(p) ? [] : [{ p, a: p.anchor, b: p.box }]));
  const out = new Map<string, InchBox>();
  const moved = boxed.filter(({ b }) => past(b, s));
  for (const { a, b } of moved) out.set(a, { ...b, x: b.x + s.step.x, y: b.y + s.step.y });
  const by = s.step[s.on];
  if (by === 0 || moved.length === 0) return out;
  const reach = s.after ? Math.max(...moved.map(({ b }) => endOf(b, s.on))) : Math.min(...moved.map(({ b }) => b[s.on]));
  const size = SIZE[s.on];
  for (const { p, a, b } of boxed) {
    if (past(b, s) || !grows(p)) continue;
    const over = b[s.on] < s.at - NEAR && endOf(b, s.on) > s.at + NEAR;
    const whole = s.after ? endOf(b, s.on) >= reach - NEAR : b[s.on] <= reach + NEAR;
    const grown = b[size] + (s.after ? by : -by);
    if (over && grown > 0 && (whole || moved.some((m) => within(m.b, b))))
      out.set(a, { ...b, [size]: grown, ...(s.after ? {} : { [s.on]: b[s.on] + by }) });
  }
  return out;
}

const BOX = /\bx \S+ y \S+ w [\d.]+ h [\d.]+/u;

/** The agent's files with each such line read as the boxes it gives; one that moves nothing stays, to be refused. */
export function shiftsRead(base: DeckBase, files: ReadonlyMap<string, string>): ReadonlyMap<string, string> {
  const out = new Map(files);
  for (const [file, text] of files) {
    const had = base.files[file];
    if (!file.startsWith("slides/") || had === undefined || !/^everything\b/mu.test(text)) continue;
    const pieces = parseSlide(had, knownOf(base), base.layouts).pieces;
    const was = byAnchor(had, base);
    const lines = text.split("\n");
    const boxes = new Map<string, InchBox>();
    lines.forEach((line, i) => {
      const s = shiftOf(line);
      const to = s === null ? null : shifted(s, pieces);
      if (to === null || to.size === 0) return;
      lines[i] = "";
      // Two such lines on one slide each add their step to the box the folder showed.
      for (const [a, b] of to) {
        const [first, own] = [boxes.get(a), was.get(a)?.box];
        boxes.set(a, first === undefined || own == null ? b : added(first, b, own));
      }
    });
    for (const p of allPieces(parseSlide(text, knownOf(base), base.layouts).pieces)) {
      const [to, own] = [boxes.get(p.anchor ?? ""), was.get(p.anchor ?? "")?.box];
      if (to === undefined || own == null || p.box === null || !sameBox(p.box, own)) continue;
      lines[p.line - 1] = (lines[p.line - 1] ?? "").replace(BOX, boxText(to));
    }
    out.set(file, lines.join("\n"));
  }
  return out;
}

const added = (a: InchBox, b: InchBox, was: InchBox): InchBox => ({
  x: a.x + b.x - was.x,
  y: a.y + b.y - was.y,
  w: a.w + b.w - was.w,
  h: a.h + b.h - was.h,
});

/** A slide without the lines that ask for a shift and got none (shiftsRead), each named with one that does. */
export function shiftsRefused(file: string, doc: SlideDoc, problems: Problem[]): SlideDoc {
  const asks = doc.pieces.filter((p) => p.anchor === null && /^everything\b/u.test(p.label));
  problems.push(
    ...asks.map((p) => ({
      at: { file, line: p.line },
      why:
        shiftOf(p.label) === null
          ? "a line that moves what stands past a place is read as `everything below y 5.00 moves down 1.30`: above y, right of x or left of x as well, and up, left or right"
          : `no piece of this slide stands whole ${/^everything (.+?) moves/u.exec(p.label)?.[1] ?? "there"}, so nothing moves: name a place short of the first piece that is to go`,
    })),
  );
  return asks.length === 0 ? doc : { ...doc, pieces: doc.pieces.filter((p) => !asks.includes(p)) };
}
