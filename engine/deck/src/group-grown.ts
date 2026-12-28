// A group moved in the save that puts one of its members, on the member's own line, past the box the group's line has:
// the member stands where its line says, and the group's box, which holds its members, is the asked one grown around it.
import type { InchBox, PieceNode } from "@agentic-office/service/ao/deck";
import { sameBox, sameInch, type Change } from "./change.ts";

/** Whether group `held`, moved to `asked`, has that box grown just as far as its members reach past it. */
export function grownFrom(asked: InchBox, held: PieceNode): boolean {
  const members = held.members.flatMap((m) => (m.box === null ? [] : [m.box]));
  if (held.box === null || members.length === 0 || sameBox(asked, held.box)) return false;
  const all = [asked, ...members];
  const [x, y] = [Math.min(...all.map((b) => b.x)), Math.min(...all.map((b) => b.y))];
  const [r, f] = [Math.max(...all.map((b) => b.x + b.w)), Math.max(...all.map((b) => b.y + b.h))];
  // Each side is a sum of two printed numbers.
  const near = (a: number, b: number): boolean => Math.abs(a - b) < 0.016;
  const { box } = held;
  return near(x, box.x) && near(y, box.y) && near(r, box.x + box.w) && near(f, box.y + box.h);
}

/** What a moved group's change adds to its words where the file holds the group grown around a member. */
export function grownTold(c: Change, now: ReadonlyMap<string, PieceNode>): string {
  const group = now.get(c.anchors[0] ?? "");
  const move = c.op.move as Partial<InchBox> | undefined;
  if (group?.box == null || group.members.length === 0 || move === undefined || "size" in c.op) return "";
  const { x, y, w, h } = group.box;
  const off = [[move.x, x], [move.y, y]].some(([to, is]) => to !== undefined && !sameInch(to, is ?? to));
  return off ? `, and grown to x ${x.toFixed(2)} y ${y.toFixed(2)} w ${w.toFixed(2)} h ${h.toFixed(2)}, as a member's own line puts it past that` : "";
}
