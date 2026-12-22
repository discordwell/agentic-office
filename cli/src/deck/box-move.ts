// A piece's box as its line has it now, against the base's: the deck.place calls that move, size and centre it. A
// picture whose line changes one side keeps its shape, so the other side follows; one that stands stretched takes the
// box its line has, as that one side is how it is drawn at its image's shape again.
import type { InchBox, PieceNode } from "@agentic-office/service/ao/deck";
import { change, sameBox, sameInch, type At, type Change } from "./change.ts";
import type { PieceCtx } from "./diff-piece.ts";
import type { DeckBase, Layout } from "./folder.ts";
import { grownTold } from "./group-grown.ts";
import { byAnchor } from "./refits.ts";

/** Each member of the groups among `pieces`, with the groups that hold it, the nearest first. */
export const groupsAbove = (
  pieces: readonly PieceNode[],
  held: readonly string[] = [],
): (readonly [string, readonly string[]])[] =>
  pieces.flatMap((p) => [
    ...(held.length === 0 ? [] : [[p.anchor ?? "", held] as const]),
    ...groupsAbove(p.members, [p.anchor ?? "", ...held]),
  ]);

/** Inches: boxes this near only touch. */
const HAIR = 0.02;

/** The groups whose own lines give them another place or size than they had. */
export const groupsMoved = (kept: readonly (readonly [PieceNode, PieceNode])[]): ReadonlySet<string> =>
  new Set(
    kept.flatMap(([b, n]) =>
      b.members.length === 0 || b.anchor === null || b.box === null || n.box === null || (sameBox(b.box, n.box) && n.box.centred === undefined)
        ? []
        : [b.anchor],
    ),
  );

const isPicture = (p: PieceNode): boolean => /\bpicture\b/u.test(p.label);

const keepsShape = (p: PieceNode): boolean =>
  isPicture(p) && !p.flags.some((f) => /\bstretched\b/u.test(f.text));

const meets = (a: InchBox, b: InchBox): boolean =>
  a.x < b.x + b.w - HAIR && b.x < a.x + a.w - HAIR && a.y < b.y + b.h - HAIR && b.y < a.y + a.h - HAIR;

/**
 * Whether a picture whose one new side brought the other with it would run off the slide, or over a piece that it is
 * clear of in the box its line has. A text box is left aside: a caption goes with its picture.
 */
function runsOver(c: Pick<PieceCtx, "size" | "standing">, piece: PieceNode, b: InchBox, n: InchBox): boolean {
  const by = sameInch(b.w, n.w) ? n.h / b.h : n.w / b.w;
  const kept: InchBox = { ...n, w: b.w * by, h: b.h * by };
  const off = (x: InchBox): boolean => c.size !== null && (x.x + x.w > c.size.w + HAIR || x.y + x.h > c.size.h + HAIR);
  if (off(kept) && !off(n)) return true;
  return c.standing.some(
    (p) => p.anchor !== piece.anchor && p.box !== null && !/^text box\b/u.test(p.label) && meets(p.box, kept) && !meets(p.box, n) && !meets(p.box, b),
  );
}

/**
 * A box's change as deck.place calls: a move, a size, and a centring on the slide, each axis as the line writes it. A
 * picture's one new side brings the other with it, but where the box is `typed` for its image, as with a new crop, or
 * where that would lay it over another piece. A member whose line changes its size alone goes with its group where that
 * moves; one whose line changes its x or its y stands at the x and y of the line.
 */
export function boxMove(
  c: Pick<PieceCtx, "names" | "members" | "slide" | "size" | "standing" | "groupsMoved">,
  at: At,
  piece: PieceNode,
  b: InchBox,
  n: InchBox,
  typed = false,
): Change[] {
  const a = piece.anchor ?? "";
  const [cx, cy] = [n.centred?.x === true, n.centred?.y === true];
  const within = c.members.get(a) ?? [];
  const [ax, ay] = [!cx && !sameInch(b.x, n.x), !cy && !sameInch(b.y, n.y)];
  const led = (ax || ay) && within.some((g) => c.groupsMoved?.has(g) === true);
  const [mx, my] = [ax || (led && !cx), ay || (led && !cy)];
  const wide = !sameInch(b.w, n.w);
  const tall = !sameInch(b.h, n.h);
  const target = {
    targets: [{ anchor: a, expect: c.names.get(a) ?? "" }],
    ...(c.members.has(a) ? { member: true } : {}),
  };
  const placed = (what: string, op: Change["op"]): Change => ({
    ...change(at, what, "deck.place", op, [a], c.slide),
    ...(within.length === 0 ? {} : { within }),
  });
  const out: Change[] = [];
  if (mx || my || wide || tall) {
    const shaped = wide !== tall && !typed && keepsShape(piece) && (c.members.has(a) || !runsOver(c, piece, b, n));
    const size =
      wide || tall
        ? { size: { ...(wide ? { w: n.w } : {}), ...(tall ? { h: n.h } : {}), keepAspect: shaped } }
        : {};
    // A picture sized with no x given is centred in its content area, but in a group: its line has an x, which it keeps.
    const x = mx || ((wide || tall) && !cx && isPicture(piece) && within.length === 0) ? { x: n.x } : {};
    const move = { ...x, ...(my ? { y: n.y } : {}) };
    // The line's place and size where it changes them, as written and as the file holds them.
    const sides = (m: InchBox): [string, string] => [
      mx || my ? `x ${m.x.toFixed(2)} y ${m.y.toFixed(2)}` : "",
      [
        wide || (tall && !shaped) ? `w ${m.w.toFixed(2)}` : "",
        tall || (wide && !shaped) ? `h ${m.h.toFixed(2)}` : "",
      ]
        .join(" ")
        .trim(),
    ];
    const [place, sized] = sides(n);
    const said = [place && `moved to ${place}`, sized && `sized to ${sized}`].filter((x) => x !== "");
    const op = { ...target, ...(Object.keys(move).length === 0 ? {} : { move }), ...size };
    out.push({ ...placed(`{${a}} ${said.join(", ")}`, op), was: sides(b).filter((x) => x !== "").join(" ") });
  }
  if (cx) out.push(placed(`{${a}} centred across the slide`, { ...target, align: "center", to: "slide" }));
  if (cy) out.push(placed(`{${a}} centred down the slide`, { ...target, align: "middle", to: "slide" }));
  return out;
}

/** A slide's pieces in a layout, by anchor. */
function piecesOf(base: DeckBase, slide: string | null, text: (file: string) => string): Map<string, PieceNode> {
  const file = base.slides.find((s) => s.anchor === slide)?.file ?? "";
  return byAnchor(text(file), base);
}

/** The side of a picture that followed the one its line changed, as the file holds it. */
function sideTold(c: Change, size: Record<string, unknown>, now: ReadonlyMap<string, PieceNode>): string {
  const box = now.get(c.anchors[0] ?? "")?.box;
  if (box == null) return "";
  const side = size.w === undefined ? `w ${box.w.toFixed(2)}` : `h ${box.h.toFixed(2)}`;
  return ` and ${side} with it, as the picture keeps its shape`;
}

const sizeOf = (p: PieceNode | undefined): string | undefined =>
  p?.facts.find((f) => /^text \d.* pt$/u.test(f))?.replace(/^text /u, "");

/** The size of a row's words before and after, where a new piece made them smaller together. */
function rowTold(c: Change, was: ReadonlyMap<string, PieceNode>, now: ReadonlyMap<string, PieceNode>): string {
  const sized = c.anchors.flatMap((a) => {
    const [b, n] = [sizeOf(was.get(a)), sizeOf(now.get(a))];
    return n === undefined || b === n ? [] : [b === undefined ? n : `${b} now ${n}`];
  });
  const said = [...new Set(sized)];
  return said.length === 0 ? "" : `, and all its words are smaller, so that they fit: ${said.join(", ")}`;
}

/** The members whose rows the save laid out again for a new piece. */
export const laidIn = (written: readonly Change[]): ReadonlySet<string> => new Set(written.flatMap((c) => c.lays ?? []));

/** Whether a change moves a member alone whose row then took a new piece: the row has the last word on its place. */
export const movedOn = (c: Change, laid: ReadonlySet<string> | undefined): boolean =>
  "move" in c.op && !("size" in c.op) && laid?.has(c.anchors[0] ?? "") === true;

/** Written changes told with the figures the save chose, as the file holds them: a picture's side, a row's words and places. */
export function figuresTold(written: readonly Change[], base: DeckBase, disk: Layout): readonly Change[] {
  const laid = laidIn(written);
  return written.map((c) => {
    if (c.tool !== "deck.place") return c;
    const now = piecesOf(disk.base, c.slide, (f) => disk.files.get(f)?.text ?? "");
    const box = movedOn(c, laid) ? now.get(c.anchors[0] ?? "")?.box : null;
    if (box != null) return { ...c, what: `{${c.anchors[0] ?? ""}} moved to x ${box.x.toFixed(2)} y ${box.y.toFixed(2)}` };
    const size = c.op.size as Record<string, unknown> | undefined;
    if (size?.keepAspect === true) return { ...c, what: `${c.what}${sideTold(c, size, now)}` };
    if (!("row" in c.op)) return { ...c, what: `${c.what}${grownTold(c, now)}` };
    const was = piecesOf(base, c.slide, (f) => base.files[f] ?? "");
    return { ...c, what: `${c.what}${rowTold(c, was, now)}` };
  });
}
