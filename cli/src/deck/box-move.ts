// A piece's box as its line has it now, against the base's: the deck.place calls that move, size and centre it. A
// picture whose line changes one side keeps its shape, so the other side follows; one that stands stretched takes the
// box its line has, as that one side is how it is drawn at its image's shape again.
import type { InchBox, PieceNode } from "@agentic-office/service/ao/deck";
import { change, sameInch, type At, type Change } from "./change.ts";
import type { PieceCtx } from "./diff-piece.ts";
import type { Layout } from "./folder.ts";
import { byAnchor } from "./refits.ts";

const isPicture = (p: PieceNode): boolean => /\bpicture\b/u.test(p.label);

const keepsShape = (p: PieceNode): boolean =>
  isPicture(p) && !p.flags.some((f) => /\bstretched\b/u.test(f.text));

/**
 * A box's change as deck.place calls: a move, a size, and a centring on the slide, each axis as the line writes it. A
 * picture's one new side brings the other with it.
 */
export function boxMove(
  c: Pick<PieceCtx, "names" | "members" | "slide">,
  at: At,
  piece: PieceNode,
  b: InchBox,
  n: InchBox,
): Change[] {
  const a = piece.anchor ?? "";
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
    const shaped = wide !== tall && keepsShape(piece);
    const size =
      wide || tall
        ? { size: { ...(wide ? { w: n.w } : {}), ...(tall ? { h: n.h } : {}), keepAspect: shaped } }
        : {};
    // A picture sized with no x given is centred in its content area: its line has an x, which it keeps.
    const x = mx || ((wide || tall) && !cx && isPicture(piece)) ? { x: n.x } : {};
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

/** Written changes, each picture's side that followed the one its line changed told as the file holds it. */
export function sidesTold(written: readonly Change[], disk: Layout): readonly Change[] {
  return written.map((c) => {
    const size = c.tool === "deck.place" ? (c.op.size as Record<string, unknown> | undefined) : undefined;
    if (size?.keepAspect !== true) return c;
    const file = disk.base.slides.find((s) => s.anchor === c.slide)?.file ?? "";
    const now = byAnchor(disk.files.get(file)?.text ?? "", disk.base).get(c.anchors[0] ?? "")?.box;
    if (now == null) return c;
    const side = size.w === undefined ? `w ${now.w.toFixed(2)}` : `h ${now.h.toFixed(2)}`;
    return { ...c, what: `${c.what} and ${side} with it, as the picture keeps its shape` };
  });
}
