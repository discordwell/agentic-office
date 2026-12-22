// deck.bullets, deck.place and deck.picture inputs as deck ops. A bullets op is exactly one of a level change and a
// move; a place call is one op with at least one of its actions; a picture's `image` names a file of the session,
// which the session's door resolves to its FileId. pa-expect-optional's targets may leave out `expect`, and then the
// op is given the piece's own name, so the label guard holds by construction.
import type {
  DeckBulletsInput,
  DeckMasterOp,
  DeckPictureInput,
  DeckPlaceInput,
  PictureBox,
  PictureCrop,
  RefusalReason,
} from "@agentic-office/contracts";
import type { AnchorId, Box, DeckOp, FileId, ImageCrop, PlaceOp } from "@agentic-office/types";
import { bindDeckAnchors } from "../../core/anchors/deck-bind.ts";
import { unitAt } from "../../core/deck-write/units.ts";
import { anchorOf, imageOf, issue, lengthAt, need, Refusal, type ParseKit } from "./parse-kit.ts";

type BulletsItem = DeckBulletsInput["ops"][number];

function moveOp(k: ParseKit, o: BulletsItem, i: number, moved: readonly string[]): DeckOp {
  const sent = o.expect ?? [];
  const expects = typeof sent === "string" ? [sent] : sent;
  if (expects.length !== moved.length)
    throw issue(
      `ops[${i}].expect`,
      `${expects.length} expect for ${moved.length} anchors in move`,
      "one expect per anchor in move, each its unit's first words",
    );
  const places = (["after", "before", "into"] as const).filter((w) => o[w] !== undefined);
  const where = places[0];
  if (where === undefined || places.length > 1)
    throw issue(
      `ops[${i}]`,
      "a move needs exactly one of after, before and into",
      "after, before or into",
    );
  return {
    op: "move_bullets",
    items: moved.map((a, n) => ({ anchor: anchorOf(k, a), expect: expects[n] ?? "" })),
    ...(o.alone === true ? { alone: true } : {}),
    where,
    to: anchorOf(k, o[where] ?? ""),
  };
}

export function bulletsOps(k: ParseKit, input: DeckBulletsInput): DeckOp[] {
  return input.ops.map((o, i) => {
    if ((o.level === undefined) === (o.move === undefined))
      throw issue(
        `ops[${i}]`,
        "an op is exactly one of level and move",
        '{"level":…} or {"move":[…]}',
      );
    if (o.move !== undefined) return moveOp(k, o, i, o.move);
    const expect = need(o.expect, `ops[${i}].expect`, "the bullet's first words");
    return {
      op: "set_level",
      items: [
        {
          anchor: anchorOf(k, o.level ?? ""),
          expect: typeof expect === "string" ? expect : (expect[0] ?? ""),
          level: need(o.to, `ops[${i}].to`, "the new level, 1 to 9"),
          alone: o.alone ?? false,
        },
      ],
    };
  });
}

/** A piece's name, which its label guard always takes. */
function nameOf(k: ParseKit, anchor: AnchorId): string {
  const u = unitAt(bindDeckAnchors(k.state.deck, k.state.anchors), anchor);
  return u.ok && (u.value.kind === "piece" || u.value.kind === "member") ? u.value.piece.name : "";
}

const isPicture = (k: ParseKit, anchor: AnchorId): boolean => {
  const u = unitAt(bindDeckAnchors(k.state.deck, k.state.anchors), anchor);
  return (
    u.ok &&
    (u.value.kind === "piece" || u.value.kind === "member") &&
    u.value.piece.kind === "picture"
  );
};

function moveOf(k: ParseKit, m: NonNullable<DeckPlaceInput["move"]>): NonNullable<PlaceOp["move"]> {
  const delta = m.dx !== undefined || m.dy !== undefined;
  const to = m.x !== undefined || m.y !== undefined;
  if (delta === to)
    throw issue(
      "move",
      "a move is dx and dy, or x and y",
      "dx and dy to shift, or x and y for the top left",
    );
  if (delta)
    return {
      dx: m.dx === undefined ? lengthAt(k, 0, "move.dx") : lengthAt(k, m.dx, "move.dx"),
      dy: m.dy === undefined ? lengthAt(k, 0, "move.dy") : lengthAt(k, m.dy, "move.dy"),
    };
  return {
    x: m.x === undefined ? null : lengthAt(k, m.x, "move.x"),
    y: m.y === undefined ? null : lengthAt(k, m.y, "move.y"),
  };
}

function rowOf(k: ParseKit, input: NonNullable<DeckPlaceInput["row"]>): NonNullable<PlaceOp["row"]> {
  const { after, beside, ...row } = input;
  const all = (xs: readonly string[]) => xs.map((a) => anchorOf(k, a));
  return {
    ...row,
    ...(after === undefined ? {} : { after: all(after) }),
    ...(beside === undefined ? {} : { beside: beside.map((b) => ({ ...b, after: all(b.after) })) }),
  };
}

export const placeOps = (k: ParseKit, { also, ...input }: DeckPlaceInput): DeckOp[] =>
  [input, ...(also ?? [])].map((x) => placeOp(k, x));

function placeOp(k: ParseKit, input: Omit<DeckPlaceInput, "base" | "also">): DeckOp {
  const targets = input.targets.map((t) => {
    const anchor = anchorOf(k, t.anchor);
    return { anchor, expect: (t as { expect?: string }).expect ?? nameOf(k, anchor) };
  });
  const s = input.size;
  const c = input.copy;
  const acts = [input.move, s, input.align, input.distribute, input.order, input.row, c];
  if (acts.every((a) => a === undefined))
    throw issue(
      "",
      "nothing to do",
      "one or more of move, size, align, distribute, order, row and copy",
    );
  return {
    op: "place",
    targets,
    member: input.member ?? false,
    ...(input.move === undefined ? {} : { move: moveOf(k, input.move) }),
    ...(s === undefined
      ? {}
      : {
          size: {
            w: s.w === undefined ? null : lengthAt(k, s.w, "size.w"),
            h: s.h === undefined ? null : lengthAt(k, s.h, "size.h"),
            keepAspect: s.keepAspect ?? targets.every((t) => isPicture(k, t.anchor)),
          },
        }),
    ...(input.align === undefined
      ? {}
      : { align: { edge: oneOf(input.align, EDGES, "align"), to: input.to ?? "selection" } }),
    ...(input.distribute === undefined ? {} : { distribute: input.distribute }),
    ...(input.order === undefined ? {} : { order: oneOf(input.order, ORDERS, "order") }),
    ...(input.row === undefined ? {} : { row: rowOf(k, input.row) }),
    ...(c === undefined
      ? {}
      : {
          copy: {
            x: lengthAt(k, c.x, "copy.x"),
            y: lengthAt(k, c.y, "copy.y"),
            w: lengthAt(k, c.w, "copy.w"),
            h: lengthAt(k, c.h, "copy.h"),
            text: c.text ?? null,
            ...(c.over === undefined ? {} : { over: anchorOf(k, c.over) }),
            ...(c.grow === true ? { grow: true } : {}),
            ...(c.on === undefined ? {} : { on: anchorOf(k, c.on) }),
            ...(c.preset === undefined ? {} : { preset: c.preset }),
          },
        }),
  };
}

const EDGES = ["left", "center", "right", "top", "middle", "bottom"] as const;
const ORDERS = ["front", "back", "forward", "backward", "listed"] as const;
function oneOf<T extends string>(value: string, allowed: readonly T[], path: string): T {
  const hit = allowed.find((a) => a === value);
  if (hit === undefined) throw issue(path, `"${value}" is not one of them`, allowed.join(", "));
  return hit;
}

const described = (alt: string, path: string): void => {
  if (alt.trim() === "")
    throw issue(path, "empty", "a description of the picture for people who cannot see it");
};

const boxAt = (k: ParseKit, at: PictureBox, path: string): Box => ({
  x: lengthAt(k, at.x, `${path}.x`),
  y: lengthAt(k, at.y, `${path}.y`),
  w: lengthAt(k, at.w, `${path}.w`),
  h: lengthAt(k, at.h, `${path}.h`),
});

function masterOp(k: ParseKit, m: DeckMasterOp, i: number): DeckOp {
  const path = `masters[${i}]`;
  if ("drawn" in m) {
    const { image, alt } = m;
    return { op: "set_drawn_picture", picture: anchorOf(k, m.drawn), ...(image === undefined ? {} : { image: imageOf(k, image) }), ...(alt === undefined ? {} : { alt }) };
  }
  if ("image" in m) {
    described(m.alt, `${path}.alt`);
    return {
      op: "add_master_picture",
      image: imageOf(k, m.image),
      alt: m.alt,
      box: boxAt(k, m.at, `${path}.at`),
      masters: m.on ?? "all",
    };
  }
  if ("was" in m) return { op: "set_drawn_words", was: m.was, words: m.words };
  if (m.at === undefined && m.alt === undefined && m.remove === undefined)
    throw issue(path, "nothing to do", "`at`, `alt` or `remove`");
  return {
    op: "edit_master_piece",
    pieces: m.pieces.map((a) => anchorOf(k, a)),
    ...(m.at === undefined ? {} : { box: boxAt(k, m.at, `${path}.at`) }),
    ...(m.alt === undefined ? {} : { alt: m.alt }),
    ...(m.remove === undefined ? {} : { remove: m.remove }),
  };
}

/** A crop in thousandths of a percent; some of the image must be left both ways. */
function cropAt(c: PictureCrop, path: string): ImageCrop {
  const of = (v: number | undefined): number => Math.round((v ?? 0) * 1000);
  const crop = { l: of(c.left), t: of(c.top), r: of(c.right), b: of(c.bottom) };
  if (crop.l + crop.r >= 100_000 || crop.t + crop.b >= 100_000)
    throw issue(path, "it leaves nothing of the image", "left and right, and top and bottom, of less than 100 together");
  return crop;
}

export function pictureOps(k: ParseKit, input: DeckPictureInput): DeckOp[] {
  const targets = input.targets ?? [];
  const adds = input.add ?? [];
  const masters = input.masters ?? [];
  if (targets.length === 0 && adds.length === 0 && masters.length === 0)
    throw issue("", "nothing to do", "targets, pictures to change, or add, pictures to add");
  const replaced: DeckOp[] =
    targets.length === 0
      ? []
      : [
          {
            op: "replace_picture",
            targets: targets.map((t, i) => {
              const anchor = anchorOf(k, t.anchor);
              return {
                anchor,
                expect: (t as { expect?: string }).expect ?? nameOf(k, anchor),
                image: t.image === undefined ? null : imageOf(k, t.image),
                ...(t.from === undefined ? {} : { from: anchorOf(k, t.from) }),
                ...(t.name === undefined ? {} : { name: t.name }),
                fit: t.fit ?? "fill",
                alt: t.alt ?? "",
                ...(t.altTitle === undefined ? {} : { altTitle: t.altTitle }),
                ...(t.link === undefined ? {} : { link: t.link }),
                ...(t.aspect === undefined ? {} : { aspect: t.aspect }),
                ...(t.crop === undefined ? {} : { crop: cropAt(t.crop, `targets[${i}].crop`) }),
              };
            }),
          },
        ];
  const added: DeckOp[] = adds.map((a, i) => {
    described(a.alt, `add[${i}].alt`);
    return {
      op: "add_picture",
      anchor: anchorOf(k, a.slide),
      image: imageOf(k, a.image),
      ...(a.name === undefined ? {} : { name: a.name }),
      alt: a.alt,
      box: a.at === undefined ? null : boxAt(k, a.at, `add[${i}].at`),
      ...(a.crop === undefined ? {} : { crop: a.crop === "fill" ? "fill" : cropAt(a.crop, `add[${i}].crop`) }),
      ...(a.into === undefined ? {} : { into: a.into }),
    };
  });
  return [...replaced, ...added, ...masters.map((m, i) => masterOp(k, m, i))];
}
