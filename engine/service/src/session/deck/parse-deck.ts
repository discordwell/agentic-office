// deck.bullets, deck.place and deck.picture inputs as deck ops. A bullets op is exactly one of a level change and a
// move; a place call is one op with at least one of its actions; a picture's `image` names a file of the session,
// which the session's door resolves to its FileId. pa-expect-optional's targets may leave out `expect`, and then the
// op is given the piece's own name, so the label guard holds by construction.
import type {
  DeckBulletsInput,
  DeckPictureInput,
  DeckPlaceInput,
  RefusalReason,
} from "@agentic-office/contracts";
import type { AnchorId, DeckOp, FileId, PlaceOp } from "@agentic-office/types";
import { bindDeckAnchors } from "../../core/anchors/deck-bind.ts";
import { unitAt } from "../../core/deck-write/units.ts";
import { anchorOf, issue, lengthAt, need, Refusal, type ParseKit } from "./parse-kit.ts";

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

export function placeOps(k: ParseKit, input: DeckPlaceInput): DeckOp[] {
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
  return [
    {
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
      ...(input.row === undefined ? {} : { row: input.row }),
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
            },
          }),
    },
  ];
}

const EDGES = ["left", "center", "right", "top", "middle", "bottom"] as const;
const ORDERS = ["front", "back", "forward", "backward"] as const;
function oneOf<T extends string>(value: string, allowed: readonly T[], path: string): T {
  const hit = allowed.find((a) => a === value);
  if (hit === undefined) throw issue(path, `"${value}" is not one of them`, allowed.join(", "));
  return hit;
}

/** A file of the session by the name the deck header lists, as its FileId. */
function imageOf(k: ParseKit, name: string): FileId {
  const files = k.attachments.list();
  const hit = files.find((f) => f.name === name || f.name.toLowerCase() === name.toLowerCase());
  if (hit !== undefined) return hit.file;
  const reason: RefusalReason = {
    code: "image_unreadable",
    image: name,
    why: "not_found",
    files: files.map((f) => f.name),
  };
  throw new Refusal(reason);
}

export function pictureOps(k: ParseKit, input: DeckPictureInput): DeckOp[] {
  const targets = input.targets ?? [];
  const adds = input.add ?? [];
  if (targets.length === 0 && adds.length === 0)
    throw issue("", "nothing to do", "targets, pictures to change, or add, pictures to add");
  const replaced: DeckOp[] =
    targets.length === 0
      ? []
      : [
          {
            op: "replace_picture",
            targets: targets.map((t) => {
              const anchor = anchorOf(k, t.anchor);
              return {
                anchor,
                expect: (t as { expect?: string }).expect ?? nameOf(k, anchor),
                image: t.image === undefined ? null : imageOf(k, t.image),
                fit: t.fit ?? "fill",
                alt: t.alt ?? "",
                ...(t.altTitle === undefined ? {} : { altTitle: t.altTitle }),
                ...(t.aspect === undefined ? {} : { aspect: t.aspect }),
              };
            }),
          },
        ];
  const added: DeckOp[] = adds.map((a, i) => {
    if (a.alt.trim() === "")
      throw issue(
        `add[${i}].alt`,
        "empty",
        "a description of the picture for people who cannot see it",
      );
    const at = a.at;
    return {
      op: "add_picture",
      anchor: anchorOf(k, a.slide),
      image: imageOf(k, a.image),
      alt: a.alt,
      box:
        at === undefined
          ? null
          : {
              x: lengthAt(k, at.x, `add[${i}].at.x`),
              y: lengthAt(k, at.y, `add[${i}].at.y`),
              w: lengthAt(k, at.w, `add[${i}].at.w`),
              h: lengthAt(k, at.h, `add[${i}].at.h`),
            },
    };
  });
  return [...replaced, ...added];
}
