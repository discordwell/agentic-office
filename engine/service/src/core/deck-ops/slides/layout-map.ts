// Which placeholder of the new layout each of the slide's placeholders goes to: the one `put` names, else the one of
// the same name, else the one of the same kind, left to right; dates, footers and slide numbers by their type. A filled
// placeholder with no counterpart refuses with placeholder_unmapped, so no content is left floating; an empty one goes,
// and each placeholder of the new layout that nothing maps to is added empty, as PowerPoint does on a layout change
// (inferred). A date, footer or slide number the new layout lacks goes too (inferred: the layout's header and footer
// settings draw them).
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import type { BoundDeck } from "../../anchors/deck-bind.ts";
import { hasText } from "../../pieces/members.ts";
import { inheritedBox, matchPlaceholder } from "../../pml/match.ts";
import {
  placeholderName,
  type DeckModel,
  type LayoutModel,
  type MasterModel,
  type PieceModel,
  type PlaceholderModel,
  type SlideModel,
} from "../../pml/index.ts";
import { FOOTERS } from "./new-slide.ts";

export interface Mapped {
  /** The piece's index in the slide's shape tree. */
  readonly i: number;
  readonly piece: PieceModel;
  readonly to: PlaceholderModel;
}
export interface LayoutMap {
  readonly mapped: readonly Mapped[];
  /** Empty placeholders with no counterpart, and footers the new layout lacks: they go. */
  readonly dropped: readonly { readonly i: number; readonly piece: PieceModel }[];
  /** New layout placeholders nothing maps to, to add empty. */
  readonly added: readonly PlaceholderModel[];
}

const fold = (s: string): string => s.trim().toLowerCase();
/** The kind a person names a placeholder by: a centred title is a title, obj and body are content. */
const kindOf = (type: string): string =>
  type === "ctrTitle" ? "title" : type === "obj" || type === "body" ? "content" : type;

function filled(p: PieceModel): boolean {
  if (p.kind !== "text" && p.kind !== "shape") return true;
  return p.text?.paragraphs.some(hasText) ?? false;
}

const leftToRight = (a: { x: number; y: number }, b: { x: number; y: number }): number =>
  a.x - b.x || a.y - b.y;

/** A new layout placeholder's box on the slide: its own, else its master's. */
export function placeBox(
  layout: LayoutModel,
  master: MasterModel | null,
  ph: PlaceholderModel,
): ReturnType<typeof inheritedBox> {
  return inheritedBox(matchPlaceholder(layout, master, { type: ph.type, idx: ph.idx }));
}

function putTargets(
  bound: BoundDeck,
  slide: SlideModel,
  layout: LayoutModel,
  put: Readonly<Record<string, string>>,
  map: Map<number, PlaceholderModel>,
): RefusalReason | null {
  for (const [anchor, name] of Object.entries(put)) {
    const n = bound.nodeOf(anchor as AnchorId);
    const i = n?.slide === slide.key && n.kind === "piece" ? (n.path[0] ?? -1) : -1;
    const box = slide.pieces[i]?.kind === "text";
    if (i < 0 || slide.pieces[i]?.placeholder == null)
      return {
        code: "wrong_unit",
        anchor: anchor as AnchorId,
        is: box ? "text" : (n?.kind ?? "piece"),
        wants: box
          ? "a placeholder of the slide: change the layout with it left out of put, then move its paragraphs into the new placeholder"
          : "a placeholder of the slide",
        tool: box ? "deck.bullets" : null,
        suggestion: null,
      };
    const to = layout.placeholders.find((p) => fold(p.name) === fold(name));
    if (to === undefined)
      return {
        code: "placeholder_not_found",
        layout: layout.name,
        name,
        placeholders: layout.placeholders.map((p) => p.name),
      };
    if ([...map.values()].includes(to))
      return {
        code: "invalid_input",
        issues: [
          {
            path: "put",
            problem: `two pieces put in "${name}"`,
            expected: "one piece per placeholder",
            didYouMean: null,
          },
        ],
      };
    map.set(i, to);
  }
  return null;
}

export function mapLayout(
  bound: BoundDeck,
  deck: DeckModel,
  slide: SlideModel,
  layout: LayoutModel,
  put: Readonly<Record<string, string>>,
): LayoutMap | RefusalReason {
  const map = new Map<number, PlaceholderModel>();
  const bad = putTargets(bound, slide, layout, put, map);
  if (bad !== null) return bad;
  const free = (): PlaceholderModel[] =>
    layout.placeholders.filter((p) => ![...map.values()].includes(p));
  const own = slide.pieces.flatMap((piece, i) =>
    piece.placeholder === null || map.has(i) ? [] : [{ i, piece }],
  );
  for (const o of own) {
    const name = placeholderName(deck, slide, o.piece);
    const type = o.piece.placeholder?.type ?? "obj";
    const hit = free().find((p) =>
      FOOTERS.has(type)
        ? p.type === type
        : !FOOTERS.has(p.type) && name !== null && fold(p.name) === fold(name),
    );
    if (hit !== undefined) map.set(o.i, hit);
  }
  const rest = own
    .filter((o) => !map.has(o.i))
    .sort((a, b) => leftToRight(a.piece.box, b.piece.box));
  for (const o of rest) {
    const kind = kindOf(o.piece.placeholder?.type ?? "obj");
    if (FOOTERS.has(o.piece.placeholder?.type ?? "")) continue;
    const master = deck.masters.find((m) => m.part === slide.master) ?? null;
    const hit = free()
      .filter((p) => !FOOTERS.has(p.type) && kindOf(p.type) === kind)
      .sort((a, b) =>
        leftToRight(
          placeBox(layout, master, a)?.box ?? { x: 0, y: 0 },
          placeBox(layout, master, b)?.box ?? { x: 0, y: 0 },
        ),
      )[0];
    if (hit !== undefined) map.set(o.i, hit);
  }
  const lost = own.filter((o) => !map.has(o.i));
  const stuck = lost.find((o) => filled(o.piece) && !FOOTERS.has(o.piece.placeholder?.type ?? ""));
  if (stuck !== undefined) {
    const anchor = bound.anchorOf(slide.key, "piece", [stuck.i]);
    if (anchor !== null)
      return {
        code: "placeholder_unmapped",
        anchor,
        layout: layout.name,
        free: free()
          .filter((p) => !FOOTERS.has(p.type))
          .map((p) => p.name),
      };
  }
  return {
    mapped: [...map].map(([i, to]) => ({ i, piece: slide.pieces[i] as PieceModel, to })),
    dropped: lost,
    added: free().filter((p) => !FOOTERS.has(p.type)),
  };
}
