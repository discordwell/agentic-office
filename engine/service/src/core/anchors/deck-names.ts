// What names each unit of a deck (named.ts): a slide its number in the presentation's list and its words; a piece its
// number on the slide, its placeholder or name, and its words; a paragraph, a bullet group and a cell their words, as
// in a Word document. An editor can number slides and pieces anew, so no number counts against the words. A unit is
// named under the anchor of what holds it, so the holders come first.
import type { AnchorId, AnchorMap, DeckAnchorEntry, SlideKey } from "@agentic-office/types";
import { deckNodes, nodeKey, type DeckNode } from "../pieces/nodes.ts";
import { plainText } from "../pieces/text.ts";
import { pieceAt, type DeckModel, type PieceModel, type SlideModel, type TextBody } from "../pml/index.ts";
import { bindDeckAnchors } from "./deck-bind.ts";
import { namedByWords, NamedMap, storedNames, type UnitName } from "./named.ts";

/** The words of a body and of a piece, put together once: a deck made of another holds each it did not touch as it was. */
const LINES = new WeakMap<TextBody, readonly string[]>();
const WORDS = new WeakMap<PieceModel, string>();
const NONE: readonly string[] = [];

function linesOf(body: TextBody | null | undefined): readonly string[] {
  if (body == null) return NONE;
  const lines = LINES.get(body) ?? body.paragraphs.map(plainText);
  LINES.set(body, lines);
  return lines;
}

function wordsOf(p: PieceModel): string {
  const had = WORDS.get(p);
  if (had !== undefined) return had;
  const cells = p.table?.rows.flatMap((r) => r.cells.flatMap((c) => linesOf(c.text))) ?? [];
  const words = [...linesOf(p.text), ...cells, p.alt ?? "", ...p.children.map(wordsOf)].join(" ").trim();
  WORDS.set(p, words);
  return words;
}

/** What a piece is on its slide, whatever its words. */
const roleOf = (p: PieceModel): string =>
  p.placeholder === null ? p.name : `${p.placeholder.type} ${p.placeholder.idx}`;

function slideName(s: SlideModel): UnitName {
  const title = s.pieces.find((p) => p.placeholder?.type.toLowerCase().endsWith("title") === true);
  return {
    id: `slide#${s.key}`,
    own: `slide\u0001${title === undefined ? "" : wordsOf(title)}`,
    place: s.pieces.map(wordsOf).join(" "),
  };
}

/** The lines a paragraph or a bullet group is one of, and the words before a line of them. */
function lineName(kind: string, lines: readonly string[], at: number): UnitName {
  const before = lines.slice(0, at).findLast((l) => l !== "") ?? "";
  return namedByWords(kind, lines[at] ?? "", before);
}

function cellName(kind: string, p: PieceModel | null, r: number, c: number): UnitName {
  const row = (p?.table?.rows[r]?.cells ?? []).map((x) => linesOf(x.text).join(" "));
  const place = `${row.find((w) => w !== "") ?? ""}\u0001${c}`;
  return { id: "", own: `${kind}\u0001${row[c] ?? ""}`, place };
}

/** The unit's name under its holder's anchor, and that holder's place on the slide. */
function unitName(s: SlideModel, n: DeckNode, holder: (path: readonly number[]) => string): UnitName {
  const { path, kind } = n;
  const last = path.at(-1) ?? 0;
  const up = path.slice(0, -1);
  if (path[0] === -1)
    return kind === "notes"
      ? { id: `notes ${holder([])}`, own: `notes ${holder([])}`, place: "" }
      : lineName(`line ${holder([-1])}`, linesOf(s.notes?.body), last);
  if (kind === "piece" || kind === "member") {
    const p = pieceAt(s.pieces, path);
    const under = `piece ${holder(up)}`;
    if (p === null) return namedByWords(under, "", "");
    return { id: `${under}#${p.fileId}`, own: `${under}\u0001${roleOf(p)}`, place: wordsOf(p) };
  }
  if (kind === "cell") {
    const at = path.slice(0, -2);
    return cellName(`cell ${holder(at)}`, pieceAt(s.pieces, at), path.at(-2) ?? 0, last);
  }
  const p = pieceAt(s.pieces, up);
  if (p !== null && p.table === null)
    return lineName(`${kind === "bullet_group" ? "group" : "line"} ${holder(up)}`, linesOf(p.text), last);
  const cell = pieceAt(s.pieces, path.slice(0, -3))?.table?.rows[path.at(-3) ?? 0]?.cells[path.at(-2) ?? 0];
  return lineName(`line ${holder(up)}`, linesOf(cell?.text), last);
}

/** Each unit's entry by its node's key: units of one depth at a time, whose anchors `give` answers from their names. */
function namedUnits(
  deck: DeckModel,
  give: (names: readonly string[], nodes: readonly DeckNode[], depth: number) => readonly AnchorId[],
): Map<string, DeckAnchorEntry> {
  const slides = new Map<SlideKey, SlideModel>(deck.slides.map((s) => [s.key, s]));
  const depths = Map.groupBy(
    deckNodes(deck).filter((n) => n.required),
    (n) => n.path.length,
  );
  const held = new Map<string, AnchorId>();
  const out = new Map<string, DeckAnchorEntry>();
  for (const depth of [...depths.keys()].sort((a, b) => a - b)) {
    const nodes = depths.get(depth) ?? [];
    const names = storedNames(
      nodes.map((n) => {
        const s = slides.get(n.slide);
        if (s === undefined || n.kind === "slide") return s === undefined ? namedByWords("", "", "") : slideName(s);
        return unitName(s, n, (path) => held.get(`${n.slide}|${path.join(".")}`) ?? "");
      }),
    );
    const anchors = give(names, nodes, depth);
    nodes.forEach(({ slide, kind, path }, i) => {
      const [anchor, name] = [anchors[i], names[i]];
      if (anchor === undefined || name === undefined) return;
      if (kind !== "bullet_group") held.set(`${slide}|${path.join(".")}`, anchor);
      out.set(nodeKey(slide, kind, path), { format: "pptx", anchor, kind, slide, path, name });
    });
  }
  return out;
}

/** The anchors of a deck no map is kept of, the units of `last`, its file's last known version, keeping theirs. */
export function deckAnchors(
  deck: DeckModel,
  last?: AnchorMap<DeckAnchorEntry>,
): AnchorMap<DeckAnchorEntry> {
  const map = new NamedMap(last);
  const units = namedUnits(deck, (names, _, depth) => map.anchors(names, (e) => e.path.length === depth));
  return map.of(
    deckNodes(deck).flatMap((n) => units.get(nodeKey(n.slide, n.kind, n.path)) ?? []),
  );
}

/** The map with each entry's name in the deck as it is, to be stored with its version. */
export function withDeckNames(
  deck: DeckModel,
  map: AnchorMap<DeckAnchorEntry>,
): AnchorMap<DeckAnchorEntry> {
  const bound = bindDeckAnchors(deck, map);
  const units = namedUnits(deck, (_, nodes) =>
    nodes.flatMap((n) => bound.anchorOf(n.slide, n.kind, n.path) ?? []),
  );
  const names = new Map([...units.values()].map((e) => [e.anchor, e.name] as const));
  const entries = map.entries.map((e): DeckAnchorEntry => {
    const name = names.get(e.anchor);
    return name === undefined ? e : { ...e, name };
  });
  return { entries, retired: map.retired };
}
