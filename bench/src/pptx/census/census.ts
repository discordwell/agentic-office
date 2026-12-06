// The deck census: one line per slide, piece, paragraph, table cell, notes paragraph, animation effect, build and
// transition; per master and layout; per kept part by hash; per section list, custom show and document property; and
// per class of the census's own (classes.ts). A save that changes only how a deck is written leaves every line as it
// was, since no line holds those facts: archive order and dates, attribute order and prefixes (lines are canonical
// JSON), app.xml's element order and a chart's caches.
import type { DeckRead, MasterRead, PieceRead, SlideRead } from "../reader/index.ts";
import { canon } from "../reader/index.ts";
import { classLines } from "./class-lines.ts";
import { idsToKeys, pieceKey, slideKey, walkPieces } from "./keys.ts";
import { keptHash } from "./kept.ts";
import { paragraphFacts, pieceFacts, slideFacts } from "./units.ts";

export type CensusArea =
  | "slide"
  | "piece"
  | "paragraph"
  | "cell"
  | "notes"
  | "animation"
  | "transition"
  | "master"
  | "part"
  | "section"
  | "property"
  | "class";
export const CENSUS_AREAS: readonly CensusArea[] = [
  "slide",
  "piece",
  "paragraph",
  "cell",
  "notes",
  "animation",
  "transition",
  "master",
  "part",
  "section",
  "property",
  "class",
];

export interface CensusLine {
  readonly area: CensusArea;
  readonly key: string;
  /** Canonical JSON of the facts a reader sees. */
  readonly value: string;
}
export interface Census {
  /** By "<area>|<key>". */
  readonly lines: ReadonlyMap<string, CensusLine>;
}

type Add = (area: CensusArea, key: string, value: unknown) => void;

function pieceLines(deck: DeckRead, slide: SlideRead, s: number, add: Add): void {
  const ids = idsToKeys(s, slide.pieces);
  const rel = (id: string): string | null => slide.rels.find((r) => r.id === id)?.part ?? null;
  for (const { path, piece } of walkPieces(slide.pieces)) {
    const key = pieceKey(s, path);
    const media = piece.picture === null ? null : rel(piece.picture.rel);
    add(
      "piece",
      key,
      pieceFacts(deck, slide, path, piece, {
        picture:
          piece.picture === null
            ? null
            : {
                media: media === null ? piece.picture.rel : keptHash(deck, media),
                linked: piece.picture.linked,
                crop: piece.picture.crop,
              },
        kept:
          piece.graphic === null
            ? null
            : piece.graphic.rels.map((id) => {
                const p = rel(id);
                return p === null ? null : keptHash(deck, p);
              }),
        connector:
          piece.connector === null
            ? null
            : [
                piece.connector.start === null
                  ? null
                  : (ids.get(piece.connector.start) ?? "missing"),
                piece.connector.end === null ? null : (ids.get(piece.connector.end) ?? "missing"),
              ],
        members: piece.children.length,
      }),
    );
    (piece.text?.paragraphs ?? []).forEach((p, i) =>
      add("paragraph", `${key}/p${i + 1}`, paragraphFacts(deck, slide, { piece: path }, i, p)),
    );
    piece.table?.rows.forEach((row, r) =>
      row.cells.forEach((cell, c) => {
        const at = { piece: path, cell: [r, c] as const };
        add("cell", `${key}/r${r + 1}c${c + 1}`, {
          spans: [cell.gridSpan, cell.rowSpan, cell.hMerge, cell.vMerge],
          paragraphs: (cell.text?.paragraphs ?? []).map((p, i) =>
            paragraphFacts(deck, slide, at, i, p),
          ),
        });
      }),
    );
  }
}

function timingLines(slide: SlideRead, s: number, add: Add): void {
  const ids = idsToKeys(s, slide.pieces);
  const key = (spid: number): string => ids.get(spid) ?? "missing";
  slide.timing?.effects.forEach((e, i) =>
    add("animation", `${slideKey(s)}/effect${i + 1}`, {
      preset: [e.presetClass, e.presetId, e.presetSubtype],
      node: e.nodeType,
      targets: e.targets.map((t) => [key(t.spid), t.paragraphs]),
    }),
  );
  slide.timing?.builds.forEach((b) =>
    add("animation", `${slideKey(s)}/build/${key(b.spid)}`, { build: b.build }),
  );
  if (slide.transition !== null) add("transition", slideKey(s), slide.transition);
}

function notesLines(deck: DeckRead, slide: SlideRead, s: number, add: Add): void {
  const body = slide.notes?.pieces.find((p) => p.placeholder?.type === "body");
  (body?.text?.paragraphs ?? []).forEach((p, i) =>
    add("notes", `${slideKey(s)}/p${i + 1}`, paragraphFacts(deck, slide, { notes: true }, i, p)),
  );
}

const placeholderFacts = (pieces: readonly PieceRead[]): unknown =>
  walkPieces(pieces).map(({ piece }) => ({
    ph: piece.placeholder,
    xfrm: piece.xfrm,
    lst:
      piece.text?.lstStyle === null || piece.text === null
        ? null
        : [...piece.text.lstStyle].sort((a, b) => a[0] - b[0]),
    body: piece.text?.bodyPr ?? null,
    geometry: piece.geometry,
    fill: piece.fill ?? null,
    text: piece.placeholder === null ? piece.text?.paragraphs.map((p) => p.runs) : null,
  }));

function masterLines(m: MasterRead, i: number, add: Add): void {
  const styles = (l: ReadonlyMap<number, unknown> | null): unknown =>
    l === null ? null : [...l].sort((a, b) => a[0] - b[0]);
  add("master", `master${i + 1}`, {
    theme:
      m.theme === null
        ? null
        : { name: m.theme.name, colors: m.theme.colors, fonts: m.theme.fonts },
    clrMap: m.clrMap,
    styles: [styles(m.txStyles.title), styles(m.txStyles.body), styles(m.txStyles.other)],
    pieces: placeholderFacts(m.pieces),
  });
  for (const l of m.layouts)
    add("master", `master${i + 1}/${l.name}`, {
      type: l.type,
      clrMapOvr: l.clrMapOvr,
      showMasterShapes: l.showMasterShapes,
      pieces: placeholderFacts(l.pieces),
    });
}

/** Parts whose facts other lines hold, and parts a writer rewrites on every save that no reader sees. */
const MODELLED = new Set([
  "officeDocument",
  "slide",
  "slideLayout",
  "slideMaster",
  "notesSlide",
  "notesMaster",
  "theme",
  "tableStyles",
  "extended-properties",
  "core-properties",
  "thumbnail",
  "presProps",
  "viewProps",
]);

function deckLines(deck: DeckRead, add: Add): void {
  const slideOf = new Map(deck.slides.map((s, i) => [s.id, slideKey(i)]));
  add(
    "section",
    "sections",
    deck.sections.map((s) => [s.name, s.slides.map((id) => slideOf.get(id) ?? "missing")]),
  );
  add(
    "section",
    "shows",
    deck.customShows.map((s) => [
      s.name,
      s.slides.map((id) => (id === null ? "missing" : (slideOf.get(id) ?? "missing"))),
    ]),
  );
  add(
    "property",
    "app",
    deck.app === null
      ? null
      : {
          titles: deck.app.titles,
          company: deck.app.facts["Company"] ?? null,
          manager: deck.app.facts["Manager"] ?? null,
          base: deck.app.facts["HyperlinkBase"] ?? null,
        },
  );
  add("property", "size", deck.size);
  add(
    "property",
    "defaultTextStyle",
    deck.defaultTextStyle === null ? null : [...deck.defaultTextStyle].sort((a, b) => a[0] - b[0]),
  );
  for (const part of deck.parts) {
    if (
      part.types.length === 0 ||
      part.types.some((t) => MODELLED.has(t)) ||
      part.name.toLowerCase().endsWith(".rels")
    )
      continue;
    add("part", part.name, {
      type: part.contentType,
      reached: part.types,
      hash: keptHash(deck, part.name),
    });
  }
}

export function census(deck: DeckRead): Census {
  const lines = new Map<string, CensusLine>();
  const add: Add = (area, key, value) =>
    lines.set(`${area}|${key}`, { area, key, value: canon(value) });
  deck.slides.forEach((slide, s) => {
    add("slide", slideKey(s), slideFacts(deck, slide));
    pieceLines(deck, slide, s, add);
    timingLines(slide, s, add);
    notesLines(deck, slide, s, add);
  });
  deck.masters.forEach((m, i) => masterLines(m, i, add));
  deckLines(deck, add);
  for (const [key, value] of classLines(deck)) add("class", key, value);
  return { lines };
}
