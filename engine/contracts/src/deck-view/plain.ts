// The plain control: each slide as its text in tree order, every paragraph and cell with its anchor, then a flat
// shape list in tree order, group members flattened, with each shape's file record, box and the same geometry flags
// in their first words. No bullet groups, no classes, no departures.
import type { DeckViewSwitches, PieceView, SlideView } from "../deck/index.ts";
import {
  notesLines,
  ownWords,
  paragraphLine,
  piecesByAnchor,
  placeParts,
  type Lines,
} from "./pa.ts";
import { chartLines } from "./chart.ts";
import { plainFlag, plural, shortLabel } from "./words.ts";

const TITLES: ReadonlySet<string> = new Set(["title", "ctrTitle"]);
const flat = (ps: readonly PieceView[]): PieceView[] => ps.flatMap((p) => [p, ...flat(p.children)]);

function textLines(p: PieceView, l: Lines): string[] {
  const title = TITLES.has(p.file.placeholder?.type ?? "") ? "# " : "";
  const own = ownWords(p);
  if (own !== null) return [`  {${p.anchor}} ${title}${own}`];
  const paragraphs = p.units.flatMap((u) => u.paragraphs);
  const lines = paragraphs.map((x) =>
    paragraphLine({ ...x, bullet: null, text: `${title}${x.text}`, flags: [] }, l, "  "),
  );
  const rows = (p.table ?? []).map(
    (row) => `  | ${row.map((c) => `{${c.anchor}} ${c.text} |`).join(" ")}`,
  );
  const c = p.chart;
  const chart =
    c === null
      ? []
      : [
          `  {${p.anchor}} chart${c.title === null ? "" : ` "${c.title}"`}`,
          ...chartLines(c, "    "),
        ];
  return [...lines, ...rows, ...chart];
}

function shapeLine(p: PieceView, l: Lines): string {
  const f = p.file;
  const parts = [`{${p.anchor}} ${f.element} ${f.id} "${f.name}"`];
  if (f.placeholder !== null)
    parts.push(
      `placeholder ${f.placeholder.type}${f.placeholder.idx === 0 ? "" : ` idx ${f.placeholder.idx}`}`,
    );
  parts.push(...placeParts(p, l, plainFlag));
  const n = p.units.reduce((k, u) => k + u.paragraphs.length, 0);
  const own = ownWords(p);
  if (own !== null) parts.push(own);
  else if (n > 0) parts.push(plural(n, "paragraph"));
  else if (p.table !== null || p.kept !== null || p.chart !== null) parts.push(shortLabel(p));
  if (p.alt !== null) parts.push(`alt "${p.alt}"`);
  return `  ${parts.join(" · ")}`;
}

export function plainSlideLines(
  s: SlideView,
  arm: DeckViewSwitches,
  total: number,
  draft: number,
): string[] {
  const l: Lines = { arm, places: [], pieces: piecesByAnchor(s.pieces) };
  const head = [
    `SLIDE ${s.number} of ${total} {${s.anchor}}`,
    `layout "${s.layout}"`,
    ...(s.section === null ? [] : [`section "${s.section}"`]),
    ...(s.hidden ? ["hidden"] : []),
    ...(s.transition === null ? [] : [`transition ${s.transition}`]),
    `draft ${draft}`,
  ].join(" · ");
  const pieces = flat(s.pieces);
  return [
    head,
    "text:",
    ...pieces.flatMap((p) => textLines(p, l)),
    ...notesLines(s, l, "  ", true),
    "shapes:",
    ...pieces.map((p) => shapeLine(p, l)),
    ...notesLines(s, l, "  ", false),
  ];
}
