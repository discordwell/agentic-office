// P-A, the person-shaped view: each slide as a tree of pieces. A piece line puts metadata before words: anchor;
// placeholder name, else label; the label where it differs; the class where it is not the obvious one; the bullets
// it holds; its box; its fit; its flags; its facts; alt; what is kept; then a one-paragraph piece's words.
// Members, bullets and rows are indented two more spaces, a sub-point two more again.
import type {
  DeckViewSwitches,
  ParagraphView,
  PieceView,
  PlaceClass,
  SlideView,
  UnitView,
} from "../deck/index.ts";
import { chartLines } from "./chart.ts";
import { shownFlags } from "./flags.ts";
import { boxText, bulletSummary, fitText, flagText, plural, unitSummary } from "./words.ts";

export interface Lines {
  readonly arm: DeckViewSwitches;
  readonly places: readonly PlaceClass[];
  /** Every piece of the slide by anchor, for the piece an overlap names. */
  readonly pieces: ReadonlyMap<string, PieceView>;
}

export function piecesByAnchor(
  ps: readonly PieceView[],
  out: Map<string, PieceView> = new Map(),
): Map<string, PieceView> {
  for (const p of ps) {
    out.set(p.anchor, p);
    piecesByAnchor(p.children, out);
  }
  return out;
}

/** The words a piece prints on its own line: one unit of one paragraph its anchor stands for. */
export function ownWords(p: PieceView): string | null {
  const u = p.units.length === 1 ? p.units[0] : undefined;
  const only = u?.paragraphs.length === 1 ? u.paragraphs[0] : undefined;
  return u?.anchor === null && only?.anchor === null ? only.text : null;
}

/** The piece's geometry, fit and flags, as P-A, the plain view and search print them. */
export function placeParts(p: PieceView, l: Lines, flag: (t: string) => string): string[] {
  const parts: string[] = [];
  if (l.arm.geometry === "coarse") parts.push(p.coarse);
  else parts.push(p.box === null ? "box unknown" : boxText(p.box));
  const fit = l.arm.geometry === "flags" ? p.fit : null;
  if (fit !== null) parts.push(fitText(fit, bulletSummary(p) !== null));
  const flags = shownFlags(p.flags, l.arm).filter(
    (f) => fit === null || (f.flag !== "overflows" && f.flag !== "may_overflow"),
  );
  parts.push(...flags.map((f) => flag(flagText(f, l.pieces, l.places))));
  return parts;
}

function summaryOf(p: PieceView): string | null {
  const bullets = bulletSummary(p);
  if (bullets !== null) return bullets;
  const u = p.units.length === 1 ? p.units[0] : undefined;
  return u !== undefined && u.anchor === null && u.paragraphs.length > 1
    ? plural(u.paragraphs.length, "paragraph")
    : null;
}

export function pieceLine(p: PieceView, l: Lines, indent: string, box = true): string {
  const parts = [`{${p.anchor}} ${p.placeholder ?? p.label}`];
  if (p.placeholder !== null && p.label !== p.placeholder) parts.push(p.label);
  if (l.arm.view === "p_a" && l.arm.classes && p.klass !== null) parts.push(p.klass);
  const summary = summaryOf(p);
  if (summary !== null) parts.push(summary);
  const place = placeParts(p, l, (t) => t);
  parts.push(...(box ? place : place.slice(1)));
  parts.push(...p.facts);
  if (p.alt !== null) parts.push(`alt "${p.alt}"`);
  if (p.kept !== null) parts.push(`kept as is: ${p.kept}`);
  const words = ownWords(p);
  if (words !== null) parts.push(words);
  return `${indent}${parts.join(" · ")}`;
}

export function paragraphLine(x: ParagraphView, l: Lines, indent: string): string {
  const flags = shownFlags(x.flags, l.arm).map((f) => `${flagText(f, l.pieces, l.places)} · `);
  const bullet = x.bullet === null ? "" : `${x.bullet} `;
  const anchor = x.anchor === null ? "" : `{${x.anchor}} `;
  return `${indent}${anchor}${"  ".repeat(Math.max(0, x.level - 1))}${bullet}${flags.join("")}${x.text}`;
}

function unitLines(p: PieceView, u: UnitView, l: Lines, indent: string): string[] {
  if (ownWords(p) !== null) return [];
  if (u.anchor === null) return u.paragraphs.map((x) => paragraphLine(x, l, indent));
  return [
    `${indent}{${u.anchor}} ${u.bullets === null ? plural(u.paragraphs.length, "paragraph") : unitSummary(u)}`,
    ...u.paragraphs.map((x) => paragraphLine(x, l, `${indent}  `)),
  ];
}

/** A piece's line, then its bullets, its rows and its members, each two spaces in. */
export function pieceBlock(p: PieceView, l: Lines, indent: string, box = true): string[] {
  const inner = `${indent}  `;
  const rows = (p.table ?? []).map(
    (row, r) => `${inner}row ${r + 1} | ${row.map((c) => `{${c.anchor}} ${c.text} |`).join(" ")}`,
  );
  return [
    pieceLine(p, l, indent, box),
    ...(p.chart === null ? [] : chartLines(p.chart, inner)),
    ...p.units.flatMap((u) => unitLines(p, u, l, inner)),
    ...rows,
    ...p.children.flatMap((c) => pieceBlock(c, l, inner, box)),
  ];
}

export function notesLines(s: SlideView, l: Lines, indent: string, words: boolean): string[] {
  const n = s.notes.paragraphs.length;
  const head = `${indent}notes {${s.notes.anchor}}: ${n === 0 ? "none" : plural(n, "paragraph")}`;
  return [
    head,
    ...(words ? s.notes.paragraphs.map((x) => paragraphLine(x, l, `${indent}  `)) : []),
  ];
}

export function slideHead(s: SlideView): string {
  return [
    `{${s.anchor}} slide ${s.number}`,
    `"${s.layout}"`,
    ...(s.section === null ? [] : [`section "${s.section}"`]),
    ...(s.hidden ? ["hidden"] : []),
    ...(s.transition === null ? [] : [`transition ${s.transition}`]),
  ].join(" · ");
}

export function paSlideLines(
  s: SlideView,
  arm: DeckViewSwitches,
  places: readonly PlaceClass[],
): string[] {
  const l: Lines = { arm, places, pieces: piecesByAnchor(s.pieces) };
  return [
    slideHead(s),
    ...s.pieces.flatMap((p) => pieceBlock(p, l, "  ")),
    ...notesLines(s, l, "  ", true),
  ];
}
