// Words that run up the side of a box or a table's cell, a label turned a quarter, and have no room along it. A word it
// breaks inside itself is a fault for as long as it stands (broken-words.ts). One a save wrote, or whose box it made
// shorter, is named by that save alone where it takes more lines than the box is wide for, or has less than a letter to
// spare: one program breaks its last letter off where another does not. Each ⚑ names the h that gives it room.
import { oneLine } from "@agentic-office/service/ao/deck";
import { frameOf, packMetrics, uprightRoom, type BodyFit, type UprightRoom } from "@agentic-office/service/core/fit";
import { plainText } from "@agentic-office/service/core/pieces";
import type { PieceModel, TextAt, TextBody } from "@agentic-office/service/core/pml";
import type { Box, Emu } from "@agentic-office/types";
import type { Before, LineCtx } from "./lone-words.ts";
import { heldBefore } from "./para-words.ts";
import { sizeFact, sizeFacts } from "./text-size.ts";
import { wroteCell } from "./wrote-cell.ts";

const IN = 914_400;
const H = / · x [\d.-]+ y [\d.-]+ w [\d.]+ h ([\d.]+)/u;
const hundredths = (emu: number): string => (Math.ceil((emu / IN) * 100 - 0.01) / 100).toFixed(2);

/** Upright words that have no room, or just enough. */
interface Tight extends UprightRoom {
  readonly words: string;
  /** The piece's own h that gives them room, in EMU, and whether the slide has the room for it. */
  readonly h: number;
  readonly onSlide: boolean;
}

function tightIn(c: LineCtx, p: PieceModel, body: TextBody, box: Box, at: TextAt): Tight | null {
  const room = uprightRoom(body, box, c.deck, c.slide, at, packMetrics());
  if (room === null) return null;
  const words = oneLine(body.paragraphs.map(plainText).join(" "));
  const h = (p.box.h * room.height) / box.h;
  return { ...room, words, h, onSlide: p.box.y + h <= c.deck.size.cy };
}

/** Whether the box surely breaks a word of them inside itself. */
const broken = (t: Tight): boolean => t.k === "cut" && t.broken !== null;

/** The ⚑ of words in `where`, "its upright box"; `who` is what breaks a word, the words or their column. */
function flag(t: Tight, who: string, where: string): string {
  const h = `\`h ${hundredths(t.h)}\``;
  if (broken(t))
    return `⚑ ${who} breaks "${t.broken ?? ""}" inside the word, which is longer than ${where}: give it a larger h, a smaller \`text N pt\`, or a shorter word${t.onSlide ? `; ${h} keeps it whole` : ""}`;
  const answer = `${t.onSlide ? h : "a smaller `text N pt`, or fewer letters,"} gives it room`;
  return t.k === "cut"
    ? `⚑ "${t.words}" takes more lines than ${where} is wide for: ${answer}`
    : `⚑ "${t.words}" has less than a letter to spare along ${where}, and PowerPoint may break its last letter off: ${answer}`;
}

/** Whether the piece is new, or its line before the save gave it a larger h or another text size. */
function remade(c: LineCtx, p: PieceModel, line: string | undefined): boolean {
  if (line === undefined) return true;
  const head = line.split(": ")[0] ?? "";
  const size = sizeFacts(c.deck, c.deck.slides.indexOf(c.slide)).get(p);
  return p.box.h / IN < Number(H.exec(head)?.[1] ?? 0) - 0.005 || size !== sizeFact(head.split(" · "));
}

/** The ⚑ of a piece's own upright words; `before` null at an open, which names a broken word alone. */
function ownWords(c: LineCtx, p: PieceModel, before: Before | null): string[] {
  if (p.text === null) return [];
  const f = frameOf(c.slide, c.path, p);
  const t = tightIn(c, p, p.text, { x: 0 as Emu, y: 0 as Emu, w: f.w, h: f.h }, { piece: c.path });
  if (t === null) return [];
  const was = before?.lines.get(c.view.anchor);
  const wrote = (): boolean =>
    was === undefined || p.text?.paragraphs.some((x) => !heldBefore(plainText(x), was)) === true || remade(c, p, was[0]);
  return broken(t) || (before !== null && wrote()) ? [flag(t, `"${t.words}"`, "its upright box")] : [];
}

/** The ⚑ of a table's upright cells, one for each column: a row grows for its level words, and not for these. */
function inCells(c: LineCtx, p: PieceModel, cells: readonly BodyFit[], before: Before | null): string[] {
  const rows = p.table?.rows ?? [];
  if (!rows.some((r) => r.cells.some((x) => x.vert !== null))) return [];
  const wrote = before === null ? () => false : wroteCell(c, p, before);
  const all = before !== null && remade(c, p, before.lines.get(c.view.anchor)?.[0]);
  const cellAt = (b: BodyFit) => rows[b.cell?.[0] ?? -1]?.cells[b.cell?.[1] ?? -1];
  const heights = rows.map((row, r) =>
    Math.max(row.h, ...cells.flatMap((b) => (b.cell?.[0] === r && cellAt(b)?.rowSpan === 1 ? [b.layout.needs] : []))),
  );
  const worst = new Map<number, Tight>();
  for (const b of cells) {
    const [cell, at] = [cellAt(b), b.cell];
    if (cell === undefined || at === undefined) continue;
    const high = heights.slice(at[0], at[0] + cell.rowSpan).reduce((n, h) => n + h, 0);
    const t = tightIn(c, p, cell.text, { ...b.box, h: high as Emu }, { piece: c.path, cell: at });
    if (t === null || !(broken(t) || all || wrote(at[0], at[1]))) continue;
    const had = worst.get(at[1]);
    if (had === undefined || (broken(t) && !broken(had)) || (broken(t) === broken(had) && t.h > had.h)) worst.set(at[1], t);
  }
  return [...worst].map(([k, t]) => flag(t, `column ${k + 1}`, "its upright cell"));
}

/** The ⚑ lines of piece `p`'s upright words, `cells` its table's cell fits. */
export const uprightWords = (c: LineCtx, p: PieceModel, cells: readonly BodyFit[], before: Before | null): string[] => [
  ...ownWords(c, p, before),
  ...inCells(c, p, cells, before),
];
