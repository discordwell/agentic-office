// The look a workbook lost as a whole, in one line: its typeface, and the fills, lines and bold words that none of its
// cells has any more. Fills or lines that all went are said whoever changed them; the rest, which people also ask for,
// only beside one of these or where the workbook was made anew.
import type { CellModel, StyleClass, WorkbookModel } from "../../core/sml/index.ts";
import type { Sheets } from "./book-shifted.ts";
import type { BookRead } from "./book-things.ts";
import type { Finding } from "./things.ts";
import { madeAnew } from "./made-anew.ts";
import { faceTurned, Most, wholeLook, type Face, type Turn } from "./whole-look.ts";

/** Cells that hold something from which a look they share is the sheet's. */
const FEW = 3;
/** And from which its loss is one, whoever changed the file. */
const MANY = 12;

const holds = (c: CellModel | undefined): c is CellModel => c !== undefined && (c.input.kind !== "empty" || c.cached !== null);
const styled = (m: WorkbookModel, c: CellModel): StyleClass | undefined => m.styles.classOf(c.xf);

/** The cells of the old workbook that stand in the new one, each with its look there and here. */
function* stood(was: BookRead, now: BookRead, x: Sheets): Generator<Turn<StyleClass>> {
  for (const [s, to] of x.now) {
    const [rows, cols] = [x.rows(s).now, x.cols(s).now];
    for (const r of s.cells.rowNumbers())
      for (const c of s.cells.row(r)) {
        const at = to.cells.get(rows.get(r) ?? 0, cols.get(c.at.col) ?? 0);
        if (!holds(c) || !holds(at)) continue;
        const [a, b] = [styled(was.model, c), styled(now.model, at)];
        if (a !== undefined && b !== undefined) yield [a, b];
      }
  }
}

interface Look {
  readonly shows: (c: StyleClass) => boolean;
  /** What is said where none of the `n` cells that had it has it now, though others may, as those of a new sheet. */
  readonly gone: (n: number) => string;
  /** One that people also ask to have taken off. */
  readonly often?: true;
}
const LOOKS: readonly Look[] = [
  { shows: (c) => c.fill !== null && c.fill !== "FFFFFF", gone: (n) => `no fill in the ${n} cells that had one` },
  { shows: (c) => c.border, gone: (n) => `no lines round the ${n} cells that had them` },
  { shows: (c) => c.font.bold, gone: (n) => `nothing bold in the ${n} cells that were`, often: true },
];

export function rebuiltFindings(was: BookRead, now: BookRead, x: Sheets): Finding[] {
  const face = new Most<Turn<Face>>();
  const counts = LOOKS.map((look) => ({ look, had: 0, kept: 0 }));
  for (const [a, b] of stood(was, now, x)) {
    face.add([{ font: a.font.name, size: a.font.size }, { font: b.font.name, size: b.font.size }], 1);
    for (const c of counts) {
      if (c.look.shows(a)) c.had++;
      if (c.look.shows(b)) c.kept++;
    }
  }
  const lost = counts.filter(({ had, kept }) => kept === 0 && had >= FEW);
  const bare = lost.some(({ look, had }) => look.often !== true && had >= MANY);
  if (!bare && !madeAnew(was.doc, now.doc)) return [];
  return wholeLook("the workbook", [...faceTurned(face.get()), ...lost.map(({ look, had }) => look.gone(had))]);
}
