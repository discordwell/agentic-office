// Cells put into a workbook in another typeface than all the others have: a script writes a new sheet, or a block beside
// the lists of an old one, into cells with no look of their own, and those show in the workbook's default, Calibri,
// where whoever made it set Arial on every cell. New rows and columns of a list are told as those (book-bare-rows.ts), and
// cells whose font names no typeface at all as that (book-faces.ts).
import { sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { isFilled } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel } from "@agentic-office/service/core/sml";
import type { XfIndex } from "@agentic-office/types";
import { bareCols } from "./book-bare-cols.ts";
import { formatsPut } from "./book-faces.ts";
import { cellsOn } from "./book-places.ts";
import { putRows } from "./book-put-rows.ts";
import type { BookLook } from "./parts.ts";

type Read = BookLook["now"];

/** Cells that a line is for: a note or two in the default are no block. */
const FEW = 8;
/** The share of the old cells in one typeface from which it is the workbook's, where none is in the default. */
const NEARLY = 0.9;

const filled = (s: SheetModel): CellModel[] => s.cells.rowNumbers().flatMap((r) => s.cells.row(r).filter(isFilled));
const faceOf = ({ model }: Read, xf: XfIndex): string => model.styles.classOf(xf)?.font.name ?? "";
const sizeOf = ({ model }: Read, xf: XfIndex): number => model.styles.classOf(xf)?.font.size ?? 0;
/** The look of a cell that nobody gave one. */
const PLAIN = 0 as XfIndex;

interface Own {
  readonly face: string;
  readonly size: number;
}
/** The typeface that nearly all of these cells have, and the size of most of those; null where some are in `plain`. */
function ownFace(read: Read, cells: readonly CellModel[], plain: string): Own | null {
  const by = Map.groupBy(cells, (c) => faceOf(read, c.xf));
  const [first] = [...by].sort((a, b) => b[1].length - a[1].length);
  if (first === undefined || first[0] === "" || by.has(plain) || first[1].length < cells.length * NEARLY) return null;
  const [size] = [...Map.groupBy(first[1], (c) => sizeOf(read, c.xf))].sort((a, b) => b[1].length - a[1].length);
  return { face: first[0], size: size?.[0] ?? 0 };
}

/** A sheet's cells that show in the default, where the sheet, or for a new one the whole workbook, had none so; one line a workbook. */
export function otherFaces(look: BookLook): Finding[] {
  const { was, now } = look;
  if (was === null) return [];
  const [face, usual] = [faceOf(now, PLAIN), sizeOf(now, PLAIN)];
  if (face === "" || faceOf(was, PLAIN) !== face) return [];
  const from = new Map([...sheetsNow(was.model, now.model)].map(([old, s]) => [s, old] as const));
  const [unnamed, rows] = [formatsPut(now), putRows(look)];
  const isPut = (sheet: SheetModel, { at: { row } }: CellModel): boolean => rows.some((r) => r.sheet === sheet && row >= r.first && row <= r.last);
  const whole = ownFace(was, was.model.sheets.flatMap(filled), face);
  const on = now.model.sheets.flatMap((sheet) => {
    const old = from.get(sheet);
    const own = old === undefined ? whole : ownFace(was, filled(old), face);
    if (own === null || sheet.kind !== "worksheet" || sheet.state !== "visible") return [];
    const cells = filled(sheet).filter((c) => faceOf(now, c.xf) === face && !unnamed.has(c.xf) && !isPut(sheet, c));
    // A sheet that somebody brought from another workbook has a look of its own.
    const bare = cells.filter((c) => (old === undefined ? c.xf === PLAIN : sizeOf(now, c.xf) === usual));
    if (cells.length < FEW || bare.length * 2 < cells.length) return [];
    // Where none is left in the old typeface and most have a look of their own, all of them were set in another; a
    // program that writes a sheet anew leaves them without one.
    const kept = (old === undefined ? now.model.sheets.filter((s) => from.has(s)) : [sheet]).flatMap(filled);
    const isLeft = kept.some((c) => faceOf(now, c.xf) === own.face);
    if (!isLeft && kept.filter((c) => c.xf !== PLAIN).length * 2 > kept.length) return [];
    return [{ sheet, cells, own, isNew: old === undefined, isLeft }];
  });
  const [first] = on;
  if (first === undefined) return [];
  const { sheet, cells, own, isNew, isLeft } = first;
  const others = isNew ? "the workbook" : isLeft ? "the rest of the sheet" : "the sheet";
  if (bareCols(look).some((f) => f.at.startsWith(`sheet "${sheet.name}"`) && f.seen.includes(`are in ${face}`))) return [];
  const more = on.length === 1 ? "" : `, and the same on ${on.length === 2 ? "one more sheet" : `${on.length - 1} more sheets`}`;
  const size = own.size === 0 || own.size === usual ? "" : `, and size ${own.size} where they are ${usual}`;
  return [
    {
      key: `other face ${sheet.name}`,
      at: isNew ? `sheet "${sheet.name}"` : cellsOn(sheet.name, cells.map((c) => c.at)),
      seen: `${isNew ? "its cells" : "these cells"} are in ${face}, the default of a cell with no look of its own, where ${others} ${isLeft ? "is" : "was"} in ${own.face}${more}`,
      fix: `Set ${own.face} on them${size} (openpyxl: f = copy(cell.font); f.name = "${own.face}"; cell.font = f)`,
      rank: 3,
    },
  ];
}
