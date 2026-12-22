// How far down LibreOffice prints a sheet whose last rows hold borders or fills and no value. Under a column's last
// value it takes the rows by runs that look the same, and stops at the first run of 84 rows or more, bordered or plain;
// a print area it takes whole, but one from row 1 that ends more than 966 rows past that (ScAttrArray's
// GetLastVisibleAttr and ScPrintFunc's AdjustPrintArea in its source; measured with borders to rows 85, 86, 400, 999).
import type { XfIndex } from "@agentic-office/types";
import type { SheetModel, WorkbookModel } from "../sml/index.ts";
import { printArea } from "./extent.ts";
import { holds } from "./measure.ts";

const STOP = 84;
const SPARE = 966;
const PLAIN = "";

/** A column under its last value: the last row that prints, and the run of like rows from `start` to `end`. */
interface Below {
  last: number;
  look: string;
  start: number;
  end: number;
  stopped: boolean;
}

/** Takes the rows after the column's last one, up to `to`, as rows of one look. */
function take(c: Below, to: number, look: string): void {
  if (c.stopped || to <= c.end) return;
  if (look !== c.look) {
    close(c);
    [c.look, c.start] = [look, c.end + 1];
  }
  c.end = to;
}

/** Ends the run: too long, it stops the column there; else one that shows prints. */
function close(c: Below): void {
  if (c.end - c.start + 1 >= STOP) c.stopped = true;
  else if (c.look !== PLAIN && !c.stopped) c.last = c.end;
}

/** The last row LibreOffice prints a page for. */
export function printsTo(model: WorkbookModel, sheet: SheetModel): number {
  const looks = new Map<XfIndex, string>();
  const lookOf = (xf: XfIndex): string => {
    const known = looks.get(xf);
    if (known !== undefined) return known;
    const cls = model.styles.classOf(xf);
    const shows = cls !== undefined && (cls.fill !== null || cls.border);
    const look = shows ? JSON.stringify([cls.fill, model.styles.xf(xf)?.sides]) : PLAIN;
    looks.set(xf, look);
    return look;
  };
  const columns = new Map<number, Below>();
  for (const r of sheet.cells.rowNumbers())
    for (const c of sheet.cells.row(r)) {
      const below = columns.get(c.at.col) ?? { last: 0, look: PLAIN, start: 1, end: 0, stopped: false };
      columns.set(c.at.col, below);
      if (holds(c)) Object.assign(below, { last: r, look: PLAIN, start: r + 1, end: r, stopped: false });
      else {
        take(below, r - 1, PLAIN);
        take(below, r, lookOf(c.xf));
      }
    }
  let end = 0;
  for (const c of columns.values()) {
    close(c);
    end = Math.max(end, c.last);
  }
  if (sheet.print.page.area === null) return end;
  const area = printArea(sheet);
  return area?.top === 1 && area.bottom > end + SPARE ? end : Infinity;
}
