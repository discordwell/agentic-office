// Words of a workbook in the colour of the ground they stand on, as headings in white whose dark fill was lost on the
// way: nobody sees that they are there. A colour the sheet wrote on that ground before is its author's own, and so are
// words hidden in a cell where a workbook that was given hides some too, as those for a screen reader over each table.
import { formatA1 } from "@agentic-office/types";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { areasOf } from "../xlsx/areas.ts";
import { faintAmong, type Faint } from "../xlsx/contrast.ts";
import { shownText } from "../xlsx/text.ts";
import { sheetsNow } from "./book-things.ts";
import { cut, some, type Finding } from "./things.ts";

/** A contrast to 1 under which words are taken for blank. */
const UNSEEN = 1.5;

/** The words of a sheet that nobody sees, but where a rule of the sheet may give them another colour. */
function unseen(m: WorkbookModel, s: SheetModel): Faint[] {
  const ruled = s.conditional.flatMap((c) => c.at);
  const filled = s.cells.rowNumbers().flatMap((r) => s.cells.row(r).filter((c) => c.input.kind !== "empty" || c.cached !== null));
  return faintAmong(m, s, filled, UNSEEN).flatMap((f) => {
    const cells = f.cells.filter(
      (c) => !ruled.some((a) => c.at.row >= a.top && c.at.row <= a.bottom && c.at.col >= a.left && c.at.col <= a.right) && shownText(c, m).trim() !== "",
    );
    return cells.length === 0 ? [] : [{ ...f, cells }];
  });
}

const addressOf = ({ at }: CellModel): string => `${at.row},${at.col}`;
/** The cells of a workbook whose words nobody sees, by their address on whatever sheet. */
const hiddenIn = (m: WorkbookModel): string[] => m.sheets.flatMap((s) => unseen(m, s).flatMap((f) => f.cells.map(addressOf)));

function faintOn(was: { readonly model: WorkbookModel; readonly sheet: SheetModel } | null, now: WorkbookModel, s: SheetModel, meant: (c: CellModel) => boolean): Finding[] {
  const found = unseen(now, s).map((f) => ({ ...f, cells: f.cells.filter((c) => !meant(c)) }));
  if (found.every((f) => f.cells.length === 0)) return [];
  const had = new Set((was === null ? [] : unseen(was.model, was.sheet)).map((f) => `${f.font} ${f.fill}`));
  return found.filter((f) => f.cells.length > 0 && !had.has(`${f.font} ${f.fill}`)).map((f) => {
    const one = f.cells.length === 1;
    const words = some(f.cells.map((c) => `"${cut(shownText(c, now), 32)}"`));
    const at = some(areasOf(f.cells.map((c) => c.at)).map((a) => formatA1(a, null)));
    return {
      key: `faint ${s.name} ${at}`,
      at: `sheet "${s.name}", ${at}`,
      seen: `${words} ${one ? "is" : "are"} there and nobody sees ${one ? "it" : "them"}: ${f.font} on ${f.fill}`,
      fix: `Give ${one ? "it" : "them"} a fill that shows ${one ? "it" : "them"}, or a font colour that reads`,
      rank: 1 as const,
    };
  });
}

/** What each worksheet shows that nobody sees. `was`: the workbook as it was, null for none; `given`: others the work was given, read only where something is hidden. */
export function faintFindings(was: WorkbookModel | null, now: WorkbookModel, given: () => readonly WorkbookModel[]): Finding[] {
  const before = new Map(was === null ? [] : [...sheetsNow(was, now)].map(([a, b]) => [b, a] as const));
  let hidden: ReadonlySet<string> | null = null;
  const meant = (c: CellModel): boolean => (hidden ??= new Set([...(was === null ? [] : [was]), ...given()].flatMap(hiddenIn))).has(addressOf(c));
  return now.sheets.flatMap((s) => {
    const sheet = before.get(s);
    return s.kind === "worksheet" && s.state === "visible" ? faintOn(was === null || sheet === undefined ? null : { model: was, sheet }, now, s, meant) : [];
  });
}
