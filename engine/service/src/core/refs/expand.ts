// Shared groups before a line change: a group whose ref the change cuts, or one where the change would give a member
// a formula other than its master's shifted formula translated to it (a group whose references straddle the line), is
// expanded first: each member gets its own <f>, through sheet-write's expandedCell, and t, si and ref go. Only those
// groups' cells change. A group the change moves, or grows alike in every member, stays shared; the cells holder
// declares each follower rule 6 grew.
import type { PartName } from "@agentic-office/types";
import { translateFormula, type FormulaSite } from "../formula/index.ts";
import type { PartEdit } from "../opc/index.ts";
import type { CellModel, SheetModel } from "../sml/index.ts";
import { expandedCell } from "../sheet-write/index.ts";
import { spliceXml } from "../xml/index.ts";
import { shiftStored, siteOf } from "./formulas.ts";
import { tokensOf } from "./sheet-xml.ts";
import { crosses, isDeleted, shiftCell, type Change } from "./span.ts";
import type { HolderBook } from "./types.ts";

interface Group {
  readonly master: CellModel;
  readonly members: CellModel[];
}

function groupsOf(sheet: SheetModel): Group[] {
  const by = new Map<number, CellModel[]>();
  const masters: CellModel[] = [];
  for (const r of sheet.cells.rowNumbers())
    for (const c of sheet.cells.row(r)) {
      const si = c.formula?.shared?.si;
      if (si === undefined) continue;
      const list = by.get(si);
      if (list === undefined) by.set(si, [c]);
      else list.push(c);
      if (c.formula?.storage === "shared_master") masters.push(c);
    }
  return masters.flatMap((m) => {
    const members = by.get(m.formula?.shared?.si ?? -1);
    return members === undefined ? [] : [{ master: m, members }];
  });
}

/** Whether the group's master reads the changed sheet at all; if not, the change leaves every member as it is. */
function readsChanged(g: Group, sheet: SheetModel, c: Change): boolean {
  return (g.master.formula?.refs ?? []).some((r) => {
    if (r.kind === "external" || r.kind === "structured" || r.kind === "name") return false;
    if (r.kind === "three_d") return true;
    return (r.sheet ?? sheet.key) === c.sheet;
  });
}

const placeAfter = (m: CellModel, edited: boolean, c: Change): { row: number; col: number } =>
  (edited ? shiftCell(m.at, c) : null) ?? { row: m.at.row, col: m.at.col };

/** The change keeps the group whole: every member's shifted formula, rule 6 included, is the master's translated. */
function keptWhole(g: Group, site: FormulaSite, edited: boolean, c: Change): boolean {
  const master = shiftStored(g.master.formula?.stored ?? "", site, c, g.master.at.row);
  if (!master.ok) return false;
  const from = placeAfter(g.master, edited, c);
  return g.members.every((m) => {
    const own = shiftStored(m.formula?.stored ?? "", site, c, m.at.row);
    return (
      !own.ok || translateFormula(master.text, from, placeAfter(m, edited, c))?.text === own.text
    );
  });
}

function mustExpand(g: Group, sheet: SheetModel, c: Change, site: FormulaSite): boolean {
  const edited = sheet.key === c.sheet;
  const ref = g.master.formula?.shared?.ref;
  const line = (m: CellModel): number => (c.axis === "row" ? m.at.row : m.at.col);
  if (edited && g.members.every((m) => isDeleted(c, line(m)))) return false;
  if (edited && ref !== undefined && crosses(ref, c)) return true;
  return readsChanged(g, sheet, c) && !keptWhole(g, site, edited, c);
}

/** The edits that expand every group the change would not keep whole; empty when it keeps them all. */
export function expansionEdits(book: HolderBook, c: Change): PartEdit[] {
  const edits: PartEdit[] = [];
  for (const sheet of book.model.sheets) {
    if (sheet.kind !== "worksheet" || sheet.part === null) continue;
    const site = siteOf(book.model, sheet.key);
    const members = groupsOf(sheet)
      .filter((g) => mustExpand(g, sheet, c, site))
      .flatMap((g) => g.members);
    if (members.length === 0) continue;
    const part: PartName = sheet.part;
    const text = tokensOf(book.doc, part).source;
    const splices = members.map((m) => {
      const { start, end } = sheet.cells.srcOf(m);
      return { from: start, to: end, text: expandedCell(text.slice(start, end), m.formula?.stored ?? "") };
    });
    edits.push({ part, text: spliceXml(text, splices) });
  }
  return edits;
}
