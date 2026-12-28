// The cells a call moves, cut and put where they go before its other edits are planned, with whatever reads them or lies
// on them, and what counts other cells for it worked out anew.
import { replaceParts } from "@agentic-office/service/core";
import { withoutChain } from "@agentic-office/service/core/book-join";
import { formulaCells, graphOf, keyOf, nameOf, sheetNamesOf } from "@agentic-office/service/core/calc";
import { readFormula, type FormulaForm, type FormulaRef } from "@agentic-office/service/core/formula";
import { cutCells, landing, type Cut, type CutRefusal } from "@agentic-office/service/core/refs";
import { circularRefusal } from "@agentic-office/service/core/sheet-ops";
import { readWorkbook, type CellModel, type WorkbookModel } from "@agentic-office/service/core/sml";
import type { Area, CellAt, SheetKey } from "@agentic-office/types";
import type { Refusal } from "../types.ts";
import { addressOf, cellsSaid, isPlace, meets, placeOf } from "./address.ts";
import type { Numbered } from "./plan.ts";
import type { Reader } from "./reader.ts";
import { refusalSaid } from "./said.ts";
import { workedOut, type InMemory } from "./session.ts";
import { goes } from "./window.ts";

/** An edit that the plan refuses in its own words. */
class Unplaced extends Error {}

function cutsIn(model: WorkbookModel, edits: Numbered): { readonly k: number; readonly cut: Cut }[] {
  return edits.flatMap(([k, e]) => {
    if (typeof e !== "object" || e === null || !("move" in e) || typeof e.move !== "string" || typeof e.to !== "string") return [];
    const refuse = (): never => { throw new Unplaced(); };
    try {
      const { from, to, down, along } = goes(e.move, e.to, true, { place: (address) => { const p = placeOf(model, address); return isPlace(p) ? p : refuse(); }, refuse });
      return down === 0 && along === 0 && to === from.sheet ? [] : [{ k, cut: { sheet: from.sheet.key, area: from.area, to: to.key, down, along } }];
    } catch (error) {
      if (error instanceof Unplaced) return [];
      throw error;
    }
  });
}

function refusalOf(model: WorkbookModel, { why, cut, what }: CutRefusal, edit: number | null): Refusal {
  const sheet = model.sheets.find((s) => s.key === cut.sheet)?.name ?? "";
  const [from, things] = [addressOf(sheet, cellsSaid(cut.area)), what.length < 2 ? (what[0] ?? "") : `${what.slice(0, -1).join(", ")} and ${what.at(-1)}`];
  const said = {
    things: `On ${from} there is ${things}, which goes with its cells on their own sheet and to no other one: take it off first, or move the cells within ${sheet}.`,
    parted: `Only a part of ${things} on ${from} would go: name all the cells it is on, or take it off first.`,
    taken: `Where ${from} would go there is ${things}: take it off first, or name other cells in \`to\`.`,
    pivot: `${from}, or the cells it would go to, hold ${things}, which Excel alone moves.`,
  }[why];
  return { edit, code: why === "taken" ? "move_taken" : why === "pivot" ? "move_pivot" : "move_parts", said };
}

/** References whose cells a formula's text tells. */
const PLAIN: ReadonlySet<FormulaRef["kind"]> = new Set(["cell", "range", "whole_rows", "whole_cols", "external"]);

/** The formula cells that read one of some areas: told by who reads what, but for those of whose forms `isReached` is to say it cell by cell. */
function reachedBy(model: WorkbookModel, areas: readonly { readonly sheet: SheetKey; readonly area: Area }[], isReached: (c: CellModel) => boolean): readonly CellAt[] {
  const names = sheetNamesOf(model);
  const [told, each] = [new Set<FormulaForm>(), [] as CellAt[]];
  for (const s of model.sheets)
    for (const p of s.cells.parts)
      for (const [form, places] of p.forms ?? []) {
        if (told.has(form)) continue;
        if (form.volatile !== "indirect" && form.parsed && readFormula(form.stored, names).refs.every((r) => PLAIN.has(r.kind))) told.add(form);
        else for (const n of places) { const c = p.cell?.(n); if (c !== undefined && isReached(c)) each.push(c.at); }
      }
  const isTold = (at: CellAt): boolean => {
    const s = model.sheets.find((x) => x.key === at.sheet);
    const p = s?.cells.parts[s.cells.pieceOf(at.row)];
    const form = p?.formAt?.(p.columns?.cellAt(at.row, at.col) ?? -1);
    return form !== undefined && told.has(form);
  };
  const graph = graphOf(model);
  const read = areas.flatMap(({ sheet, area }) => graph.reading(sheet, (r) => meets(r, area)).filter(isTold));
  const tab = new Map(model.sheets.map((s, k) => [s.key, k]));
  return [...new Map([...read, ...each].map((at) => [keyOf(at), at])).values()].sort((a, b) => (tab.get(a.sheet) ?? 0) - (tab.get(b.sheet) ?? 0) || a.row - b.row || a.col - b.col);
}

export interface WithCuts {
  readonly at: InMemory;
  /** The cells each edit took and where they stand now, by sheet key. */
  readonly cuts: readonly { readonly k: number; readonly cut: Cut }[];
}

/** `more`: cells that go besides, to make room for rows of an edit. */
export async function withCuts(from: InMemory, edits: Numbered, reader: Reader, limitMs: number, more: WithCuts["cuts"] = []): Promise<WithCuts | { readonly refused: Refusal[] }> {
  const { doc, model } = from.book;
  const cuts = [...cutsIn(model, edits), ...more];
  if (cuts.length === 0) return { at: from, cuts };
  const fault = (): { readonly refused: Refusal[] } => ({ refused: [{ edit: cuts[0]?.k ?? null, code: "core_fault", said: "The cells could not be moved, which is a fault of ao and not of the edit." }] });
  const made = cutCells({ doc, model }, cuts.map((c) => c.cut));
  if ("why" in made) return { refused: [refusalOf(model, made, cuts.find((c) => c.cut === made.cut)?.k ?? null)] };
  const parts = replaceParts(doc, made);
  const read = parts.ok ? readWorkbook(parts.doc) : null;
  if (!parts.ok || read?.ok !== true) return fault();
  // What reads a cell that went, or one that stood where they went, counts other values now.
  const areas = cuts.flatMap(({ cut }) => [{ sheet: cut.sheet, area: cut.area }, { sheet: cut.to, area: landing(cut) }]);
  const reads = (refs: readonly FormulaRef[], on: SheetKey, deep = 0): boolean =>
    refs.some((r) => {
      if (r.kind === "cell" || r.kind === "range") return areas.some((a) => a.sheet === (r.sheet ?? on) && meets(a.area, r.range));
      if (r.kind === "whole_rows") return areas.some((a) => a.sheet === (r.sheet ?? on) && a.area.top <= r.last && r.first <= a.area.bottom);
      if (r.kind === "whole_cols") return areas.some((a) => a.sheet === (r.sheet ?? on) && a.area.left <= r.last && r.first <= a.area.right);
      const named = r.kind === "name" && deep < 12 ? nameOf(read.model, r.name, r.sheet ?? on) : undefined;
      return r.kind === "name" ? named !== undefined && reads(named.refs, on, deep + 1) : r.kind !== "external";
    });
  const isReached = (c: CellModel): boolean => c.formula !== null && (c.formula.volatile === "indirect" || reads(c.formula.refs, c.at.sheet));
  const reached = reachedBy(read.model, areas, isReached);
  const circle = circularRefusal(read.model, reached);
  if (circle !== null && circularRefusal(model, formulaCells(model).map((c) => c.at)) === null) return { refused: [{ edit: cuts[0]?.k ?? null, code: circle.code, said: refusalSaid(circle) }] };
  const { at } = await workedOut(from, reader, reached, limitMs, withoutChain(from.book, { doc: parts.doc, model: read.model }));
  return { at, cuts };
}
