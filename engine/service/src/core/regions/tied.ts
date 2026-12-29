// What says that columns are of the same rows though an empty column stands between them: somebody's filter or rule over
// all of them, a name or a pivot table's source that takes them together, a chart that draws the ones by the others, and a
// formula that looks a row up in the ones and answers from the others. With one of them moved alone, each says another thing.
import { parseA1, MAX_ROWS, type Area, type SheetKey } from "@agentic-office/types";
import { callsOf, functionName, tokenizeFormula, type FormulaRef } from "../formula/index.ts";
import { eachPart, once, type CellModel, type CellRows, type SheetModel, type WorkbookModel } from "../sml/index.ts";

/** Areas that something takes row by row. */
type Tie = readonly Area[];

/** Functions that take several columns row by row. */
const BY_ROW = new Set(["VLOOKUP", "LOOKUP", "XLOOKUP", "INDEX", "SUMIF", "SUMIFS", "COUNTIFS", "AVERAGEIF", "AVERAGEIFS", "MAXIFS", "MINIFS", "SUMPRODUCT", "FILTER", "SORT", "SORTBY", "DSUM", "DCOUNT", "DCOUNTA", "DAVERAGE", "DGET", "DMAX", "DMIN"]);
const isByRow = (functions: readonly string[]): boolean => functions.some((f) => BY_ROW.has(f));

/** The formulas that call one of them, one of each form. */
const callers = (s: SheetModel): readonly CellModel[] =>
  eachPart(s.cells, "taking rows", [], (p: CellRows): readonly CellModel[] =>
    p.forms === undefined || p.cell === undefined
      ? p.rowNumbers().flatMap((r) => p.row(r).filter((c) => isByRow(c.formula?.functions ?? [])))
      : [...p.forms].flatMap(([form, [first]]) => (isByRow(form.functions) && first !== undefined ? (p.cell?.(first) ?? []) : [])),
  ).flat();

const areaOf = (ref: FormulaRef): Area | null =>
  ref.kind === "range" ? ref.range : ref.kind === "whole_cols" ? { top: 1, bottom: MAX_ROWS, left: ref.first, right: ref.last } : null;

/** By sheet, the ranges on the same rows that one such call of a formula reads, with what it calls in its turn. */
function readTogether(c: CellModel): [SheetKey, Tie][] {
  const read = tokenizeFormula(c.formula?.stored ?? "");
  if (!read.ok) return [];
  const { tokens } = read;
  const spanOf = (k: number): readonly [number, number] => { const t = tokens.list[k]; return [t?.start ?? 0, t?.end ?? 0]; };
  const calls = callsOf(tokens.list)
    .filter((x) => BY_ROW.has(functionName(tokens.text.slice(...spanOf(x.func)))))
    .map((x) => [spanOf(x.open)[0], spanOf(x.close)[1]] as const);
  return calls
    .filter(([start, end]) => !calls.some(([a, z]) => a < start && end < z))
    .flatMap(([start, end]) => {
      const together = (c.formula?.refs ?? []).flatMap((ref) => {
        const area = ref.span[0] > start && ref.span[1] < end && "sheet" in ref ? areaOf(ref) : null;
        return area === null || !("sheet" in ref) ? [] : [{ sheet: ref.sheet ?? c.at.sheet, area }];
      });
      return [...Map.groupBy(together, ({ sheet, area }) => `${sheet} ${area.top}:${area.bottom}`).values()].map((of): [SheetKey, Tie] => [of[0]?.sheet ?? c.at.sheet, of.map((x) => x.area)]);
    });
}

/** The row of a list in a rule's formula, by a column that stays: $D2. */
const OWN_ROW = /\$[A-Z]{1,3}[1-9]/u;

/** All that ties columns of a sheet. */
export const tiesOn = (s: SheetModel, model: WorkbookModel): readonly Tie[] => once(s, "ties", [model], () => tiesIn(s, model));

/** The same in words, for whoever keeps something that hangs on them: other sheets, names and charts tie a sheet's columns too. */
export const tiesSaid = (s: SheetModel, model: WorkbookModel): string => once(s, "ties said", [model], () => JSON.stringify(tiesOn(s, model)));

function tiesIn(s: SheetModel, model: WorkbookModel): Tie[] {
  const read = once(model, "columns read together", [], () => Map.groupBy(model.sheets.flatMap(callers).flatMap(readTogether), ([sheet]) => sheet));
  const drawn = (ref: string | null): Area[] => {
    const p = ref === null ? null : parseA1(ref);
    return p?.ok === true && p.sheet === s.name ? [p.range] : [];
  };
  return [
    ...(s.autoFilter === null ? [] : [[s.autoFilter]]),
    ...s.conditional.filter((c) => c.rules.some((r) => r.formulas.some((f) => OWN_ROW.test(f)))).flatMap((c) => c.at.map((a) => [a])),
    ...model.names.filter((n) => n.builtin === null).flatMap((n) => n.refs.flatMap((ref) => { const area = "sheet" in ref && ref.sheet === s.key ? areaOf(ref) : null; return area === null ? [] : [[area]]; })),
    ...model.kept.filter((k) => k.kind === "pivot_cache").flatMap((k) => k.reads.flatMap((a) => (a.sheet === s.key ? [[a.range]] : []))),
    ...model.sheets.flatMap((x) => x.charts).flatMap((c) => c.series.map((x) => [...drawn(x.categories), ...drawn(x.values)])),
    ...(read.get(s.key) ?? []).map(([, tie]) => tie),
  ];
}
