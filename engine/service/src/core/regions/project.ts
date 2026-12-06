// sheet.read's projection: the map of every sheet, or one sheet's rows, as a value the arm renders. Each window is
// sized so the arm's text fits the budget and holds at most 2,000 cells: the builder renders the value to measure
// it, so the arm's own rows decide (about 170 rows of X-A fit in 16,000 characters, about 45 of X-B). The map shows
// each sheet's first rows, as many as fit, up to a read's window.
import type {
  PersonChangeNote,
  SheetFooter,
  SheetProjection,
  SheetReadInput,
  SheetRefusal,
  SheetViewSwitches,
  WorkbookHeader,
} from "@agentic-office/contracts";
import { renderSheetProjection } from "@agentic-office/contracts/sheet-view";
import { MAX_ROWS, parseA1, type DraftRev, type FileId } from "@agentic-office/types";
import type { SheetModel, WorkbookModel } from "../sml/model.ts";
import { workbookHeader } from "./header.ts";
import { sheetView, WINDOW_ROWS, type Built, type ViewPlan } from "./views.ts";
import { CELL_CAP, type Cols } from "./window.ts";

export interface ReadContext {
  readonly doc: string;
  readonly file: FileId;
  readonly draft: DraftRev;
  /** What the trust map says at open; `untrusted` names cells as "Lines!D5". */
  readonly engine: WorkbookHeader["engine"];
  readonly changedSinceBase: readonly PersonChangeNote[];
  readonly arm: SheetViewSwitches;
  readonly budgetChars: number;
  /** The surface's call renderer, as the renderers take it. */
  readonly render: Parameters<typeof renderSheetProjection>[3];
}
export type ReadRefusal = Extract<SheetRefusal, { code: "sheet_not_found" | "address_malformed" }>;
export type ReadResult =
  | { readonly ok: true; readonly projection: SheetProjection; readonly text: string }
  | { readonly ok: false; readonly refusal: ReadRefusal };

function untrustedOn(ctx: ReadContext, sheet: SheetModel): Set<string> {
  const prefix = `${sheet.name}!`;
  return new Set(
    ctx.engine.untrusted.filter((u) => u.startsWith(prefix)).map((u) => u.slice(prefix.length)),
  );
}

function assemble(
  model: WorkbookModel,
  ctx: ReadContext,
  built: readonly Built[],
): SheetProjection {
  const header = workbookHeader(
    model,
    ctx,
    built.map((b) => b.view),
  );
  const order = [
    ...built.filter((b) => b.footer.complete),
    ...built.filter((b) => !b.footer.complete),
  ];
  const footer: SheetFooter = {
    sheets: order.map((b) => b.footer),
    next: order.find((b) => b.next !== null)?.next ?? null,
  };
  return { header, sheets: built.map((b) => b.view), footer };
}

function fits(
  model: WorkbookModel,
  ctx: ReadContext,
  built: readonly Built[],
): { ok: boolean; projection: SheetProjection; text: string } {
  const projection = assemble(model, ctx, built);
  const text = renderSheetProjection(projection, ctx.arm, Number.MAX_SAFE_INTEGER, ctx.render);
  const cells = built.reduce((n, b) => n + (ctx.arm.view === "x_a" ? b.cells.xa : b.cells.xb), 0);
  return { ok: text.length <= ctx.budgetChars && cells <= CELL_CAP, projection, text };
}

function buildAll(
  model: WorkbookModel,
  ctx: ReadContext,
  sheets: readonly SheetModel[],
  plan: (s: SheetModel) => ViewPlan,
): Built[] {
  return sheets.map((sheet) =>
    sheetView({ model, sheet, untrusted: untrustedOn(ctx, sheet) }, plan(sheet)),
  );
}

const result = (f: ReturnType<typeof fits>, ctx: ReadContext): ReadResult => ({
  ok: true,
  projection: f.projection,
  // A value that fits nothing is cut by the renderer, which says so in its END line.
  text: f.ok ? f.text : renderSheetProjection(f.projection, ctx.arm, ctx.budgetChars, ctx.render),
});

/** The largest n in 0..most for which ok(n), given ok(0); with the fit it found. */
function largest(
  most: number,
  at: (n: number) => ReturnType<typeof fits>,
): ReturnType<typeof fits> {
  let lo = 0;
  let hi = most;
  let best = at(0);
  while (lo < hi) {
    const mid = Math.ceil((lo + hi) / 2);
    const f = at(mid);
    if (f.ok) {
      lo = mid;
      best = f;
    } else hi = mid - 1;
  }
  return best;
}

// The map: every sheet with its first rows, fewer when the budget needs; then, for a workbook of many sheets, the
// first sheets with a row each and every later one by its line alone, each named in the END line's next call.
function readMap(model: WorkbookModel, ctx: ReadContext): ReadResult {
  const span = { start: 1, end: MAX_ROWS, first: true };
  const rows = (take: number): ReturnType<typeof fits> =>
    fits(
      model,
      ctx,
      buildAll(model, ctx, model.sheets, () => ({ ...span, take })),
    );
  const last = rows(1);
  if (last.ok) return result(largest(WINDOW_ROWS, rows), ctx);
  const index = new Map(model.sheets.map((s, k) => [s, k] as const));
  const at = (k: number): ReturnType<typeof fits> =>
    fits(
      model,
      ctx,
      buildAll(model, ctx, model.sheets, (s) => ({
        ...span,
        take: 1,
        bare: (index.get(s) ?? 0) >= k,
      })),
    );
  const best = largest(model.sheets.length, at);
  return result(best.ok ? best : last, ctx);
}

/** One sheet's rows: the most rows up to the asked count that fit the budget and the cell cap. */
function readSheet(
  model: WorkbookModel,
  ctx: ReadContext,
  sheet: SheetModel,
  span: Span,
): ReadResult {
  const build = (take: number): Built[] => buildAll(model, ctx, [sheet], () => ({ ...span, take }));
  const asked = span.asked ?? WINDOW_ROWS;
  const most = Math.min(asked, build(0)[0]?.rows ?? 0);
  return result(
    largest(most, (n) => fits(model, ctx, build(n))),
    ctx,
  );
}

interface Span {
  readonly start: number;
  readonly end: number;
  readonly first: boolean;
  /** The rows asked for, or null for a read that names none. */
  readonly asked: number | null;
  readonly cols?: Cols;
}

/** "140-199" or "140": the rows a read asks for. */
function rowsOf(text: string): { start: number; end: number } | null {
  const m = /^\s*(\d{1,7})\s*(?:[-:]\s*(\d{1,7}))?\s*$/u.exec(text);
  if (m === null) return null;
  const a = Number(m[1]);
  const b = m[2] === undefined ? a : Number(m[2]);
  return a < 1 || b > MAX_ROWS ? null : { start: Math.min(a, b), end: Math.max(a, b) };
}

/** Spans in column order, overlapping or touching ones joined. */
function joined(spans: readonly { left: number; right: number }[]): Cols {
  const out: { left: number; right: number }[] = [];
  for (const s of [...spans].sort((a, b) => a.left - b.left)) {
    const last = out.at(-1);
    if (last !== undefined && s.left <= last.right + 1) last.right = Math.max(last.right, s.right);
    else out.push({ ...s });
  }
  return out;
}

/** "B:D", "B", or several of them joined by commas, "A:G,S": the columns a read asks for. */
function colsOf(text: string): Cols | null {
  const spans: { left: number; right: number }[] = [];
  for (const part of text.split(",")) {
    const one = /^\s*([A-Za-z]{1,3})\s*$/u.exec(part);
    const a1 = parseA1(one === null ? part : `${one[1]}:${one[1]}`);
    if (!a1.ok || a1.whole !== "cols") return null;
    spans.push({ left: a1.range.left, right: a1.range.right });
  }
  return joined(spans);
}

/** "A20:G53", or several areas joined by commas, "A1:B9,F1:F9": the rows they span and the columns they cover. */
function cellsOf(text: string): { start: number; end: number; cols: Cols } | ReadRefusal {
  const areas = text.split(",").map((part) => parseA1(part));
  const bad = areas.find((a) => !a.ok);
  if (bad !== undefined && !bad.ok) return malformed(text, bad.didYouMean);
  const ranges = areas.flatMap((a) => (a.ok ? [a.range] : []));
  return {
    start: Math.min(...ranges.map((r) => r.top)),
    end: Math.max(...ranges.map((r) => r.bottom)),
    cols: joined(ranges.map((r) => ({ left: r.left, right: r.right }))),
  };
}

const malformed = (given: string, didYouMean: string | null = null): ReadRefusal => ({
  code: "address_malformed",
  given,
  why: "syntax",
  didYouMean,
});

function spanOf(input: SheetReadInput): Span | ReadRefusal {
  const cols = input.cols === undefined ? undefined : colsOf(input.cols);
  if (cols === null) return malformed(input.cols ?? "");
  const withCols = <T extends object>(s: T): T => (cols === undefined ? s : { ...s, cols });
  if (input.rows === undefined && input.cells === undefined)
    return withCols({ start: 1, end: MAX_ROWS, first: true, asked: null });
  const rows = input.rows === undefined ? null : rowsOf(input.rows);
  if (rows !== null)
    return withCols({ ...rows, first: rows.start === 1, asked: rows.end - rows.start + 1 });
  if (input.cells === undefined) return malformed(input.rows ?? "");
  const c = cellsOf(input.cells);
  if ("code" in c) return c;
  return { ...c, first: c.start === 1, asked: c.end - c.start + 1 };
}

export function projectWorkbook(
  model: WorkbookModel,
  input: SheetReadInput,
  ctx: ReadContext,
): ReadResult {
  if (input.sheet === undefined) return readMap(model, ctx);
  const wanted = input.sheet.toLowerCase();
  const sheet = model.sheets.find((s) => s.name.toLowerCase() === wanted);
  if (sheet === undefined)
    return {
      ok: false,
      refusal: {
        code: "sheet_not_found",
        sheet: input.sheet,
        candidates: model.sheets.map((s) => s.name),
      },
    };
  const span = spanOf(input);
  if ("code" in span) return { ok: false, refusal: span };
  if (model.sheets.length === 1 && span.asked === null && span.cols === undefined)
    return readMap(model, ctx);
  return readSheet(model, ctx, sheet, span);
}
