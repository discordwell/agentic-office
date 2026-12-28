// A cell's <f> as FormulaInfo: plain, shared master and follower, legacy and dynamic array, and data table. A
// follower's formula is its master's translated to the follower's cell, as Excel reads a shared group; the file
// keeps only the master's text.
import type { CellAt, RangeAt, SheetKey } from "@agentic-office/types";
import {
  readTokens,
  relativeTokens,
  shownFormula,
  tokenizeFormula,
  translateTokens,
  UNPARSED,
  type SheetNames,
  type Tokens,
} from "../formula/index.ts";
import type { FormulaInfo, FormulaStorage } from "./model.ts";
import { areaOf, cellOf, onSheet } from "./ranges.ts";

/** An <f> element as read. */
export interface RawFormula {
  readonly t: string;
  readonly ref: string | undefined;
  readonly si: number | null;
  readonly text: string;
  readonly r1: string | undefined;
  readonly r2: string | undefined;
  readonly dt2D: boolean;
  readonly dtr: boolean;
}
/** A shared group's master: where it is, its tokens and its ref. */
export interface Master {
  readonly at: CellAt;
  readonly tokens: Tokens | null;
  readonly ref: RangeAt;
}

function info(
  storage: FormulaStorage,
  stored: string,
  at: CellAt,
  names: SheetNames,
  extra: Pick<FormulaInfo, "shared" | "spill" | "dataTable">,
): FormulaInfo {
  const t = tokenizeFormula(stored);
  const reading = t.ok ? readTokens(t.tokens, names) : UNPARSED;
  return {
    storage,
    ...extra,
    stored,
    relative: t.ok ? relativeTokens(t.tokens, at) : `=${stored}`,
    refs: reading.refs,
    functions: reading.functions,
    volatile: reading.volatile,
    parsed: reading.parsed && stored !== "",
  };
}

const NONE = { shared: null, spill: null, dataTable: null } as const;

function rangeAt(sheet: SheetKey, ref: string | undefined, at: CellAt): RangeAt {
  const a = areaOf(ref);
  return a === null
    ? { sheet, top: at.row, left: at.col, bottom: at.row, right: at.col }
    : onSheet(sheet, a);
}

/** The cells an array's or a data table's formula is of; null for a table whose inputs do not read. */
export function refOf(f: RawFormula, at: CellAt): RangeAt | null {
  return f.t === "dataTable" ? (dataTable(f, at).dataTable?.ref ?? null) : rangeAt(at.sheet, f.ref, at);
}

export function masterOf(f: RawFormula, at: CellAt): Master {
  const t = tokenizeFormula(f.text);
  return { at, tokens: t.ok ? t.tokens : null, ref: rangeAt(at.sheet, f.ref, at) };
}

/** {=TABLE(row input, column input)}: what Excel shows for a data table's cells, whose file text is empty. */
function tableText(f: RawFormula): string {
  const r1 = f.r1 ?? "";
  if (f.dt2D) return `=TABLE(${r1},${f.r2 ?? ""})`;
  return f.dtr ? `=TABLE(${r1},)` : `=TABLE(,${r1})`;
}

function dataTable(f: RawFormula, at: CellAt): FormulaInfo {
  const r1 = cellOf(f.r1?.replaceAll("$", ""));
  const r2 = f.r2 === undefined ? null : cellOf(f.r2.replaceAll("$", ""));
  const text = tableText(f);
  const ok = r1 !== null && (f.r2 === undefined || r2 !== null);
  return {
    storage: "data_table",
    shared: null,
    spill: null,
    dataTable: ok
      ? {
          ref: rangeAt(at.sheet, f.ref, at),
          r1: { sheet: at.sheet, ...r1 },
          r2: r2 === null ? null : { sheet: at.sheet, ...r2 },
        }
      : null,
    stored: "",
    relative: text,
    refs: [],
    functions: ["TABLE"],
    volatile: "none",
    parsed: ok,
  };
}

/** The formula of a cell, with the shared masters of its sheet read so far. */
export function formulaOf(
  f: RawFormula,
  at: CellAt,
  names: SheetNames,
  masters: ReadonlyMap<number, Master>,
  dynamic: boolean,
): FormulaInfo {
  if (f.t === "dataTable") return dataTable(f, at);
  if (f.t === "array") {
    const spill = rangeAt(at.sheet, f.ref, at);
    return info(dynamic ? "dynamic_array" : "array", f.text, at, names, { ...NONE, spill });
  }
  if (f.t !== "shared" || f.si === null) return info("plain", f.text, at, names, NONE);
  const master = masters.get(f.si);
  if (f.text !== "" || master === undefined) {
    const ref = master?.ref ?? rangeAt(at.sheet, f.ref, at);
    const storage = f.text !== "" ? "shared_master" : "shared_follower";
    return info(storage, f.text, at, names, { ...NONE, shared: { si: f.si, ref } });
  }
  const stored = master.tokens === null ? "" : translateTokens(master.tokens, master.at, at).text;
  return info("shared_follower", stored, at, names, {
    ...NONE,
    shared: { si: f.si, ref: master.ref },
  });
}

/** What a person sees in the formula bar: "=D5-C5", with no _xlfn. prefix. */
export function shownOf(f: RawFormula, info: FormulaInfo): string {
  return info.storage === "data_table" ? tableText(f) : `=${shownFormula(info.stored)}`;
}
