// core/calc's test workbooks and a Calculator that answers what the test scripts, so these tests hold core/calc's
// rules given an answer and not the engine's own behaviour.
import type {
  CalcOutcome,
  CalcPackage,
  Calculator,
  EngineValue,
  OpenDocument,
} from "@agentic-office/contracts";
import { strFromU8, unzipSync } from "fflate";
import { readWorkbook } from "../../sml/index.ts";
import type { WorkbookModel } from "../../sml/index.ts";
import { openBook, row, sheetData, type BookSpec } from "../../sml/fixtures/book.fixture.ts";

export { row, sheetData };

export interface Book {
  readonly doc: OpenDocument;
  readonly model: WorkbookModel;
}

export function book(spec: BookSpec): Book {
  const doc = openBook(spec);
  const r = readWorkbook(doc);
  if (!r.ok) throw new Error(`${r.refusal.reason}: ${r.refusal.detail}`);
  return { doc, model: r.model };
}

/** One sheet "S" of the given rows. */
export function sheet(rows: readonly string[], extra: Omit<BookSpec, "sheets"> = {}): Book {
  return book({ sheets: [{ name: "S", body: sheetData(...rows) }], ...extra });
}

export const num = (n: number): EngineValue => ({ kind: "number", n });
export const text = (s: string): EngineValue => ({ kind: "text", s });

/** A Calculator that gives these values, keyed "1!A1", whatever package it is handed; it keeps the last package. */
export function scripted(
  values: Readonly<Record<string, EngineValue>>,
  extra: {
    readonly unsupported?: Readonly<Record<string, string>>;
    readonly circular?: readonly string[];
  } = {},
): Calculator & { last: CalcPackage | null } {
  const c = {
    engine: { name: "scripted", version: "1" },
    last: null as CalcPackage | null,
    evaluate(pkg: CalcPackage): Promise<CalcOutcome> {
      c.last = pkg;
      return Promise.resolve({
        ok: true,
        ms: 1,
        values: new Map(Object.entries(values)),
        unsupported: new Map(Object.entries(extra.unsupported ?? {})),
        circular: [...(extra.circular ?? [])],
      });
    },
  };
  return c;
}

export function failing(why: "deadline" | "load_failed" | "engine_fault"): Calculator {
  return {
    engine: { name: "failing", version: "1" },
    evaluate: () => Promise.resolve({ ok: false, why, detail: why, ms: 3_000 }),
  };
}

/** A part of a calculation package, as text. */
export function partOf(pkg: CalcPackage, name: string): string {
  const bytes = unzipSync(pkg.bytes)[name];
  return bytes === undefined ? "" : strFromU8(bytes);
}
