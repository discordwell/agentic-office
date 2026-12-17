// A workbook save holds the call's limit on a busy machine: it writes the file first and names the cells it did not
// work out (the usage text's promise). The book is 20,000 rows whose counts take the engine minutes; its keys are
// texts with digits, which no formula converts. Run beside a load: the limit is no excuse for one.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import type { CalcOutcome, Calculator, EngineValue } from "@agentic-office/contracts";
import { evaluateBook, keyOf } from "@agentic-office/service/core/calc";
import { unvalued } from "@agentic-office/service/ao/xlsx";
import { runAo } from "./cli.ts";
import { bookFile, slowBook } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "./xlsx/layout.ts";

const ROWS = 20_000;
const LIMIT_S = 30;
/** The answer is composed past the limit in well under this. */
const SLACK_MS = 3_000;
const WAIT_MS = 1_200_000;

const modelIn = (file: string): NonNullable<Exclude<ReturnType<typeof modelOf>, string>> => {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return m;
};

describe("a save of a workbook whose formulas take the engine longer than the limit", () => {
  it(
    "writes the file and names the cells not worked out, within the limit",
    async () => {
      const file = bookFile("Slow.xlsx", [slowBook(ROWS)]);
      await runAo(["open", file], { PATH: "" });
      const data = join(`${file}.ao`, "sheets/Data.md");
      writeFileSync(
        data,
        readFileSync(data, "utf8").replace(/^2 \| K0 \| 1 \| /mu, "2 | K0 | 5 | "),
      );
      const started = performance.now();
      const saved = await runAo(["save", file], { PATH: "", AO_LIMIT_S: String(LIMIT_S) });
      const ms = performance.now() - started;
      const m = modelIn(file);
      const none = unvalued(m.model).count;
      const said = /(\d+) formula cells? holds? no stored value/u.exec(saved.text)?.[1];
      removeCopies();
      expect({
        inTime: ms <= LIMIT_S * 1000 + SLACK_MS,
        written: m.model.sheets[0]?.cells.get(2, 2)?.cached,
        named: none > 0 && said === String(none),
      }).toEqual({ inTime: true, written: { kind: "number", n: 5 }, named: true });
    },
    WAIT_MS,
  );

  it(
    "reads its texts within the evaluation's deadline, and not at all where no formula converts one",
    async () => {
      const m = modelIn(bookFile("Slow.xlsx", [slowBook(ROWS)]));
      removeCopies();
      const values = new Map<string, EngineValue>();
      for (const s of m.model.sheets)
        for (const r of s.cells.rowNumbers())
          for (const c of s.cells.row(r))
            if (c.formula !== null && c.cached !== null) values.set(keyOf(c.at), c.cached);
      // The engine answers at once with every formula's value, so all the time is ao's own.
      const now: Calculator = {
        engine: { name: "answers at once", version: "1" },
        evaluate: (): Promise<CalcOutcome> =>
          Promise.resolve({ ok: true, ms: 0, values, unsupported: new Map(), circular: [] }),
      };
      const deadline = 1_000;
      const started = performance.now();
      const r = await evaluateBook(now, m.doc, m.model, deadline);
      const ms = performance.now() - started;
      expect({
        inTime: ms <= deadline + 1_000,
        values: r.outcome.ok ? r.outcome.values.size : 0,
      }).toEqual({ inTime: true, values: values.size });
    },
    WAIT_MS,
  );
});
