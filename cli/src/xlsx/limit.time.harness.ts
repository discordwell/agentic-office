// A save holds the call's limit where the formulas take the engine longer: it writes the file and names the cells it did not work out. The yardstick is this machine at this moment, by the
// time it takes to open a quarter of the book, and a late save is tried again, as a machine may get slower meanwhile and a fault is late each time.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, test } from "vitest";
import { unvalued } from "@agentic-office/service/ao/xlsx";
import { modelOf } from "@agentic-office/service/folder/xlsx";
import { made, rows } from "../../../calls/src/testing/sheets.ts";
import { runAo } from "../cli.ts";
import { removeCopies, written } from "../testing/files.ts";

afterEach(removeCopies);
const ROWS = 20_000, LIMIT_S = 30;
/** What a quiet machine takes at most to open a quarter of the book: LIMIT_S is made for it. */
const OPEN_MS = 750;

/** Each of `count` rows counts its key over all of them, so the engine compares rows times rows. */
const counts = (count: number): string =>
  written("Counts.xlsx", made({ Data: [["Key", "Amount", "Count", "Double"], ...rows(2, count + 1, (r) => [`K${r % 97}`, r - 1, { f: `COUNTIF($A$2:$A$${count + 1},A${r})`, v: 1 }, { f: `B${r}*2`, v: (r - 1) * 2 }])] }));

async function slower(): Promise<number> {
  const file = counts(ROWS / 4), started = performance.now();
  await runAo(["open", file], { PATH: "" });
  return Math.max(1, (performance.now() - started) / OPEN_MS);
}

test("a save whose formulas outlast the limit answers within it, the file written and the cells not worked out named", { timeout: 1_200_000 }, async () => {
  await slower();
  for (let tries = 3; ; tries--) {
    const limit = Math.ceil(LIMIT_S * (await slower())), file = counts(ROWS);
    await runAo(["open", file], { PATH: "" });
    const data = join(`${file}.ao`, "sheets/Data.md");
    writeFileSync(data, readFileSync(data, "utf8").replace(/^2 \| K2 \| 1 \| /mu, "2 | K1 | 5 | "));
    const started = performance.now(), said = await runAo(["save", file], { PATH: "", AO_LIMIT_S: String(limit) });
    const late = performance.now() - started > limit * 1100;
    if (late && tries > 1) continue;
    const m = modelOf(new Uint8Array(readFileSync(file)));
    if (typeof m === "string") throw new Error(m);
    const none = unvalued(m.model).count;
    expect([late, m.model.sheets[0]?.cells.get(2, 2)?.cached, none > 0, /(\d+) formula cells? holds? no stored value/u.exec(said.text)?.[1]]).toEqual([false, { kind: "number", n: 5 }, true, String(none)]);
    return;
  }
});
