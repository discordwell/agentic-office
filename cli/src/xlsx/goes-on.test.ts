// A save that outlasts its call goes on in a process of its own: the next call on the workbook waits for it, gives its receipt once, and then does its own work.
import { appendFileSync, readdirSync, readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, test } from "vitest";
import { modelOf } from "@agentic-office/service/folder/xlsx";
import { made, rows } from "../../../calls/src/testing/sheets.ts";
import { ENDS_S, runningServer, shell, stopServers } from "../testing/book-save.ts";
import { SAVE_MS } from "../testing/command.ts";
import { removeCopies, written } from "../testing/files.ts";

const WENT_ON = "The save that went on after its call ended:";
afterEach(() => {
  stopServers();
  removeCopies();
});

test("a save left going is waited for by the next, which gives its receipt once, and a line typed after it is saved on top of it", { timeout: SAVE_MS * 4 }, async () => {
  const env = { PATH: "", AO_LIMIT_S: ENDS_S }, LAST = 3001;
  const path = written("Strata.xlsx", made({ Cores: [["Code", "Depth", "Weight"], ...rows(2, LAST, (r) => [`R${r}`, r % 50, r * 1.5])] }));
  const held = (row: number, col: number): string | undefined => {
    const m = modelOf(new Uint8Array(readFileSync(path)));
    return typeof m === "string" ? m : m.model.sheets[0]?.cells.get(row, col)?.input.kind;
  };
  await shell(["open", path], env);
  const type = (...lines: string[]): void => appendFileSync(join(`${path}.ao`, "sheets/Cores.md"), `${lines.join("\n")}\n`);
  type("D1: Middle", `D2:D${LAST}: =AVERAGEIFS(C$2:C$${LAST},B$2:B$${LAST},"<="&B2)`);
  const left = await (await runningServer({ ...env, AO_LIMIT_S: "1" })).call("save", { path });
  expect(left).toMatch(/^Still saving: .* goes on in process \d+;/u);
  const next = await shell(["save", path], env);
  expect([next.exit, next.text.split(WENT_ON).length, held(LAST, 4)]).toEqual([0, 2, "formula"]);
  type("F2: sifted");
  const own = await shell(["save", path], env);
  expect([own.exit, own.text.includes(WENT_ON), held(2, 6), held(LAST, 4)]).toEqual([0, false, "text", "formula"]);
  expect(readdirSync(dirname(path)).filter((name) => name.startsWith("."))).toEqual([]);
});
