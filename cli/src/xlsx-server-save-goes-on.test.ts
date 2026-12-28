// A workbook save over ao mcp that outlasts the call's limit goes on in a process of its own, as the command line's
// does: the call answers that it still saves and how to get its receipt, and the next save waits for it and gives
// the receipt with every line written. It never cuts lines with the advice that a save again writes them, which a
// save again of the same lines could not.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, expect, it } from "vitest";
import { aoServer, type AoServer } from "./mcp.ts";
import { bookFile } from "./testing/books.ts";
import { AO_COMMAND, SAVE_MS } from "./testing/command.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

const ROWS = 3000;
const LAST = ROWS + 1;
const RECEIPT = /^The save that went on after its call ended:\nSaved Strata\.xlsx: \d+ changes written\. Its pages are not drawn\.$/mu;
const servers: AoServer[] = [];
afterEach(async () => {
  for (const s of servers.splice(0)) await s.close();
  removeCopies();
});

/** A server as `ao mcp` runs, its saves in a process of their own, with no soffice and a limit of `seconds`. */
function server(seconds: number): AoServer {
  const s = aoServer({ PATH: "", AO_LIMIT_S: String(seconds) }, AO_COMMAND);
  servers.push(s);
  return s;
}

/** Sheet "Cores": a row of a code, a depth and a weight each. */
function cores(): XSheet {
  const s = new XSheet("Cores");
  s.line(1, 1, [{ v: "code" }, { v: "depth" }, { v: "weight" }]);
  for (let r = 2; r <= LAST; r++) s.line(r, 1, [{ v: `R${r}` }, { v: r % 50 }, { v: r * 1.5 }]);
  return s;
}

/** `lines` added at the end of a file of the folder, which they make where it is not there. */
function add(file: string, path: string, lines: readonly string[]): void {
  const at = join(`${file}.ao`, path);
  writeFileSync(at, `${existsSync(at) ? readFileSync(at, "utf8") : ""}${lines.join("\n")}\n`);
}

const mean = (band: string): string =>
  `=AVERAGEIFS(Cores!$C$2:$C$${LAST},Cores!$D$2:$D$${LAST},"${band}")`;

const call = async (s: AoServer, path: string): Promise<string> =>
  (await s.service.call("save", { path })).text;

/** The formula the saved file stores in a sheet's cell, or null. */
function stored(file: string, sheet: string, row: number, col: number): string | null {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets.find((x) => x.name === sheet);
  return s?.cells.get(row, col)?.formula?.stored ?? null;
}

it(
  "answers by the limit that the save goes on, and gives its receipt at the next save",
  async () => {
    const file = bookFile("Strata.xlsx", [cores()]);
    const quick = server(1);
    expect((await quick.service.call("open", { path: file })).isError).toBe(false);
    add(file, "book.md", ["Totals"]);
    add(file, "sheets/Cores.md", ["D1: middle", `D2:D${LAST}: =B2/2`]);
    add(file, "sheets/Totals.md", ["A1: weight by depth", "A2: shallow", `B2: ${mean("<10")}`]);
    add(file, "sheets/Totals.md", ["A3: deep", `B3: ${mean(">=10")}`]);
    const first = await call(quick, file);
    let next = await call(server(SAVE_MS / 2000), file);
    if (next.startsWith("Still saving")) next = await call(server(SAVE_MS / 2000), file);
    expect({
      first: /^Still saving: ao answers within 1 s, .* goes on in process \d+;/u.test(first),
      cut: /time ran out first|a save again writes it/u.test(first + next),
      receipt: RECEIPT.test(next),
      notWritten: next.includes("Not written"),
      middle: stored(file, "Cores", LAST, 4),
      deep: stored(file, "Totals", 3, 2)?.startsWith("AVERAGEIFS(") ?? false,
    }).toEqual({
      first: true,
      cut: false,
      receipt: true,
      notWritten: false,
      middle: `B${LAST}/2`,
      deep: true,
    });
  },
  SAVE_MS * 2,
);
