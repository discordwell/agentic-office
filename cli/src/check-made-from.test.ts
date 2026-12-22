// ao check on a document that a request's work made from others of the folder, with no command naming them: it is held
// against the one it was made from.
import { spawnSync } from "node:child_process";
import { copyFileSync, mkdirSync, mkdtempSync, realpathSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

let root = "";
const envOf = (): NodeJS.ProcessEnv => ({ PATH: "", HOME: join(root, "home"), TMPDIR: join(root, "t"), AO_DATA: join(root, "data"), CLAUDE_CODE_SESSION_ID: "orchard" });
const at = (name: string): string => join(root, "work", name);
/** A request comes, and the documents that stand in the folder are copied. */
const request = (): void => {
  const input = JSON.stringify({ session_id: "orchard", cwd: join(root, "work"), hook_event_name: "UserPromptSubmit", prompt: "Join them." });
  spawnSync("sh", [join(import.meta.dirname, "../../plugin-check/hooks/start.sh")], { input, env: { ...envOf(), PATH: process.env["PATH"] ?? "" }, cwd: join(root, "work") });
};
const checked = async (name: string): Promise<string[]> => (await runAo(["check", at(name)], envOf())).text.split("\n");

beforeEach(() => {
  root = realpathSync(mkdtempSync(join(tmpdir(), "ao-made-from-")));
  for (const d of ["home", "t", "work"]) mkdirSync(join(root, d));
});
afterEach(() => {
  rmSync(root, { recursive: true, force: true });
  removeCopies();
});

it("holds a new workbook and a new deck against the one each was made from", async () => {
  const plots = (last: string): XSheet => {
    const s = new XSheet("Plots");
    ["Mill", "Porch", "Ditch", "Bridge", "Quay", last].forEach((plot, i) => s.line(i + 1, 1, [{ v: plot }, { v: 90 + 7 * i }]));
    return s;
  };
  const deck = (title: string, ...notes: string[]): Uint8Array =>
    smallDeck("Plots", [{ layout: "Title Only", ...(notes.length === 0 ? {} : { notes }), pieces: [titleOf(title), boxOf("Rules", 2, "The gate is locked at dusk, and the key hangs in the porch of the mill.")] }]);
  copyFileSync(bookFile("Plots.xlsx", [plots("Slip")]), at("Plots.xlsx"));
  writeFileSync(at("Plots.pptx"), deck("Plots to let", "Say who holds the key."));
  request();
  copyFileSync(bookFile("Plots.xlsx", [plots("Weir")]), at("Plots for June.xlsx"));
  writeFileSync(at("Plots for June.pptx"), deck("Plots to let in June"));
  expect(await checked("Plots for June.xlsx")).toEqual(["Plots for June.xlsx against Plots.xlsx: nothing to mend found."]);
  expect((await checked("Plots for June.pptx")).slice(0, 2)).toEqual(["Plots for June.pptx against Plots.pptx, the worst first:", expect.stringContaining('the speaker notes "Say who holds the key." are gone')]);
});
