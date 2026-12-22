// A deck that leaves its table lines' width and its chart title's weight unsaid, drawn by the real soffice (SOFFICE or
// the one on the PATH): the page is drawn stroke for stroke as that of the deck that says both.
import { dirname, join } from "node:path";
import { afterEach, beforeAll, expect, it } from "vitest";
import { sofficeOf } from "@agentic-office/host/soffice";
import { runAo } from "./cli.ts";
import { besides, removeFolders } from "./testing/page-files.ts";
import { sheetsOf } from "./testing/pdf-sheets.ts";
import { ruledDeck } from "./testing/ruled-deck.ts";

let env: NodeJS.ProcessEnv = {};
beforeAll(() => {
  const real = sofficeOf(process.env);
  if (real === null) throw new Error("the harness needs LibreOffice: set SOFFICE to its soffice");
  env = { PATH: process.env["PATH"] ?? "", SOFFICE: real };
});
afterEach(removeFolders);

async function drawn(deck: Uint8Array): Promise<string[]> {
  const path = besides({ "raku.pptx": deck })["raku.pptx"] ?? "";
  const pdf = join(dirname(path), "raku.pdf");
  expect((await runAo(["new", pdf, "--from", path], env)).exit).toBe(0);
  return (await sheetsOf(pdf)).map((s) => s.ops);
}

it("draws a table's lines and a chart's title as the deck that states their width and weight has them", async () => {
  const said = await drawn(ruledDeck({ width: 9525, weight: false }));
  expect(said.map((ops) => ops.length > 0)).toEqual([true]);
  expect(await drawn(ruledDeck({ width: null, weight: null }))).toEqual(said);
  expect(await drawn(ruledDeck({ width: 9525, weight: null, fromCell: true }))).toEqual(said);
  expect(await drawn(ruledDeck({ width: 9525, weight: true }))).not.toEqual(said);
}, 240_000);
