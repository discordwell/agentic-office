// How the read view names a stamp, a line of text a page prints as a pagination artifact, which has no block and no
// anchor: a header or footer is running only where another page prints one at its place whose words differ at most in
// their numbers; one on a single page is a header, a footer or a stamp by where it sits. Read through the PDF session
// that pdf_read answers from, on a file whose stamps ao printed.
import { afterEach, expect, it } from "vitest";
import { pathsOf, readHost } from "@agentic-office/host/state";
import { runAo } from "./cli.ts";
import { openPdfTurn } from "./pdf/engine.ts";
import { aoPorts } from "./ports.ts";
import { removeCopies, written } from "./testing/files.ts";
import { addLines, pages } from "./testing/stamp-pages.ts";

afterEach(removeCopies);

const body = (k: number): string => `BT /F1 11 Tf 72 700 Td (Tollmere ledger, page ${k}.) Tj ET`;

/** Page n of the file as the read view prints it, through the folder's PDF session. */
async function read(file: string, n: number): Promise<string[]> {
  const p = pathsOf(file);
  const host = readHost(p);
  if (host === null) throw new Error("the file is not open");
  const ports = aoPorts({ PATH: "" });
  const t = openPdfTurn(p, host, ports);
  try {
    const out = await t.s.read({ pages: String(n) }, t.call(), t.render);
    if ("outcome" in out) throw new Error(JSON.stringify(out.reason));
    return out.text.split("\n");
  } finally {
    await t.close();
    await ports.close();
  }
}

it("calls a header or footer running only where other pages print it, the same but for its number", async () => {
  const file = written("Tollmere.pdf", pages([body(1), body(2), body(3)]));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  addLines(file, [
    "stamp on pages 1-3, bottom right: Tollmere 7",
    "stamp on pages 1-3, bottom left, numbered: TL-0001",
    "stamp on page 2, top right: Received 3 March",
  ]);
  expect((await runAo(["save", file], {})).exit).toBe(0);
  const stamps = (await read(file, 2))
    .filter((l) => / · (?:top|bottom) /u.test(l) && !/\{[a-z0-9]+\}/u.test(l))
    .map((l) => l.trim())
    .sort();
  expect(stamps).toEqual([
    "header · top right · Received 3 March",
    "running footer · bottom left · TL-0002",
    "running footer · bottom right · Tollmere 7",
  ]);
});
