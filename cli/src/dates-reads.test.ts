// What the check of a save's dates costs: the other files of the session, each a whole file to unpack, are read only for
// a date that the saved file itself gives nowhere, so a save in a long session takes as long as one in a session of its own.
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import type * as Package from "../../engine/service/src/core/opc/package.ts";
import { runAo } from "./cli.ts";
import { unsourcedDates } from "./dates-said.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { para } from "./testing/paragraphs.ts";
import { wordFile } from "./testing/word.ts";

const files = { read: 0 };
vi.mock("../../engine/service/src/core/opc/package.ts", async (original) => {
  const real = await original<typeof Package>();
  return {
    ...real,
    openPackage: (...args: Parameters<typeof real.openPackage>) => {
      files.read++;
      return real.openPackage(...args);
    },
  };
});

let data = "";
beforeEach(() => {
  data = mkdtempSync(join(tmpdir(), "ao-dates-reads-"));
});
afterEach(() => {
  rmSync(data, { recursive: true, force: true });
  removeCopies();
});

const ao = (session: string, ...args: string[]): Promise<{ exit: number; text: string }> =>
  runAo(args, { PATH: "", CLAUDE_CODE_SESSION_ID: session, AO_DATA: data });

/** A logbook of the loom, open in the session. */
async function logbook(session: string): Promise<string> {
  const file = wordFile("Loom log.docx", [para("The loom was oiled on 4 May 2032."), para("The warp is dry.")].join(""));
  await ao(session, "open", file);
  return file;
}

/** The files a save of the logbook reads, with its words `to` for "The warp is dry.", and its receipt. */
async function saved(session: string, file: string, to: string): Promise<{ read: number; text: string }> {
  editBody(file, (ls) => ls.map((l) => l.replace(/The warp .*$/u, to)));
  files.read = 0;
  const { text } = await ao(session, "save", file);
  return { read: files.read, text };
}

/** Three closed files of the session: the days of three fairs. */
async function fairs(session: string): Promise<void> {
  for (const [k, day] of ["9 June 2031", "2 July 2031", "8 August 2031"].entries()) {
    const file = wordFile(`Fair ${k + 1}.docx`, para(`The fair is on ${day}.`));
    await ao(session, "open", file);
    await ao(session, "close", file);
  }
}

it.each([
  ["writes no date", "The warp is wet."],
  ["writes a date its own file gives", "The warp is wet since 4 May 2032."],
])("a save that %s reads no other file of the session", async (_, words) => {
  const alone = await saved("alone", await logbook("alone"), words);
  await fairs("long");
  const among = await saved("long", await logbook("long"), words);
  expect(among.text).toContain("Proven unchanged");
  expect(among.read).toBe(alone.read);
});

it("a save that writes a date no file gives reads the other files once in the session, and one again that changed", async () => {
  const words = "The warp is wet since 9 May 2031.";
  const alone = await logbook("alone");
  await saved("alone", alone, words);
  const again = "The warp is wet since 1 June 2031.";
  const second = await saved("alone", alone, again);
  await fairs("long");
  const file = await logbook("long");
  expect((await saved("long", file, words)).text).toContain('"9 May 2031"');
  const next = await saved("long", file, again);
  expect({ named: next.text.includes('"1 June 2031"'), read: next.read }).toEqual({ named: true, read: second.read });

  const market = wordFile("Market.docx", para("The market is on 9 June 2031."));
  await ao("long", "open", market);
  await ao("long", "close", market);
  expect((await saved("long", file, "The warp is wet since 5 April 2031.")).text).toContain('"5 April 2031"');
  await ao("long", "open", market);
  editBody(market, (ls) => ls.map((l) => l.replace("9 June 2031", "6 April 2031")));
  await ao("long", "save", market);
  await ao("long", "close", market);
  expect((await saved("long", file, "The warp is wet since 6 April 2031.")).text).not.toContain('"6 April 2031"');
});

it.each([
  ["none for words that give no date", "Warp 12, weft 30", 0, []],
  ["all of them for a date", "Oiled on 9 May 2031", 2, ["9 May 2031"]],
])("the texts a file held before a save are read, %s", (_, words, read, named) => {
  let count = 0;
  const texts = {
    *[Symbol.iterator](): Generator<string> {
      for (const t of ["Loom", "Oiled on 4 May 2032"]) {
        count++;
        yield t;
      }
    },
  };
  const found = unsourcedDates([{ at: "Loom!B2", text: words }], texts);
  expect({ read: count, named: found.map((f) => f.text) }).toEqual({ read, named });
});
