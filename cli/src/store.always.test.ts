// A file of the store that a host supplies, named beside the file a command is about and opened by no command yet, is
// brought from the store first, as ao open brings the file it opens.
import { existsSync, readFileSync, rmSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, beforeEach, expect, test } from "vitest";
import type { VersionId } from "@agentic-office/files";
import { diskHost, useHost } from "@agentic-office/host/host";
import { each } from "../../calls/src/testing/each.ts";
import { file, p } from "../../calls/src/testing/word-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { ao, folderText, LET, put } from "./testing/kinds.ts";

/** The store's files by the path of their working copy, and the paths the host has been told of. */
const held = new Map<string, Uint8Array>();
const told = new Set<string>();
beforeEach(() =>
  useHost({
    ...diskHost,
    ready: (paths) => Promise.resolve(paths.forEach((path) => told.add(path))),
    store: (path) => {
      const bytes = told.has(path) ? held.get(path) : undefined;
      return bytes === undefined ? null : { head: () => Promise.resolve({ version: "v1" as VersionId, bytes }), commit: () => Promise.resolve({ refused: "read only" }) };
    },
  }),
);
afterEach(() => {
  useHost(diskHost);
  held.clear();
  told.clear();
  removeCopies();
});

/** The file in the store alone, with no copy on disk. */
function inStore(path: string): string {
  held.set(path, new Uint8Array(readFileSync(path)));
  rmSync(path);
  return path;
}

type Row = readonly [what: string, name: string, flag: "--like" | "--from", make: () => string[]];
const ROWS: readonly Row[] = [
  ["a new deck looks like", "new.pptx", "--like", () => [put("a deck")]],
  ["a new Word file looks like", "new.docx", "--like", () => [put("a Word file")]],
  ["a Word file is made from", "new.docx", "--from", () => [put("a PDF")]],
  ["a new PDF takes a page of", "new.pdf", "--from", () => [put("a PDF")]],
  ["a list is made from", "new.csv", "--from", () => [put("a workbook")]],
  ["Word files joined into one are", "new.docx", "--from", () => [put("a Word file"), written("Rates.docx", file(p("The rates stand.")))]],
];

test("a file of the store that a new file looks like or is made from is found before any command opened it", () => each(ROWS, async (_, name, flag, make) => {
  const sources = make().map(inStore);
  const path = join(dirname(sources[0] ?? ""), name);
  expect(await ao("new", path, flag, ...sources)).toMatchObject({ exit: 0 });
  expect(existsSync(path)).toBe(true);
  if (flag === "--from" && name === "new.docx") expect(folderText(path)).toContain(LET);
  if (sources.length === 2) expect(folderText(path)).toContain("The rates stand.");
}));

test("a copy of the store whose changes are brought in, and one that is searched, are found before any command opened them", async () => {
  const path = put("a Word file");
  const copy = (): string => inStore(written("Slips back.docx", file(p("Dunmarrow Sailing 12"), p("Slips are let by the month."))));
  expect((await ao("bring", path, copy())).text).toContain("Dunmarrow Sailing 12");
  expect((await ao("find", copy(), "Dunmarrow")).text).toContain("Dunmarrow Sailing 12");
});
