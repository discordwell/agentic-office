// A file of a store the host supplies that no ao command has opened yet, named beside the file a command is about: the
// file a new one looks like or is made from, a copy whose changes are brought in, the file as it was, and the one find
// searches. Each is brought from the store first, as ao open brings the file it opens.
import { existsSync, readFileSync, rmSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import type { VersionId } from "@agentic-office/files";
import { diskHost, useHost } from "@agentic-office/host/host";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { para } from "./testing/lists.ts";
import { textPdf } from "./testing/page-files.ts";
import { contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { wordFile } from "./testing/word.ts";

/** The store's files by the path of their working copy, and the paths the host has been told of. */
const held = new Map<string, Uint8Array>();
const told = new Set<string>();

beforeEach(() =>
  useHost({
    ...diskHost,
    ready: (paths) => Promise.resolve(paths.forEach((p) => told.add(p))),
    store: (path) => {
      const bytes = told.has(path) ? held.get(path) : undefined;
      if (bytes === undefined) return null;
      const version = "v1" as VersionId;
      return { head: () => Promise.resolve({ version, bytes }), commit: () => Promise.resolve({ refused: "read only" }) };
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
const word = (name: string, ...lines: readonly string[]): string => wordFile(name, lines.map((l) => para(l)).join(""));
function crew(): string {
  const s = new XSheet("Crew");
  s.line(1, 1, [{ v: "Name" }, { v: "Oars" }]);
  s.line(2, 1, [{ v: "Marl" }, { v: 4 }]);
  return written("crew.xlsx", writeXlsx({ title: "Crew", sheets: [s], names: [], date1904: false }));
}
const deck = (): string => written("skiffs.pptx", smallDeck("Skiffs", [{ layout: "Title and Content", pieces: [titleOf("Skiffs"), contentOf(["Two are dry"])] }]));
const list = (): string => written("oars.csv", new TextEncoder().encode("Name,Oars\nMarl,4\n"));
const ran = (...args: string[]): ReturnType<typeof runAo> => runAo(args, { PATH: "" });

describe("a file of the host's store that ao has not opened yet", () => {
  it.each([
    ["the deck a new deck looks like", "new.pptx", "--like", deck, ""],
    ["the Word file a new one looks like", "new.docx", "--like", () => word("notice.docx", "The slip is shut."), ""],
    ["the PDF a Word file is made from", "new.docx", "--from", () => written("tide.pdf", textPdf([{ lines: ["High water at six"] }])), ""],
    ["the PDF whose page a new PDF takes", "new.pdf", "--from", () => written("tide.pdf", textPdf([{ lines: ["High water"] }, { lines: ["Low water"] }])), " · page 2"],
    ["the list a workbook is made from", "new.xlsx", "--from", list, ""],
    ["the workbook a list is made from", "new.csv", "--from", crew, " · sheet Crew"],
  ])("is %s", async (_, name, flag, make, words) => {
    const source = inStore(make());
    const file = join(dirname(source), name);
    expect(await ran("new", file, flag, `${source}${words}`)).toMatchObject({ exit: 0 });
    expect(existsSync(file)).toBe(true);
  });

  it("is each of the Word files joined into one", async () => {
    const [one, two] = [inStore(word("wall.docx", "The wall was walked.")), inStore(word("dates.docx", "Work starts in May."))];
    const file = join(dirname(one), "whole.docx");
    expect(await ran("new", file, "--from", one, two)).toMatchObject({ exit: 0 });
    expect(readFileSync(join(`${file}.ao`, "body.md"), "utf8")).toMatch(/The wall was walked\.[\s\S]*Work starts in May\./u);
  });

  it.each([
    ["the copy whose changes are brought in", (file: string, copy: string) => ["bring", file, copy], /slip back\.docx changed "The slip is shut until May\."/u],
    ["the file as it was before", (file: string, copy: string) => ["check", file, "--against", copy], /^slip\.docx against slip back\.docx: /u],
    ["the file searched", (_: string, copy: string) => ["find", copy, "June"], /The slip is shut until June\./u],
  ])("is %s", async (_, line, said) => {
    const file = word("slip.docx", "The slip is shut until May.");
    expect((await ran(...line(file, inStore(word("slip back.docx", "The slip is shut until June."))))).text).toMatch(said);
  });
});
