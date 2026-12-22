// A save that a fault ends, ao's own or the machine's, answers in one line: the lines it was writing, that the file is
// as it was and the folder keeps its edits, and the error, never the error's stack. What the line advises then writes
// the rest.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it, vi } from "vitest";
import { runAo } from "./cli.ts";
import { shell } from "./testing/book-save.ts";
import { bookFile } from "./testing/books.ts";
import { SAVE_MS } from "./testing/command.ts";
import { edit } from "./testing/deck-folder.ts";
import { generatedDeck } from "./testing/decks.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";

/** A workbook's turn that has a fault of its own where a write holds the words "Peg 7". */
vi.mock("./xlsx/engine.ts", async (real) => {
  const m = await real<typeof import("./xlsx/engine.ts")>();
  return {
    ...m,
    openSheetTurn: (...args: Parameters<typeof m.openSheetTurn>) => {
      const t = m.openSheetTurn(...args);
      const apply = t.s.apply.bind(t.s);
      t.s.apply = (...given: Parameters<typeof apply>) => {
        if (JSON.stringify(given).includes("Peg 7")) throw new RangeError("a fault\nin two lines");
        return apply(...given);
      };
      return t;
    },
  };
});

afterEach(removeCopies);

const ENV = { PATH: "" };

async function pegs(): Promise<string> {
  const s = new XSheet("Pegs");
  s.line(1, 1, [{ v: "Peg" }, { v: "Length" }]);
  for (const [k, length] of [40, 55, 60].entries()) s.line(k + 2, 1, [{ v: `Peg ${k + 1}` }, { v: length }]);
  const file = bookFile("Pegs.xlsx", [s]);
  expect((await runAo(["open", file], ENV)).exit).toBe(0);
  return file;
}
const sheet = (file: string): string => join(`${file}.ao`, "sheets/Pegs.md");
const lines = (file: string): string[] => readFileSync(sheet(file), "utf8").trimEnd().split("\n");
function add(file: string, ...more: readonly string[]): void {
  writeFileSync(sheet(file), `${[...lines(file), ...more].join("\n")}\n`);
}
const stopped = async (file: string): Promise<string> =>
  runAo(["save", file], ENV).then(
    (said) => `ended ${said.exit}: ${said.text}`,
    (error: unknown) => (error instanceof Error ? error.message : String(error)),
  );

describe("a workbook's save that ao's own fault ends", () => {
  it("names the one line it was writing, and saves the others once that line is out", async () => {
    const file = await pegs();
    const was = readFileSync(file);
    add(file, "A5: Peg 7");
    const mine = lines(file);
    expect(await stopped(file)).toBe(
      `The save of Pegs.xlsx stopped on an error while it wrote sheets/Pegs.md line ${mine.length}, so nothing is written: Pegs.xlsx is as it was, and your edits are still in the folder, unsaved. Take that line out, or word it another way, and save again: the others then go in. The error: RangeError: a fault in two lines`,
    );
    expect(readFileSync(file).equals(was)).toBe(true);
    expect(lines(file)).toEqual(mine);
    writeFileSync(sheet(file), `${[...mine.slice(0, -1), "A5: Peg 8"].join("\n")}\n`);
    expect((await runAo(["save", file], ENV)).exit).toBe(0);
  });

  it("names every line of the write it was making", async () => {
    const file = await pegs();
    add(file, "A5: Peg 7", "B5: 70");
    const n = lines(file).length;
    expect(await stopped(file)).toContain(
      `while it wrote sheets/Pegs.md lines ${n - 1} and ${n}, so nothing is written: Pegs.xlsx is as it was, and your edits are still in the folder, unsaved. Save those lines a few at a time: all but the one it stops on then go in. `,
    );
  });
});

describe("a save that a full disk ends prints one line, exit 2, and the next writes the edits", () => {
  const PRELOAD = `--import=${join(import.meta.dirname, "testing/no-space.ts")}`;
  const makes: Readonly<Record<string, () => Promise<string>>> = {
    "Pegs.xlsx": async () => {
      const file = await pegs();
      add(file, "A5: Peg 9");
      return file;
    },
    "Plan.pptx": async () => {
      const file = written("Plan.pptx", generatedDeck("briefing.12"));
      await runAo(["open", file], ENV);
      edit(file, 3, /^\{[a-z0-9]+\} title · .*: /u, (l) => `${l} for the spring`);
      return file;
    },
    "Boats.docx": async () => {
      const file = join(written("Boats", new Uint8Array()), "..", "Boats.docx");
      expect((await runAo(["new", file], ENV)).exit).toBe(0);
      editBody(file, (body) => [...body, "", "The punt is dry."]);
      return file;
    },
  };
  for (const [name, make] of Object.entries(makes))
    for (const [when, onto, says] of [
      ["before it writes", "", `so nothing is written: ${name} is as it was`],
      ["after it wrote", "undo.json", `so ${name} and its folder are put back as they were before the save`],
    ] as const)
      it(
        `${name}, ${when} the file`,
        async () => {
          const file = await make();
          const was = readFileSync(file);
          const full = await shell(["save", file], { ...ENV, NODE_OPTIONS: PRELOAD, NO_SPACE_BESIDE: name, NO_SPACE_FOR: onto });
          expect(full.text.trimEnd().split("\n"), full.text).toHaveLength(1);
          expect(full.text).toContain(`ao: The save of ${name} stopped on an error`);
          expect(full.text).toContain(says);
          expect(full.text).toContain("The error: ENOSPC: no space left on device, write");
          expect(full.exit).toBe(2);
          expect(readFileSync(file).equals(was)).toBe(true);
          const next = await shell(["save", file], ENV);
          expect(next.exit, next.text).toBe(0);
          expect(readFileSync(file).equals(was)).toBe(false);
        },
        SAVE_MS * 2,
      );
});
