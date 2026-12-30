// Saves in processes of their own, as a shell or a server starts them: two at once, one killed while others wait for
// it, one that stands stopped meanwhile, and one that a full disk ends. The file is whole after each, and holds what was
// typed once the next save has ended, once.
import { spawn } from "node:child_process";
import { appendFileSync, readdirSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, test } from "vitest";
import { each } from "../../calls/src/testing/each.ts";
import { made, rows } from "../../calls/src/testing/sheets.ts";
import { ENDS_S, server, shell, stopServers } from "./testing/book-save.ts";
import { builtAo } from "./testing/built.ts";
import { SAVE_MS } from "./testing/command.ts";
import { removeCopies, written } from "./testing/files.ts";
import { ao, bytesAt, folderOf, folderText, KINDS, LET, onEachKind, put, typed, type Kind } from "./testing/kinds.ts";

afterEach(() => {
  stopServers();
  removeCopies();
});
const ENV = { PATH: "" };

/** How often the file, laid out by an ao that has not seen it, holds these words. */
async function times(path: string, words: string): Promise<number> {
  const copy = written(path.split("/").at(-1) ?? "", bytesAt(path));
  await ao("open", copy);
  return folderText(copy).split(words).length - 1;
}

test("two saves of one file started at once leave what was typed in it once, at the latest with the next save", { timeout: SAVE_MS * 4 }, () =>
  onEachKind(async (kind) => {
    const path = put(kind);
    await ao("open", path);
    typed(path, LET, "Dunmarrow Sailing 12");
    const both = await Promise.all([shell(["save", path], ENV), shell(["save", path], ENV)]);
    expect(both.some((s) => s.exit === 0 && s.text.includes(`Saved ${KINDS[kind].name}`)), both.map((s) => s.text).join("\n")).toBe(true);
    expect((await ao("save", path)).exit).toBe(0);
    expect([await times(path, "Dunmarrow Sailing 12"), await times(path, LET)]).toEqual([1, 0]);
  }));

test("a workbook's save killed while others wait for it leaves the file as it was, the next says so, and one that stands stopped holds nobody up", { timeout: SAVE_MS * 6 }, async () => {
  const LAST = 3001;
  const env = { ...ENV, AO_LIMIT_S: ENDS_S };
  const path = written("Strata.xlsx", made({ Cores: [["Code", "Depth", "Weight"], ...rows(2, LAST, (r) => [`R${r}`, r % 50, r * 1.5])] }));
  await shell(["open", path], env);
  appendFileSync(join(folderOf(path), "sheets/Cores.md"), `D1: Middle\nD2:D${LAST}: =AVERAGEIFS(C$2:C$${LAST},B$2:B$${LAST},"<="&B2)\n`);
  const left = await (await server({ ...env, AO_LIMIT_S: "1" }))("save", { path });
  const going = Number(/goes on in process (\d+);/u.exec(left)?.[1]);
  expect(going, left).toBeGreaterThan(1);
  // It gets no further, however fast the machine is, until the others wait for it.
  process.kill(going, "SIGSTOP");
  const waits = spawn(process.execPath, [builtAo(), "look", path], { env, stdio: ["ignore", "pipe", "ignore"] });
  let answer = "";
  waits.stdout.on("data", (d: Buffer) => (answer += d.toString()));
  const ended = new Promise<void>((done) => waits.on("close", () => done()));
  await new Promise((r) => setTimeout(r, 1_500));
  waits.kill("SIGSTOP");
  process.kill(going, "SIGKILL");
  const next = await shell(["save", path], env);
  expect(next.text).toMatch(/^The save of Strata\.xlsx was ended before it wrote anything: the file is as it was/mu);
  expect((await shell(["save", path], env)).exit).toBe(0);
  expect(await times(path, "Middle")).toBe(1);
  waits.kill("SIGCONT");
  await ended;
  // What it says depends on how far it was when it was stopped: that a save was ended, or how the drawing went.
  expect(answer).not.toBe("");
  expect(await times(path, "Middle")).toBe(1);
  expect(readdirSync(dirname(path)).filter((name) => name.startsWith("."))).toEqual([]);
});

const FULL = `--import=${join(import.meta.dirname, "testing/no-space.ts")}`;

test("a save that a full disk ends, before or after it wrote the file, says so in one line, leaves the file and the folder as they were, and the next one saves", { timeout: SAVE_MS * 8 }, () =>
  each<Kind, string>([["a Word file", ""], ["a workbook", "undo.json"], ["a deck", "undo.json"], ["a PDF", ""]], async (kind, onto) => {
    const [{ name, bytes }, path] = [KINDS[kind], put(kind)];
    await ao("open", path);
    typed(path, LET, "Dunmarrow Sailing 12");
    const mine = folderText(path);
    const full = await shell(["save", path], { ...ENV, NODE_OPTIONS: FULL, NO_SPACE_BESIDE: name, NO_SPACE_FOR: onto });
    const says = onto === "" ? `so nothing is written: ${name} is as it was` : `so ${name} and its folder are put back as they were before the save`;
    expect([full.exit, full.text.trimEnd().split("\n").length, full.text.includes(says), full.text.includes("ENOSPC")], full.text).toEqual([2, 1, true, true]);
    expect([bytesAt(path), folderText(path)]).toEqual([bytes, mine]);
    expect((await ao("save", path)).exit).toBe(0);
    expect(await times(path, "Dunmarrow Sailing 12")).toBe(1);
  }));
