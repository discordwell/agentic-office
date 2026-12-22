// A LibreOffice that is started and does nothing, from the first or in the middle of its work, is given up within
// seconds: a save has written its file and says that the pages could not be drawn, a look and a check say why they have
// none, and nothing ao started is left running. One that is slow but works is waited for.
import { chmodSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { groupInPs } from "@agentic-office/host/at-work";
import { runAo } from "./cli.ts";
import { edit, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck } from "./testing/decks.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { textPdf } from "./testing/page-files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

const NEVER = "sleep 300";
const MIDDLE = 'mkdir -p "$out"; printf "%%PDF-1.7 half" > "$out/half.pdf"; i=0; while [ $i -lt 200000 ]; do i=$((i+1)); done; sleep 300';
/** Seven seconds of work, longer than the silence ao gives up after, then the pages. */
const SLOW = 'end=$(($(date +%s) + 7)); while [ $(date +%s) -lt $end ]; do :; done; b=$(basename "$last"); mkdir -p "$out" && cp "$0.pdf" "$out/${b%.*}.pdf"';

let dir = "";
beforeEach(() => {
  dir = mkdtempSync(join(tmpdir(), "ao-silent-"));
});
afterEach(() => {
  rmSync(dir, { recursive: true, force: true });
  removeCopies();
});

/** ao with a soffice on the PATH that does `work`, and forty seconds: what it says, and how many of them it took. */
async function ao(work: string, ...args: string[]) {
  const soffice = join(dir, "soffice");
  writeFileSync(`${soffice}.pdf`, textPdf([{ lines: ["Beans", "The beans are in."] }]));
  writeFileSync(
    soffice,
    ["#!/bin/sh", 'echo $$ >> "$0.pids"', 'for a in "$@"; do [ "$prev" = "--outdir" ] && out="$a"; prev="$a"; last="$a"; done', work, ""].join("\n"),
  );
  chmodSync(soffice, 0o755);
  const from = performance.now();
  const said = await runAo(args, { PATH: `${dir}:${process.env["PATH"] ?? ""}`, AO_LIMIT_S: "40" });
  return { ...said, seconds: (performance.now() - from) / 1000 };
}
const alive = (pid: string): boolean => {
  try {
    return process.kill(Number(pid), 0);
  } catch {
    return false;
  }
};
/** None of the programs ao started still runs, once the machine has cleared away those that were ended. */
const noneLeft = (): Promise<void> =>
  vi.waitFor(() => expect(readFileSync(join(dir, "soffice.pids"), "utf8").trim().split("\n").filter(alive)).toEqual([]), { timeout: 10_000 });

const WHY = /LibreOffice does not answer here \(\S*\/soffice was started, did nothing for 5 s and was ended\)/u;
/** Seconds within which an answer comes that waited for one silence, on a busy machine. */
const SOON = 20;
const garden = (): string => wordFile("Garden.docx", `${para("Beans")}${para("The beans are in.")}`);
const inWord = (file: string): void => editBody(file, (lines) => lines.map((l) => l.replace("are in", "are up")));

describe("a LibreOffice that does nothing", () => {
  it.each([
    ["from the first", NEVER],
    ["from the middle on", MIDDLE],
  ])("%s leaves a Word file's save written within seconds, which says that its pages were not laid out", async (_, work) => {
    const file = garden();
    await runAo(["open", file], { PATH: "" });
    inWord(file);
    const save = await ao(work, "save", file);
    expect({ exit: save.exit, soon: save.seconds < SOON }, save.text).toEqual({ exit: 0, soon: true });
    await noneLeft();
    expect(save.text).toMatch(/^Saved Garden\.docx/u);
    expect(save.text).toMatch(new RegExp(`^The file is saved, but its pages were not laid out, .*: ${WHY.source}\\. ao look ".*" draws them once it does\\.$`, "mu"));
    await runAo(["close", file], { PATH: "" });
    await runAo(["open", file], { PATH: "" });
    expect(readFileSync(join(`${file}.ao`, "body.md"), "utf8")).toContain("The beans are up.");
  }, 120_000);

  it("leaves a deck's save written within seconds, which says that its slides were not drawn", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await runAo(["open", file], { PATH: "" });
    edit(file, 3, /^\{[a-z0-9]+\} title · .*: /u, (l) => `${l} (revised)`);
    const save = await ao(NEVER, "save", file);
    expect({ exit: save.exit, soon: save.seconds < SOON }, save.text).toEqual({ exit: 0, soon: true });
    await noneLeft();
    expect(save.text).toMatch(new RegExp(`^The file is saved, but what changed on slides 3 could not be drawn: ${WHY.source}\\. ao look ".*" --pages 3 draws them once it does\\.$`, "mu"));
    expect(readFileSync(slidePath(file, 3), "utf8")).toContain("(revised)");
  }, 120_000);

  it("ends a look and a check within seconds, each with the reason", async () => {
    const file = garden();
    const look = await ao(NEVER, "look", file);
    expect({ exit: look.exit, soon: look.seconds < SOON }, look.text).toEqual({ exit: 1, soon: true });
    await noneLeft();
    expect(look.text).toMatch(new RegExp(`^ao look: Garden\\.docx was not drawn: ${WHY.source}\\.$`, "mu"));
    const check = await ao(NEVER, "check", file);
    expect({ exit: check.exit, soon: check.seconds < SOON }, check.text).toEqual({ exit: 1, soon: true });
    await noneLeft();
    expect(check.text).toMatch(new RegExp(`^Not checked, as ${WHY.source}: .*\\. Look at that yourself\\.$`, "mu"));
    const slides = await ao(NEVER, "look", written("Deck.pptx", generatedDeck("briefing.6")), "--pages", "2");
    expect({ exit: slides.exit, soon: slides.seconds < SOON }, slides.text).toEqual({ exit: 1, soon: true });
    expect(slides.text).toMatch(WHY);
    expect(slides.text).toMatch(/^Not drawn: slides 2\. ao look ".*" --pages 2 draws them once LibreOffice answers\.$/mu);
  }, 120_000);
});

describe("a LibreOffice that is slow but works", () => {
  it("is waited for", async () => {
    const file = garden();
    await runAo(["open", file], { PATH: "" });
    inWord(file);
    const save = await ao(SLOW, "save", file);
    expect(save.exit, save.text).toBe(0);
    expect(save.seconds).toBeGreaterThan(6);
    expect(save.text).not.toMatch(/not laid out|does not answer/u);
  }, 120_000);
});

describe("a process group's work, as macOS lists it", () => {
  it("is the time of all its processes, and whether one of them runs", () => {
    const table = ["    1 Ss     3:12.40", "  512 S      0:01.25", "  512 R+    1:00.05", "  77 S 0:09.00", ""].join("\n");
    expect(groupInPs(table, 512)).toEqual({ cpuMs: 61_300, busy: true });
    expect(groupInPs(table, 1)).toEqual({ cpuMs: 192_400, busy: false });
    expect(groupInPs(table, 9)).toBeNull();
  });
});
