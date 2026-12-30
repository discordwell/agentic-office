// A LibreOffice that is started and does nothing, from the first or in the middle of its work, is given up within
// seconds and nothing of it is left running; a save has written its file all the same. One that is slow but works is
// waited for.
import { chmodSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, expect, test, vi } from "vitest";
import { groupInPs } from "@agentic-office/host/at-work";
import { sofficeOf } from "@agentic-office/host/soffice";
import { each } from "../../calls/src/testing/each.ts";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { ao, folderText, LET, put, typed, type Kind } from "./testing/kinds.ts";
import { textPdf } from "./testing/toc.ts";

let dir = "";
beforeEach(() => {
  dir = mkdtempSync(join(tmpdir(), "ao-silent-"));
});
afterEach(() => {
  rmSync(dir, { recursive: true, force: true });
  removeCopies();
});

const NEVER = "sleep 300";
const MIDDLE = 'mkdir -p "$out"; printf "%%PDF-1.7 half" > "$out/half.pdf"; i=0; while [ $i -lt 200000 ]; do i=$((i+1)); done; sleep 300';
/** Seven seconds of work, longer than the silence after which ao gives up, then the pages. */
const SLOW = 'end=$(($(date +%s) + 7)); while [ $(date +%s) -lt $end ]; do :; done; b=$(basename "$last"); mkdir -p "$out" && cp "$0.pdf" "$out/${b%.*}.pdf"';

/** ao with a soffice on the PATH that does `work`: what it says, and how many seconds it took. */
async function withOffice(work: string, ...args: string[]): Promise<{ exit: number; text: string; seconds: number }> {
  const soffice = join(dir, "soffice");
  writeFileSync(`${soffice}.pdf`, textPdf([["Slips"]]));
  writeFileSync(soffice, ["#!/bin/sh", 'echo $$ >> "$0.pids"', 'for a in "$@"; do [ "$prev" = "--outdir" ] && out="$a"; prev="$a"; last="$a"; done', work, ""].join("\n"));
  chmodSync(soffice, 0o755);
  const from = performance.now();
  const { exit, text } = await runAo(args, { PATH: `${dir}:${process.env["PATH"] ?? ""}`, AO_LIMIT_S: "40" });
  return { exit, text, seconds: (performance.now() - from) / 1000 };
}
const alive = (pid: string): boolean => {
  try {
    return process.kill(Number(pid), 0);
  } catch {
    return false;
  }
};
const noneLeft = (): Promise<void> => vi.waitFor(() => expect(readFileSync(join(dir, "soffice.pids"), "utf8").trim().split("\n").filter(alive)).toEqual([]), { timeout: 10_000 });

test("a save, and a look, answer within seconds that LibreOffice does nothing, the save with its file written, and end it", { timeout: 200_000 }, () =>
  each<Kind, string, string>([["a Word file", MIDDLE, "save"], ["a deck", NEVER, "look"]], async (kind, work, verb) => {
    const path = put(kind);
    await ao("open", path);
    if (verb === "save") typed(path, LET, "Dunmarrow Sailing 12");
    const { exit, text, seconds } = await withOffice(work, verb, path);
    expect([exit, seconds < 20], text).toEqual([verb === "save" ? 0 : 1, true]);
    expect(text).toMatch(/LibreOffice does not answer here \(\S*\/soffice was started, did nothing for 5 s and was ended\)/u);
    await noneLeft();
    if (verb === "look") return;
    expect(text).toMatch(/^Saved [\s\S]*^The file is saved, but .* ao look ".*" (?:--pages 1 )?draws them once it does/mu);
    await ao("open", path, "--fresh");
    expect(folderText(path)).toContain("Dunmarrow Sailing 12");
  }));

test("a LibreOffice that is slow but works is waited for", { timeout: 120_000 }, async () => {
  const path = put("a Word file");
  await ao("open", path);
  typed(path, LET, "Dunmarrow Sailing 12");
  const { exit, text, seconds } = await withOffice(SLOW, "save", path);
  expect([exit, seconds > 6, /not laid out|does not answer/u.test(text)], text).toEqual([0, true, false]);
});

test("a process group's work, as macOS lists it, is the time of all its processes and whether one of them runs", () => {
  const table = ["    1 Ss     3:12.40", "  512 S      0:01.25", "  512 R+    1:00.05", "  77 S 0:09.00", ""].join("\n");
  expect([512, 1, 9].map((g) => groupInPs(table, g))).toEqual([{ cpuMs: 61_300, busy: true }, { cpuMs: 192_400, busy: false }, null]);
});

test("a LibreOffice installed as a macOS app is found there though no PATH holds soffice, and only there", () => {
  const macos = join(dir, "Applications/LibreOffice.app/Contents/MacOS");
  mkdirSync(macos, { recursive: true });
  writeFileSync(join(macos, "soffice"), "#!/bin/sh\n", { mode: 0o755 });
  const env = { HOME: dir, PATH: join(dir, "bin") };
  expect([sofficeOf(env, "darwin"), sofficeOf(env, "linux")]).toEqual([join(macos, "soffice"), null]);
});
