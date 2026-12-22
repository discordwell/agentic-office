// A close never names what stands in ao's own folder as left by the work, nor takes any of it away: not where that
// folder lies in work/ beside the document or in the document's scratch folder, by whatever variable it was chosen, by
// a link, or by an earlier command with another choice. What an agent left beside it is named, with what removes only that.
import { existsSync, mkdirSync, realpathSync, symlinkSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it, vi } from "vitest";
import { aoData } from "../build/assets.ts";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { removeScratch, scratchNamed } from "./testing/scratch.ts";
import { wordFile } from "./testing/word.ts";

afterEach(() => {
  vi.unstubAllEnvs();
  removeScratch();
  removeCopies();
});

const RENDERS_NOT = { PATH: "" };
const KEYS = ["AO_DATA", "CLAUDE_PLUGIN_DATA", "XDG_CACHE_HOME", "HOME", "TMPDIR"];

/** A letter opened, the folder of scratch files its open named, and work/ beside it, which is not there yet. */
async function opened(): Promise<{ readonly file: string; readonly work: string; readonly place: string }> {
  const file = wordFile("Moorings.docx", "<w:p><w:r><w:t>The boats lie at the north quay.</w:t></w:r></w:p>");
  const open = await runAo(["open", file], RENDERS_NOT);
  expect(open.exit).toBe(0);
  return { file, work: join(dirname(file), "work"), place: scratchNamed(open.text) };
}

/** ao's folder as a command with these variables alone chooses it, with a session's record in it; its path. */
function records(vars: Readonly<Record<string, string>>): string {
  const dir = aoData(vars);
  mkdirSync(join(dir, "sessions"), { recursive: true });
  writeFileSync(join(dir, "sessions", "moorings.txt"), "/moorings\n");
  writeFileSync(join(dir, "last-answer.json"), "{}\n");
  writeFileSync(join(dir, "parts.mjs"), "\n");
  return dir;
}

const kept = (dir: string): boolean => ["sessions/moorings.txt", "last-answer.json", "parts.mjs"].every((f) => existsSync(join(dir, f)));

/** Each variable that can put ao's folder in `at`. */
const WAYS: readonly (readonly [string, (at: string) => Readonly<Record<string, string>>])[] = [
  ["AO_DATA", (at) => ({ AO_DATA: at })],
  ["AO_DATA further down", (at) => ({ AO_DATA: join(at, "notes/kept/ao") })],
  ["CLAUDE_PLUGIN_DATA", (at) => ({ CLAUDE_PLUGIN_DATA: join(at, "data") })],
  ["XDG_CACHE_HOME", (at) => ({ XDG_CACHE_HOME: at })],
  ["HOME", (at) => ({ HOME: at })],
  ["TMPDIR", (at) => ({ TMPDIR: at })],
];

describe("a close with ao's own folder among the scratch files", () => {
  for (const [way, vars] of WAYS)
    it(`says nothing of it in work/ beside the document and keeps it, chosen by ${way}, by this command or another`, async () => {
      for (const same of [true, false]) {
        const { file, work } = await opened();
        mkdirSync(work);
        const dir = records(vars(work));
        if (same) for (const key of KEYS) vi.stubEnv(key, vars(work)[key]);
        const closed = await runAo(["close", file], RENDERS_NOT);
        vi.unstubAllEnvs();
        expect(closed.exit).toBe(0);
        expect(closed.text).not.toContain(work);
        expect(kept(dir)).toBe(true);
      }
    });

  it("says nothing of it in the document's scratch folder, and keeps it there while the scripts go", async () => {
    const { file, place } = await opened();
    const dir = records({ TMPDIR: place });
    writeFileSync(join(place, "fix.py"), "print()\n");
    const closed = await runAo(["close", file], RENDERS_NOT);
    expect(closed.text).not.toContain(place);
    expect(kept(dir)).toBe(true);
    expect(existsSync(join(place, "fix.py"))).toBe(false);
  });

  it("knows it past a link, to it or on the way to it", async () => {
    const { file, work } = await opened();
    mkdirSync(join(work, "real"), { recursive: true });
    symlinkSync(join(work, "real"), join(work, "link"));
    symlinkSync(records({ AO_DATA: join(realpathSync(dirname(file)), "elsewhere") }), join(work, "ao"));
    // As an ao that left no mark in its folder made it.
    writeFileSync(join(work, "real", "last-answer.json"), "{}\n");
    vi.stubEnv("AO_DATA", join(work, "link"));
    const closed = await runAo(["close", file], RENDERS_NOT);
    expect(closed.text).not.toContain(work);
  });

  it("names the files beside it, with what removes those alone", async () => {
    const { file, work } = await opened();
    mkdirSync(join(work, "notes"), { recursive: true });
    const dir = records({ AO_DATA: join(work, "notes", "ao") });
    writeFileSync(join(work, "notes", "tides.csv"), "1\n");
    writeFileSync(join(work, "fix.py"), "print()\n");
    const closed = await runAo(["close", file], RENDERS_NOT);
    const line = closed.text.split("\n").find((l) => l.includes(`${work}/`)) ?? "";
    expect(line).toContain("holds 2 files.");
    expect([...line.matchAll(/"([^"]+)"/gu)].map((m) => m[1]).sort()).toEqual([join(work, "fix.py"), join(work, "notes", "tides.csv")]);
    expect(kept(dir)).toBe(true);
  });
});
