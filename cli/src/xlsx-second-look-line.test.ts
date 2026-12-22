// Two lines of format.md for the same cells give them the words of both. Where a word of the second is not written, the
// receipt names that line, and the folder keeps it beside the look the first gave, so the next save says it again and
// takes no look off.
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";

const NO_RENDERER = { PATH: "" };
const dirs: string[] = [];
afterEach(() => {
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
});

it.each(["A2:A4: bold", "a2:a4 bold"])("keeps a wrong second line beside the look %s gave", async (first) => {
  const dir = mkdtempSync(join(tmpdir(), "ao-test-"));
  dirs.push(dir);
  const file = join(dir, "Skiffs.xlsx");
  await runAo(["new", file], NO_RENDERER);
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), "1 | Skiff | Oars\n2 | Beech | 4\n3 | Cedar | 6\n4 | Hazel | 8\n");
  const save = () => runAo(["save", file], NO_RENDERER);
  expect((await save()).exit).toBe(0);
  const path = join(`${file}.ao`, "format.md");
  const looks = (): string[] => readFileSync(path, "utf8").split("\n").filter((l) => l.startsWith("A2:A4"));
  const text = `${readFileSync(path, "utf8").trimEnd()}\n## Sheet1\n${first}\nA2:A4: fill puce\n`;
  writeFileSync(path, text);
  const at = text.split("\n").indexOf("A2:A4: fill puce") + 1;
  const r = await save();
  expect(r.exit).toBe(1);
  expect(r.text).toMatch(new RegExp(`format\\.md line ${at}(?:, now \\d+)?: A2:A4: fill puce: "fill puce" needs a colour`, "u"));
  expect(looks()).toEqual(["A2:A4: bold", "A2:A4: fill puce"]);
  const again = await save();
  expect(again.exit).toBe(1);
  expect(again.text).toContain('A2:A4: fill puce: "fill puce" needs a colour');
  expect(looks()).toEqual(["A2:A4: bold", "A2:A4: fill puce"]);
  writeFileSync(path, readFileSync(path, "utf8").replace("fill puce", "fill FFEE99"));
  const fixed = await save();
  expect(fixed.exit, fixed.text).toBe(0);
  expect(looks()).toEqual(["A2:A4: bold · fill FFEE99"]);
});
