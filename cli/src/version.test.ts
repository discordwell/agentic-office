// ao --version and ao version print the release's version, the package's, and exit 0, through the program's entry.
import { spawnSync } from "node:child_process";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { builtAo } from "./testing/built.ts";

const MAIN = builtAo();
const PACKAGE = join(import.meta.dirname, "../../package.json");

const ao = (...args: string[]): { readonly exit: number | null; readonly out: string } => {
  const r = spawnSync(process.execPath, [MAIN, ...args], { encoding: "utf8" });
  return { exit: r.status, out: r.stdout };
};

describe("ao's version", () => {
  it("is printed by --version and by version, each alone, as the package names it", () => {
    const version = (JSON.parse(readFileSync(PACKAGE, "utf8")) as { version: string }).version;
    expect([ao("--version"), ao("version")]).toEqual([
      { exit: 0, out: `${version}\n` },
      { exit: 0, out: `${version}\n` },
    ]);
  });

  it("is a usage error beside anything else, and the usage names it", () => {
    const wrong = [ao("--version", "--track"), ao("version", "memo.docx")];
    expect(wrong.map((r) => r.exit)).toEqual([2, 2]);
    expect(wrong[0]?.out).toMatch(/^ {7}ao --version, ao version +print ao's version$/mu);
  });
});
