// ao --help and ao help print the usage and exit 0, through the program's entry: a call for help is no usage error.
import { spawnSync } from "node:child_process";
import { join } from "node:path";
import { expect, it } from "vitest";

const MAIN = join(import.meta.dirname, "main.ts");

it.each(["--help", "help", "save --help"])("ao %s prints the usage and exits 0", (line) => {
  const r = spawnSync(process.execPath, [MAIN, ...line.split(" ")], { encoding: "utf8" });
  expect({ exit: r.status, first: r.stdout.split("\n")[0] }).toEqual({
    exit: 0,
    first: expect.stringMatching(/^usage: ao open <file>/u),
  });
  expect(r.stdout).toMatch(/^ {7}ao --help, ao help +print this$/mu);
});
