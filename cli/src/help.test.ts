// ao --help and ao help print the usage and exit 0, through the program's entry: a call for help is no usage error. Beside a
// command, --help prints its lines alone.
import { spawnSync } from "node:child_process";
import { join } from "node:path";
import { expect, it } from "vitest";

const MAIN = join(import.meta.dirname, "main.ts");

it.each(["--help", "help", "nope --help"])("ao %s prints the usage and exits 0", (line) => {
  const r = spawnSync(process.execPath, [MAIN, ...line.split(" ")], { encoding: "utf8" });
  expect({ exit: r.status, first: r.stdout.split("\n")[0] }).toEqual({
    exit: 0,
    first: expect.stringMatching(/^usage: ao open <file>/u),
  });
  expect(r.stdout).toMatch(/^ {7}ao --help, ao help +print this$/mu);
});

it.each(["check --help", "help check", "look Loom.xlsx --help"])("ao %s prints that command's lines alone, and where the others are", (line) => {
  const verb = /check|look/u.exec(line)?.[0] ?? "";
  const r = spawnSync(process.execPath, [MAIN, ...line.split(" ")], { encoding: "utf8" });
  expect(r.status).toBe(0);
  const lines = r.stdout.trimEnd().split("\n");
  expect(lines.at(-1)).toBe("ao --help prints every command.");
  expect(lines[0]).toMatch(new RegExp(`^usage: ao ${verb} <file`, "u"));
  for (const l of lines.slice(1, -1)) expect(l).toMatch(new RegExp(`^ {7}ao ${verb} `, "u"));
});
