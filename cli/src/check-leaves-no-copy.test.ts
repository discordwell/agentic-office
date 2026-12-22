// ao check lays a document out from a copy in the system's temporary folder. The copy goes with the check, however it
// ends: at its limit, by a signal, or with the command killed outright. A stand-in soffice that never ends holds a
// check in its drawing, so no LibreOffice is needed.
import { spawn } from "node:child_process";
import { chmodSync, existsSync, mkdirSync, mkdtempSync, readdirSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterAll, expect, it, vi } from "vitest";
import { checkApart } from "./check/apart.ts";
import { limitOf } from "./limit.ts";
import { removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";
import { builtAo } from "./testing/built.ts";

const MAIN = builtAo();
const made: string[] = [];
// Once, since two of the tests run at the same time.
afterAll(() => {
  removeCopies();
  for (const d of made.splice(0)) rmSync(d, { recursive: true, force: true });
});

const letter = (): string => wordFile("Outing.docx", "<w:p><w:r><w:t>The boat goes out at nine.</w:t></w:r></w:p>");

/** A folder of the test's own, and one in it for temporary files. */
function folders(): { readonly dir: string; readonly temp: string } {
  const dir = mkdtempSync(join(tmpdir(), "ao-copies-"));
  made.push(dir);
  mkdirSync(join(dir, "temp"));
  return { dir, temp: join(dir, "temp") };
}

/** A program that copies its document as a check does, says a part, and then never ends. */
const COPIES = `const fs = require("node:fs"), { join } = require("node:path");
const dir = fs.mkdtempSync(join(process.env.AO_COPIES ?? require("node:os").tmpdir(), "ao-check-"));
fs.copyFileSync(process.argv[2], join(dir, "file.docx")); fs.writeSync(3, '{"part":0,"found":[]}\\n'); for (;;);`;

it("leaves no copy of the document when its limit ends it", async () => {
  const [file, { temp }] = [letter(), folders()];
  vi.stubEnv("TMPDIR", temp);
  const said = await checkApart(["check", file], { file, against: null }, process.env, limitOf({ AO_LIMIT_S: "2" }), [process.execPath, "-e", COPIES, "--"]);
  vi.unstubAllEnvs();
  // It came to its copy.
  expect(said.text).toContain("Outing.docx: nothing to mend found in what was checked.");
  expect(readdirSync(temp)).toEqual([]);
});

for (const signal of ["SIGINT", "SIGKILL"] as const)
  it.concurrent(`leaves none when ${signal} ends the command`, { timeout: 90_000 }, async () => {
    const [file, { dir, temp }] = [letter(), folders()];
    const [soffice, draws] = [join(dir, "soffice"), join(dir, "draws")];
    writeFileSync(soffice, `#!/bin/sh\nmktemp > /dev/null\n: > "${draws}"\nexec sleep 60\n`);
    chmodSync(soffice, 0o755);
    const env = { PATH: process.env["PATH"], HOME: dir, AO_DATA: join(dir, "data"), TMPDIR: temp, SOFFICE: soffice, AO_LIMIT_S: "80" };
    const run = spawn(process.execPath, [MAIN, "check", file], { env, stdio: "ignore" });
    await vi.waitFor(() => expect(existsSync(draws)).toBe(true), { timeout: 70_000, interval: 50 });
    // The document's, and what LibreOffice keeps for itself.
    const copies = (): string[] => readdirSync(temp, { recursive: true, encoding: "utf8" }).filter((f) => /\.docx$|(?:^|\/)tmp\./u.test(f));
    expect(copies()).not.toEqual([]);
    run.kill(signal);
    await vi.waitFor(() => expect(copies()).toEqual([]), { timeout: 3000, interval: 20 });
  });
