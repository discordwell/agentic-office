// Where ao finds LibreOffice: its macOS installer puts soffice inside LibreOffice.app, on no PATH, and a Mac whose
// LibreOffice ao cannot find draws no page or slide.
import { chmodSync, mkdirSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { sofficeOf } from "@agentic-office/host/soffice";

const dirs: string[] = [];
afterEach(() => {
  for (const dir of dirs.splice(0)) rmSync(dir, { recursive: true, force: true });
});

describe("sofficeOf", () => {
  it("finds a LibreOffice installed as a macOS app when no PATH entry holds soffice", () => {
    const home = mkdtempSync(join(tmpdir(), "ao-soffice-"));
    dirs.push(home);
    const macos = join(home, "Applications/LibreOffice.app/Contents/MacOS");
    mkdirSync(macos, { recursive: true });
    writeFileSync(join(macos, "soffice"), "#!/bin/sh\n");
    chmodSync(join(macos, "soffice"), 0o755);
    const env = { HOME: home, PATH: join(home, "bin") };
    expect(sofficeOf(env, "darwin")).toBe(join(macos, "soffice"));
    expect(sofficeOf(env, "linux")).toBeNull();
  });
});
