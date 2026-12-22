// ao pending names each document of a Claude Code session whose work is not finished: one an ao command in another
// process saves now, and one whose folder holds edits no save took. It names none once the save ended and the edits
// are saved. The plugin's Stop hook asks it before a turn ends. A stand-in soffice holds the save in its drawing until
// the test lets it go, so no LibreOffice is needed.
import { spawn } from "node:child_process";
import { chmodSync, existsSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeAll, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { edit } from "./testing/deck-folder.ts";
import { generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { heavyPdf } from "./testing/pdf-bytes.ts";
import { builtAo } from "./testing/built.ts";

const MAIN = builtAo();
const TITLE = /^\{[a-z0-9]+\} title · .*: /u;
let dir = "";

beforeAll(() => {
  dir = mkdtempSync(join(tmpdir(), "ao-pending-"));
  writeFileSync(join(dir, "pages.pdf"), heavyPdf(12, 2));
  writeFileSync(
    join(dir, "soffice"),
    `#!/bin/sh\n: > "${join(dir, "drawing")}"\nwhile [ ! -e "${join(dir, "go")}" ]; do sleep 0.05; done\nfor a in "$@"; do [ "$prev" = "--outdir" ] && out="$a"; prev="$a"; last="$a"; done\nb=$(basename "$last")\nmkdir -p "$out" && cp "${join(dir, "pages.pdf")}" "$out/\${b%.*}.pdf"\n`,
  );
  chmodSync(join(dir, "soffice"), 0o755);
  return () => rmSync(dir, { recursive: true, force: true });
});
afterEach(removeCopies);

/** ao's environment in the session the tests name, with its folder in the test's own. */
const inSession = (): NodeJS.ProcessEnv => ({
  PATH: "",
  CLAUDE_CODE_SESSION_ID: "pending-test",
  AO_DATA: join(dir, "data"),
});
const pending = (...flags: string[]): Promise<{ exit: number; text: string }> =>
  runAo(["pending", "--session", "pending-test", ...flags], { AO_DATA: join(dir, "data") });

describe("ao pending", () => {
  it("names a deck an ao save in another process writes, and none once that save ended", async () => {
    const file = written("Plan.pptx", generatedDeck("briefing.12"));
    await runAo(["open", file], inSession());
    edit(file, 3, TITLE, (l) => `${l} for the spring`);
    const save = spawn(process.execPath, [MAIN, "save", file], {
      // A limit long enough that a slow machine still reaches the drawing after the write.
      env: {
        ...inSession(),
        PATH: process.env["PATH"] ?? "",
        SOFFICE: join(dir, "soffice"),
        AO_LIMIT_S: "600",
      },
      stdio: "ignore",
    });
    const ended = new Promise((done) => save.on("exit", done));
    // The save draws its slides after it writes, and the stand-in holds that drawing until "go": the save runs then.
    while (!existsSync(join(dir, "drawing")) && save.exitCode === null)
      await new Promise((r) => setTimeout(r, 50));
    const during = await pending("--saving");
    writeFileSync(join(dir, "go"), "");
    await ended;
    const after = await pending();
    expect({
      during: during.exit,
      names: during.text.startsWith(`ao is saving ${file} in process ${String(save.pid)}`),
      after: after.exit,
    }).toEqual({ during: 1, names: true, after: 0 });
  }, 180_000);

  it("names a folder with edits no save took, but with --saving, and none once they are saved", async () => {
    const file = written("Plan.pptx", generatedDeck("briefing.12"));
    await runAo(["open", file], inSession());
    const before = await pending();
    edit(file, 3, TITLE, (l) => `${l} for the spring`);
    const edited = await pending();
    const saving = await pending("--saving");
    await runAo(["save", file], inSession());
    const saved = await pending();
    expect({
      before: before.exit,
      edited: edited.exit,
      names: edited.text.startsWith(`${file}.ao/ holds edits no save took (slides/03-`),
      saving: saving.exit,
      saved: saved.exit,
    }).toEqual({ before: 0, edited: 1, names: true, saving: 0, saved: 0 });
  });
});
