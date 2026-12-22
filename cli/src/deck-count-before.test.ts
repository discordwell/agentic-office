// A deck's save draws the slides it changed and, to say what is new, the deck as it was before. Where LibreOffice has
// no time for that second drawing, the receipt gives the count of slides alone, with no word on what it did not learn.
import { chmodSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { edit } from "./testing/deck-folder.ts";
import { generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { heavyPdf } from "./testing/pdf-bytes.ts";

let dir = "";
afterEach(() => {
  rmSync(dir, { recursive: true, force: true });
  removeCopies();
});

it("a save that could not draw the deck as it was gives its count of slides and no more", async () => {
  dir = mkdtempSync(join(tmpdir(), "ao-test-"));
  writeFileSync(join(dir, "pages.pdf"), heavyPdf(6, 2));
  const lines = [
    "#!/bin/sh",
    'for a in "$@"; do [ "$prev" = "--outdir" ] && out="$a"; prev="$a"; last="$a"; done',
    `[ -f "${dir}/once" ] && exit 1`,
    `touch "${dir}/once"`,
    'b=$(basename "$last")',
    `mkdir -p "$out" && cp "${dir}/pages.pdf" "$out/\${b%.*}.pdf"`,
    "",
  ];
  const soffice = join(dir, "soffice");
  writeFileSync(soffice, lines.join("\n"));
  chmodSync(soffice, 0o755);
  const env = { PATH: process.env["PATH"] ?? "", SOFFICE: soffice };
  const file = written("Alder plan.pptx", generatedDeck("briefing.6"));
  expect((await runAo(["open", file], env)).exit).toBe(0);
  edit(file, 2, /^\{[a-z0-9]+\} title\b.*: /u, (l) => `${l.split(": ")[0] ?? ""}: Alders by the water`);
  const saved = await runAo(["save", file], env);
  expect(saved.exit, saved.text).toBe(0);
  const count = saved.text.split("\n").filter((l) => /\b6 slides\b/u.test(l));
  expect(count).toEqual(["- 6 slides"]);
});
