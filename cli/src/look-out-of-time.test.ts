// A look that runs out of time leaves every picture that shows the file as it is, names it, and removes the one of a
// slide that changed; the next look goes on from a conversion that was finished. A stand-in soffice converts any file to
// a PDF of blank pages, at once or, told to be slow, later than any limit here.
import { chmodSync, existsSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { edit, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { textPdf } from "./testing/page-files.ts";
import { heavyPdf } from "./testing/pdf-bytes.ts";

let dir = "";
beforeEach(() => {
  dir = mkdtempSync(join(tmpdir(), "ao-late-"));
  writeFileSync(join(dir, "pages.pdf"), heavyPdf(6, 2));
  writeFileSync(join(dir, "count"), "");
  writeFileSync(
    join(dir, "soffice"),
    [
      "#!/bin/sh",
      'for a in "$@"; do [ "$prev" = "--outdir" ] && out="$a"; prev="$a"; last="$a"; done',
      `echo one >> "${dir}/count"`,
      `[ -f "${dir}/slow" ] && sleep 30`,
      'b=$(basename "$last")',
      `mkdir -p "$out" && cp "${dir}/pages.pdf" "$out/\${b%.*}.pdf"`,
      "",
    ].join("\n"),
  );
  chmodSync(join(dir, "soffice"), 0o755);
});
afterEach(() => {
  rmSync(dir, { recursive: true, force: true });
  removeCopies();
});

const ao = (...args: string[]): Promise<{ exit: number; text: string }> =>
  runAo(args, { PATH: process.env["PATH"] ?? "", SOFFICE: join(dir, "soffice") });
/** ao with two seconds, in which the stand-in converts nothing. */
async function late(...args: string[]): Promise<{ exit: number; text: string }> {
  writeFileSync(join(dir, "slow"), "");
  const said = await runAo(args, { PATH: process.env["PATH"] ?? "", SOFFICE: join(dir, "soffice"), AO_LIMIT_S: "2" });
  rmSync(join(dir, "slow"));
  return said;
}
const conversions = (): number => readFileSync(join(dir, "count"), "utf8").split("\n").length - 1;
const pictures = (file: string): string[] =>
  existsSync(`${file}.pages`) ? readdirSync(`${file}.pages`).sort().map((name) => join(`${file}.pages`, name)) : [];
const pictureOf = (file: string, n: number): string =>
  join(`${file}.pages`, `${/\d+-([a-z0-9]+)\.md$/u.exec(slidePath(file, n))?.[1]}.png`);
const TITLE = /^\{[a-z0-9]+\} title · .*: /u;
/** The paths of pictures the answer names. */
const named = (text: string): string[] => [...text.matchAll(/^(\/\S.*?\.png) · /gmu)].map((m) => m[1] ?? "").sort();

describe("a deck's look that runs out of time", () => {
  it.each([
    ["the whole deck", []],
    ["some of its slides, one that changed among them", ["--pages", "1-6"]],
  ])("keeps and names the pictures of the slides that did not change, of %s", async (_, asked) => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    await ao("look", file);
    const [all, three] = [pictures(file), pictureOf(file, 3)];
    edit(file, 3, TITLE, (l) => `${l} (revised)`);
    await late("save", file);
    const looked = await late("look", file, ...asked);
    const rest = all.filter((path) => path !== three);
    expect({ all: all.length, exit: looked.exit, left: pictures(file), named: named(looked.text) }).toEqual({
      all: 6,
      exit: 1,
      left: rest,
      named: rest,
    });
    expect(looked.text).not.toMatch(/0 of 6 slides|Read these/u);
    expect(looked.text).toContain(`--pages 3 draws them.`);
  }, 60_000);

  it("has nothing left to draw where no slide asked for changed, with no folder open too", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("look", file);
    const all = pictures(file);
    const looked = await late("look", file);
    expect({ exit: looked.exit, left: pictures(file), named: named(looked.text) }).toEqual({ exit: 0, left: all, named: all });
    expect(looked.text).not.toContain("draws them");
  }, 60_000);
});

describe("a Word file's or a PDF's look that runs out of time", () => {
  it("names the pages drawn before, and once the file changed says they are of the file before", async () => {
    const file = written("Slip.docx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    await ao("close", file);
    await ao("look", file);
    const all = pictures(file);
    const same = await late("look", file);
    expect({ all: all.length, named: named(same.text), left: pictures(file) }).toEqual({ all: 6, named: all, left: all });
    await ao("open", file);
    const body = join(`${file}.ao`, "body.md");
    writeFileSync(body, `# Rules of the slip\n${readFileSync(body, "utf8")}`);
    await late("save", file);
    const changed = await late("look", file);
    expect({ named: named(changed.text), left: pictures(file) }).toEqual({ named: [], left: all });
    expect(changed.text).toContain("as it was before its last change");
  }, 60_000);

  it("names a PDF's pages drawn before", async () => {
    const file = written("Slip.pdf", textPdf([{ lines: ["Rules of the slip"] }, { lines: ["No fires."] }]));
    await ao("look", file);
    const looked = await runAo(["look", file], { AO_LIMIT_S: "0.001" });
    expect({ exit: looked.exit, named: named(looked.text) }).toEqual({ exit: 0, named: pictures(file) });
    expect(pictures(file)).toHaveLength(2);
  }, 60_000);
});

describe("a finished conversion", () => {
  it("serves the looks after it until the file changes, and goes when the folder closes", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    await ao("look", file);
    const one = conversions();
    await ao("look", file);
    await ao("look", file, "--pages", "2");
    const again = conversions();
    edit(file, 3, TITLE, (l) => `${l} (revised)`);
    await ao("save", file);
    const saved = conversions();
    await ao("look", file);
    expect({ one, again, saved, after: conversions() }).toEqual({ one: 1, again: 1, saved: 2, after: 2 });
    await ao("close", file);
    expect(readdirSync(join(file, "..")).filter((name) => name !== "Deck.pptx")).toEqual([]);
  }, 60_000);
});
