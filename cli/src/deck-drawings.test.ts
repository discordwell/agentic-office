// A deck's drawings are read in the message of the command that makes them, so each one's path follows from the slide
// it draws, known before the call, and a call replaces only the drawings of the slides it draws. A stand-in soffice
// converts any file at once to a PDF of blank pages, so no LibreOffice is needed.
import {
  chmodSync,
  existsSync,
  mkdtempSync,
  readdirSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeAll, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { diskHost } from "@agentic-office/host/host";
import { edit, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { heavyPdf } from "./testing/pdf-bytes.ts";

let dir = "";
let soffice = "";

beforeAll(() => {
  dir = mkdtempSync(join(tmpdir(), "ao-deck-drawings-"));
  soffice = join(dir, "soffice");
  writeFileSync(
    soffice,
    `#!/bin/sh\nfor a in "$@"; do [ "$prev" = "--outdir" ] && out="$a"; prev="$a"; last="$a"; done\nb=$(basename "$last")\nmkdir -p "$out" && cp "${join(dir, "pages.pdf")}" "$out/\${b%.*}.pdf"\n`,
  );
  chmodSync(soffice, 0o755);
  return () => rmSync(dir, { recursive: true, force: true });
});
afterEach(removeCopies);

/** ao with the stand-in, which draws `pages` blank pages for whatever it converts. */
function aoDrawing(pages: number, ...args: string[]): Promise<{ exit: number; text: string }> {
  writeFileSync(join(dir, "pages.pdf"), heavyPdf(pages, 2));
  return runAo(args, { PATH: process.env["PATH"] ?? "", SOFFICE: soffice });
}

/** The anchor slide n's file is named by, as the folder holds it now. */
const anchorOf = (file: string, n: number): string =>
  /\d+-([a-z0-9]+)\.md$/u.exec(slidePath(file, n))?.[1] ?? `none for slide ${n}`;
const drawings = (file: string): string[] =>
  existsSync(`${file}.pages`) ? readdirSync(`${file}.pages`).sort() : [];
const TITLE = /^\{[a-z0-9]+\} title · .*: /u;
const revised = (l: string): string => `${l} (revised)`;

describe("a deck's drawings, named before the call", () => {
  it("draws each slide a save changed at the path its file names, though the save deletes a slide before it", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.12"));
    await aoDrawing(12, "open", file);
    const named = [3, 4].map((n) => `${anchorOf(file, n)}.png`).sort();
    rmSync(slidePath(file, 2));
    for (const n of [3, 4]) edit(file, n, TITLE, revised);
    const saved = await aoDrawing(11, "save", file);
    expect({ exit: saved.exit, drawn: drawings(file) }).toEqual({ exit: 0, drawn: named });
  }, 60_000);

  it("names in its guide the drawing of a slide by that slide's file", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await aoDrawing(6, "open", file);
    const guide = readFileSync(join(`${file}.ao`, "README.md"), "utf8");
    const one = slidePath(file, 1).slice(`${file}.ao/`.length);
    expect(guide).toContain(`\`${one}\` as \`Deck.pptx.pages/${anchorOf(file, 1)}.png\``);
  }, 60_000);
});

describe("a call replaces only the drawings of the slides it draws", () => {
  it("keeps a save's drawings of other slides through a look at one slide", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.12"));
    await aoDrawing(12, "open", file);
    for (const n of [3, 4, 5]) edit(file, n, TITLE, revised);
    await aoDrawing(12, "save", file);
    const looked = await aoDrawing(12, "look", file, "--pages", "2");
    expect({ exit: looked.exit, drawn: drawings(file) }).toEqual({
      exit: 0,
      drawn: [2, 3, 4, 5].map((n) => `${anchorOf(file, n)}.png`).sort(),
    });
  }, 60_000);

  it("leaves no older drawing of a slide whose change a save did not write", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await aoDrawing(6, "open", file);
    await aoDrawing(6, "look", file);
    // A table's frame height is not written: a table is drawn at its rows' heights.
    edit(file, 4, /^\{[a-z0-9]+\} content · table /u, (l) =>
      l.replace(/ h ([\d.]+)/u, (_, h: string) => ` h ${(Number(h) + 1).toFixed(2)}`),
    );
    const saved = await aoDrawing(6, "save", file);
    const four = `${anchorOf(file, 4)}.png`;
    expect({
      refused: saved.exit,
      drawn: drawings(file).length,
      four: drawings(file).includes(four),
    }).toEqual({ refused: 1, drawn: 5, four: false });
  }, 60_000);

  it("keeps the drawings of both passes of a save that copies a slide with a line added", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.12"));
    await aoDrawing(12, "open", file);
    edit(file, 9, TITLE, revised);
    const nine = `${anchorOf(file, 9)}.png`;
    const two = readFileSync(slidePath(file, 2), "utf8");
    const box = "text box · x 1.00 y 6.00 w 4.00 h 0.50: Only on the copy";
    const copy = /^notes \{/mu.test(two)
      ? two.replace(/^notes \{/mu, `${box}\nnotes {`)
      : `${two.trimEnd()}\n${box}\n`;
    writeFileSync(join(`${file}.ao`, "slides/02a.md"), copy);
    const saved = await aoDrawing(13, "save", file);
    expect({
      passes: saved.text.includes("Then the copied slides' added and deleted lines:"),
      nine: drawings(file).includes(nine),
    }).toEqual({ passes: true, nine: true });
  }, 60_000);
});

// Where no LibreOffice is, the reason given is the host's own, not "The slides could not be drawn (unreachable)".
describe("a deck's drawing where no LibreOffice is", () => {
  it("names why a save and a look draw nothing, in the host's words for no converter", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.12"));
    const none = { PATH: "" };
    await runAo(["open", file], none);
    edit(file, 3, TITLE, revised);
    const saved = await runAo(["save", file], none);
    const looked = await runAo(["look", file], none);
    const why = diskHost.noConverter();
    expect({ saved: saved.text.includes(why), looked: looked.text.includes(why) }).toEqual({
      saved: true,
      looked: true,
    });
  }, 60_000);
});
