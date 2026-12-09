// What ao's drawings of a deck hand LibreOffice: a copy whose date, footer and slide-number placeholders state on each
// run and paragraph the look they take from their layout and master, so LibreOffice draws them as PowerPoint does
// (render/deck-copy.ts), with the file on disk left as it was. A stand-in soffice keeps each deck it is given and
// converts it to a blank page, so no LibreOffice is needed; the harness runs the real one.
import {
  chmodSync,
  mkdirSync,
  mkdtempSync,
  readdirSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeAll, beforeEach, describe, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import { runAo } from "./cli.ts";
import { edit } from "./testing/deck-folder.ts";
import { footerDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { heavyPdf } from "./testing/pdf-bytes.ts";

let dir = "";
let soffice = "";
const sent = (): string => join(dir, "sent");

beforeAll(() => {
  dir = mkdtempSync(join(tmpdir(), "ao-deck-footers-"));
  soffice = join(dir, "soffice");
  writeFileSync(join(dir, "page.pdf"), heavyPdf(1, 2));
  writeFileSync(
    soffice,
    `#!/bin/sh\nfor a in "$@"; do [ "$prev" = "--outdir" ] && out="$a"; prev="$a"; last="$a"; done\nb=$(basename "$last")\nn=$(ls "${sent()}" | wc -l | tr -d ' ')\ncp "$last" "${sent()}/deck-$n.pptx"\nmkdir -p "$out" && cp "${join(dir, "page.pdf")}" "$out/\${b%.*}.pdf"\n`,
  );
  chmodSync(soffice, 0o755);
  return () => rmSync(dir, { recursive: true, force: true });
});
/** An empty folder for the decks the stand-in is given from now on. */
function sentAfresh(): void {
  rmSync(sent(), { recursive: true, force: true });
  mkdirSync(sent());
}
beforeEach(sentAfresh);
afterEach(removeCopies);

const ao = (...args: string[]) =>
  runAo(args, { PATH: process.env["PATH"] ?? "", SOFFICE: soffice });

/** Each placeholder's first paragraph as the deck LibreOffice was given states it: alignment, size, face, colour. */
function stated(bytes: Uint8Array): Record<string, unknown> {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const deck = readDeck(opened.doc);
  if (!deck.ok) throw new Error(deck.refusal.detail);
  const out: Record<string, unknown> = {};
  for (const piece of deck.model.slides[0]?.pieces ?? []) {
    const p = piece.text?.paragraphs[0];
    const run = p?.runs[0];
    if (piece.placeholder === null || p === undefined || run === undefined || run.kind === "math")
      continue;
    const { align } = p.props;
    const { size, font, color } = run.props;
    out[piece.placeholder.type] = { align, size, font, color };
  }
  return out;
}

const sentDecks = (): Uint8Array[] =>
  readdirSync(sent())
    .sort()
    .map((f) => new Uint8Array(readFileSync(join(sent(), f))));

// The master's footers as the deck writes them: 12 pt, the date left, the footer centred, the number right, in the
// presentation's text face (the theme's minor font) and tx1, which the theme draws 000000. The date states 10 pt.
const MINOR = { theme: "minor", script: "lt" };
const BLACK = { rgb: "000000", mods: [] };
const STATED = {
  title: { align: undefined, size: undefined, font: undefined, color: undefined },
  dt: { align: "l", size: 1000, font: MINOR, color: BLACK },
  ftr: { align: "ctr", size: 1200, font: MINOR, color: BLACK },
  sldNum: { align: "r", size: 1200, font: MINOR, color: BLACK },
};

describe("a deck's drawing states its footers' inherited look for LibreOffice", () => {
  it("ao look draws a copy whose date, footer and number state their look, and the file stays as it was", async () => {
    const file = written("Deck.pptx", footerDeck());
    const before = readFileSync(file);
    const looked = await ao("look", file);
    expect(looked.exit).toBe(0);
    const decks = sentDecks();
    expect(decks.length).toBeGreaterThan(0);
    for (const d of decks) expect(stated(d)).toEqual(STATED);
    expect(readFileSync(file).equals(before)).toBe(true);
  }, 60_000);

  it("ao look --pages draws the same copy", async () => {
    const file = written("Deck.pptx", footerDeck());
    const looked = await ao("look", file, "--pages", "1");
    expect(looked.exit).toBe(0);
    const decks = sentDecks();
    expect(decks.length).toBe(1);
    for (const d of decks) expect(stated(d)).toEqual(STATED);
  }, 60_000);

  it("a save draws its changed slide, and the version before it, from the copy", async () => {
    const file = written("Deck.pptx", footerDeck());
    await ao("open", file);
    edit(file, 1, /^\{[a-z0-9]+\} title · .*: /u, (l) => `${l} (revised)`);
    sentAfresh();
    const saved = await ao("save", file);
    expect(saved.exit).toBe(0);
    const decks = sentDecks();
    expect(decks.length).toBeGreaterThan(0);
    for (const d of decks) expect(stated(d)).toEqual(STATED);
  }, 60_000);
});
