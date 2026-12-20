// Over MCP a look and a deck's save answer with their drawings as images, where the command line names PNG files for
// a model to read in a call of its own. A stand-in soffice converts any file at once to one PDF of blank pages, so the
// drawings need no LibreOffice.
import { chmodSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeAll, describe, expect, it } from "vitest";
import type { McpAnswer } from "@agentic-office/tools/mcp";
import { aoServer, type AoServer } from "./mcp.ts";
import { edit, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { heavyPdf } from "./testing/pdf-bytes.ts";
import { wordFile } from "./testing/word.ts";

const SLIDES = 12;
let dir = "";
let soffice = "";
const servers: AoServer[] = [];

beforeAll(() => {
  dir = mkdtempSync(join(tmpdir(), "ao-mcp-drawings-"));
  const pdf = join(dir, "pages.pdf");
  writeFileSync(pdf, heavyPdf(SLIDES, 4));
  soffice = join(dir, "soffice");
  writeFileSync(
    soffice,
    `#!/bin/sh\nfor a in "$@"; do [ "$prev" = "--outdir" ] && out="$a"; prev="$a"; last="$a"; done\nb=$(basename "$last")\nmkdir -p "$out" && cp "${pdf}" "$out/\${b%.*}.pdf"\n`,
  );
  chmodSync(soffice, 0o755);
  return () => rmSync(dir, { recursive: true, force: true });
});
afterEach(async () => {
  for (const s of servers.splice(0)) await s.close();
  removeCopies();
});

function server(): AoServer {
  const s = aoServer({ PATH: process.env["PATH"] ?? "", SOFFICE: soffice });
  servers.push(s);
  return s;
}

const png = (path: string): string => readFileSync(path).toString("base64");
/** The PNG files the answer's text asks to be read. */
const askedToRead = (a: McpAnswer): string[] =>
  a.text
    .split("\n")
    .filter((l) => /\bread\b/iu.test(l))
    .flatMap((l) => l.split(" ").filter((w) => w.endsWith(".png")));
const readLines = (a: McpAnswer): number =>
  a.text.split("\n").filter((l) => /\bread\b/iu.test(l)).length;
/** Slide n's drawing: named by the anchor its file in the folder holds. */
const slide = (file: string, n: number): string =>
  join(`${file}.pages`, `${/\d+-([a-z0-9]+)\.md$/u.exec(slidePath(file, n))?.[1] ?? ""}.png`);

describe("ao mcp's answers with drawings", () => {
  it("a deck's save carries the slides it drew, in order, and asks no read of them", async () => {
    const file = written("Deck.pptx", generatedDeck(`briefing.${SLIDES}`));
    const s = server();
    await s.service.call("open", { path: file });
    for (const n of [3, 4, 5])
      edit(file, n, /^\{[a-z0-9]+\} title · .*: /u, (l) => `${l} (revised)`);
    const saved = await s.service.call("save", { path: file });
    expect({ isError: saved.isError, images: saved.images, reads: readLines(saved) }).toEqual({
      isError: false,
      images: [3, 4, 5].map((n) => png(slide(file, n))),
      reads: 0,
    });
  }, 60_000);

  it("a deck's look at some slides carries their drawings and asks no read of them", async () => {
    const file = written("Deck.pptx", generatedDeck(`briefing.${SLIDES}`));
    const s = server();
    await s.service.call("open", { path: file });
    const looked = await s.service.call("look", { path: file, pages: "2,4", zoom: 2 });
    expect({ isError: looked.isError, images: looked.images, reads: readLines(looked) }).toEqual({
      isError: false,
      images: [2, 4].map((n) => png(slide(file, n))),
      reads: 0,
    });
  }, 60_000);

  // A Word file is drawn through soffice, a PDF by itself: both carry their first pages and name the rest.
  for (const [kind, made] of [
    ["Word file", () => wordFile("Notice.docx", "<w:p><w:r><w:t>One paragraph.</w:t></w:r></w:p>")],
    ["PDF", () => written("Plans.pdf", heavyPdf(SLIDES, 4))],
  ] as const)
    it(`a ${kind}'s look carries its first pages in order and asks a read of the rest only`, async () => {
      const file = made();
      const looked = await server().service.call("look", { path: file });
      const page = (n: number): string =>
        join(`${file}.pages`, `page-${String(n).padStart(2, "0")}.png`);
      const k = looked.images?.length ?? 0;
      expect({
        isError: looked.isError,
        some: k > 0 && k < SLIDES,
        images: looked.images,
        asked: askedToRead(looked),
      }).toEqual({
        isError: false,
        some: true,
        images: Array.from({ length: k }, (_, i) => png(page(i + 1))),
        asked: Array.from({ length: SLIDES - k }, (_, i) => page(k + i + 1)),
      });
    }, 60_000);

  it("a Word file's look draws the pages asked, as --pages does, and names the forms pages takes", async () => {
    const file = wordFile("Notice.docx", "<w:p><w:r><w:t>One paragraph.</w:t></w:r></w:p>");
    const s = server();
    const looked = await s.service.call("look", { path: file, pages: "3" });
    expect({ isError: looked.isError, images: looked.images?.length }).toEqual({ isError: false, images: 1 });
    expect(looked.images).toEqual([png(join(`${file}.pages`, "page-03.png"))]);
    const last = await s.service.call("look", { path: file, pages: "last" });
    expect(last.text).toBe('ao: pages "last": write pages as 3, 3-5 or 1,4');
  }, 60_000);
});
