// ao's drawings of a deck show its date, footer and slide number as PowerPoint draws them: in the theme's face, at the
// master's size, where the master aligns them. LibreOffice draws a slide's footer that states no look in its own
// serif, centred, and leaves out a slide number whose layout holds no number field (render/deck-copy.ts). It runs the
// real soffice, SOFFICE or the one on the PATH, through a wrapper that keeps each PDF it writes, and reads the PDF with
// ao's own reader.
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
import { afterEach, beforeAll, describe, expect, it } from "vitest";
import { pdfiumEngine } from "@agentic-office/runtime/pdf";
import { sofficeOf } from "@agentic-office/host/soffice";
import { runAo } from "./cli.ts";
import { footerDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

let dir = "";
let wrapper = "";
const kept = (): string => join(dir, "kept");

beforeAll(() => {
  const real = sofficeOf(process.env);
  if (real === null) throw new Error("the harness needs LibreOffice: set SOFFICE to its soffice");
  dir = mkdtempSync(join(tmpdir(), "ao-footers-harness-"));
  wrapper = join(dir, "soffice");
  writeFileSync(
    wrapper,
    `#!/bin/sh\n"${real}" "$@"; s=$?\nfor a in "$@"; do [ "$prev" = "--outdir" ] && out="$a"; prev="$a"; done\nfor f in "$out"/*.pdf; do [ -f "$f" ] && cp "$f" "${kept()}/drawn-$(ls "${kept()}" | wc -l | tr -d ' ').pdf"; done\nexit $s\n`,
  );
  chmodSync(wrapper, 0o755);
  return () => rmSync(dir, { recursive: true, force: true });
});
afterEach(() => {
  removeCopies();
  rmSync(kept(), { recursive: true, force: true });
});

interface Line {
  readonly fonts: readonly string[];
  readonly size: number;
  readonly x0: number;
  readonly x1: number;
}

/** Each drawn line of the PDF's first page by its text: the faces of its glyphs, its size and its extent, in points. */
async function linesOf(pdf: Uint8Array): Promise<Map<string, Line>> {
  const engine = pdfiumEngine();
  try {
    const doc = await engine.open(pdf, 30_000);
    if ("refused" in doc) throw new Error(`the PDF did not open: ${doc.refused}`);
    const chars = (await doc.chars(0)).filter((c) => c.obj >= 0);
    const rows = new Map<string, typeof chars>();
    for (const c of chars) {
      const key = `${c.obj}:${Math.round(c.origin.y)}`;
      rows.set(key, [...(rows.get(key) ?? []), c]);
    }
    doc.close();
    return new Map(
      [...rows.values()].map((all): [string, Line] => {
        const cs = all.filter((c) => c.ch.trim() !== "");
        return [
          all
            .map((c) => c.ch)
            .join("")
            .trim(),
          {
            fonts: [...new Set(cs.map((c) => c.font.replace(/^[A-Z]{6}\+/u, "")))],
            size: Math.round(cs[0]?.size ?? 0),
            x0: Math.min(...cs.map((c) => c.rect.x0)),
            x1: Math.max(...cs.map((c) => c.rect.x1)),
          },
        ];
      }),
    );
  } finally {
    await engine.close();
  }
}

/** The PDFs LibreOffice wrote for one ao call. */
async function drawnBy(...args: string[]): Promise<Uint8Array[]> {
  rmSync(kept(), { recursive: true, force: true });
  mkdirSync(kept());
  const r = await runAo(args, { PATH: process.env["PATH"] ?? "", SOFFICE: wrapper });
  expect(r.exit).toBe(0);
  return readdirSync(kept())
    .sort()
    .map((f) => new Uint8Array(readFileSync(join(kept(), f))));
}

// The master's boxes (in from the slide's left, 0.1 in of inset inside each): the date at 0.92 in, 3 in wide; the
// footer at 4.42 in, 4.5 in wide; the number at 9.42 in, 3 in wide. 72 points an inch.
const PT = 72;
const DATE_LEFT = (0.92 + 0.1) * PT;
const FOOTER_MIDDLE = (4.42 + 4.5 / 2) * PT;
const NUMBER_RIGHT = (9.42 + 3.0 - 0.1) * PT;
/** The theme's minor face, Calibri, or its metric twin. */
const THEME_FACE = /^(Calibri|Carlito)\b/u;

function expectFooters(lines: Map<string, Line>): void {
  const date = lines.get("December 2026");
  const footer = lines.get("Confidential draft");
  const number = lines.get("1");
  expect({
    date: date?.fonts.every((f) => THEME_FACE.test(f)),
    footer: footer?.fonts.every((f) => THEME_FACE.test(f)),
    number: number?.fonts.every((f) => THEME_FACE.test(f)),
    sizes: [date?.size, footer?.size, number?.size],
  }).toEqual({ date: true, footer: true, number: true, sizes: [10, 12, 12] });
  expect(Math.abs((date?.x0 ?? 0) - DATE_LEFT)).toBeLessThan(2);
  expect(Math.abs(((footer?.x0 ?? 0) + (footer?.x1 ?? 0)) / 2 - FOOTER_MIDDLE)).toBeLessThan(2);
  expect(Math.abs((number?.x1 ?? 0) - NUMBER_RIGHT)).toBeLessThan(2);
}

describe("LibreOffice draws a deck's footers as PowerPoint does in ao's drawings", () => {
  it("ao look: the date, footer and number in the theme's face, at the master's sizes and places", async () => {
    const file = written("Deck.pptx", footerDeck());
    const pdfs = await drawnBy("look", file);
    expect(pdfs.length).toBe(1);
    for (const pdf of pdfs) expectFooters(await linesOf(pdf));
  }, 120_000);

  it("ao look --pages: the same", async () => {
    const file = written("Deck.pptx", footerDeck());
    const pdfs = await drawnBy("look", file, "--pages", "1");
    expect(pdfs.length).toBe(1);
    for (const pdf of pdfs) expectFooters(await linesOf(pdf));
  }, 120_000);
});
