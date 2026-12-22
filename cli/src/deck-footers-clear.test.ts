// Nothing runs into a slide's footer unsaid, and a footer that changes for the whole deck is no loss of words.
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
import { box, type GPiece, writePptx } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import { afterEach, beforeAll, beforeEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { ao, edit, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { footerDeck } from "./testing/decks.ts";
import { copied, removeCopies, written } from "./testing/files.ts";
import { deckLineSet, deckOf, footOf, pointSlide } from "./testing/foot.ts";
import { heavyPdf } from "./testing/pdf-bytes.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";
import { drawing } from "./testing/toc.ts";

afterEach(removeCopies);

describe("a table that grows into it", () => {
  const footer: GPiece = {
    kind: "shape",
    name: "foot 9",
    ph: { type: "ftr", idx: 11 },
    box: box(1, 6.9, 8, 0.35),
    body: { paras: [{ runs: [{ text: "Weir and quay", size: 10 }] }] },
  };

  /** A deck whose slide 1 holds a title, `pieces` and a footer in front of them, opened. */
  async function opened(...pieces: GPiece[]): Promise<string> {
    const file = written("Weir.pptx", smallDeck("Weir", [{ layout: "Title Only", pieces: [titleOf("Weir"), ...pieces, footer] }]));
    expect((await ao("open", file)).exit).toBe(0);
    return file;
  }

  const text = (file: string): string => readFileSync(slidePath(file, 1), "utf8");

  const FOOTER_TOLD = /(?:footer|date|slide number|title)\b[^\n]*moving it /u;

  it("a table that grows into the footer is told what keeps it above it, and the footer nothing", async () => {
    const file = await opened();
    const rows = (n: number): string => Array.from({ length: n }, (_, i) => `  | Sluice ${i + 1} | Greased |`).join("\n");
    const path = slidePath(file, 1);
    const table = `table · x 1.00 y 1.80 w 9.00 h 4.80\n  | Gate | State |\n${rows(9)}`;
    writeFileSync(path, text(file).replace(/^\{\w+\} footer/mu, (m) => `${table}\n${m}`));
    expect((await ao("save", file)).exit).toBe(0);
    writeFileSync(path, text(file).replace(/^( *\| \{\w+\} Sluice 9 .*)$/mu, `$1\n${rows(5).replaceAll("Sluice", "Paddle")}`));
    const grown = await ao("save", file);
    expect(grown.text).toMatch(/in front of table [^\n]*; the ⚑ on \{\w+\}'s foot says what clears it/u);
    expect(grown.text).not.toMatch(FOOTER_TOLD);
    const said = /⚑ the table's foot runs [\d.]+ in past the top of the footer, at y 6\.90 in: add `· (text \d+ pt)`/u.exec(text(file));
    expect(said, text(file)).not.toBeNull();
    edit(file, 1, /\} table /u, (l) => `${l.replace(/ · text [\d–]+ pt/u, "")} · ${said?.[1]}`);
    await ao("save", file);
    expect(text(file)).not.toMatch(/⚑ (?:the table's foot|in front of table)/u);
    expect(text(file)).toMatch(/\} footer · x 1\.00 y 6\.90 /u);
  });
});

describe("words that end close above it", () => {
  /** The footers' row: the generator's master sets the three placeholders 6.95 in down, 0.4 in high. */
  const FOOT_Y = 6.95;

  const foot = (
    name: string,
    type: "dt" | "ftr" | "sldNum",
    idx: number,
    x: number,
    text: string,
  ): GPiece => ({
    kind: "shape",
    name,
    ph: { type, idx },
    box: box(x, FOOT_Y, 3, 0.4),
    body: { paras: [{ runs: [type === "sldNum" ? { text, field: "slidenum" } : { text }] }] },
  });

  /** A slide of two lines of text whose box ends `bottom` in down, set to its foot, over the three footers. */
  const slide = (n: number, bottom: number): { layout: "Blank"; pieces: GPiece[] } => ({
    layout: "Blank",
    pieces: [
      {
        kind: "shape",
        name: "Shifts",
        textBox: true,
        box: box(0.92, bottom - 1.2, 11.5, 1.2),
        body: {
          anchor: "b",
          paras: [
            { runs: [{ text: "Seed trays go out once the last frost has passed", size: 20 }] },
            { runs: [{ text: "Cold frames stay shut on windy nights", size: 20 }] },
          ],
        },
      },
      foot("Date 2", "dt", 10, 0.92, "March 2027"),
      foot("Footer 3", "ftr", 11, 4.42, "Potting shed rota"),
      foot("Number 4", "sldNum", 12, 9.42, String(n)),
    ],
  });

  /**
   * Three slides: text whose box ends 0.02 in into the footers' row, so its last line, over the box's 0.05 in inset,
   * ends about 0.03 in above them; text ending 0.4 in above them; and text that runs into them.
   */
  const shedDeck = (): Uint8Array =>
    writePptx({
      title: "Shed rota",
      theme: {
        name: "Office",
        colors: {
          dk1: "000000",
          lt1: "FFFFFF",
          dk2: "22304A",
          lt2: "E7E6E6",
          accent1: "1F4E79",
          accent2: "C55A11",
          accent3: "70AD47",
          accent4: "FFC000",
          accent5: "5B9BD5",
          accent6: "A5A5A5",
          hlink: "0563C1",
          folHlink: "954F72",
        },
        major: "Cambria",
        minor: "Calibri",
      },
      sectionTitleSize: 40,
      slides: [slide(1, FOOT_Y + 0.02), slide(2, FOOT_Y - 0.4), slide(3, FOOT_Y + 0.2)],
      charts: [],
      media: [],
      footerStyles: true,
    });

  describe("body text that ends just above a slide's footers", () => {
    it("is named by ao look with the gap; text clear of them or running into them is not", async () => {
      const file = written("Shed rota.pptx", shedDeck());
      expect((await runAo(["open", file], {})).exit).toBe(0);
      const look = await runAo(["look", file], drawing([["1"], ["2"], ["3"]]));
      expect(look.exit).toBe(0);
      const said = look.text.split("\n").filter((l) => /ends \d+\.\d\d in above its/u.test(l));
      expect(said).toHaveLength(1);
      const m =
        /^- slide 1: the text of "Seed trays go out once the .*" ends (\d+\.\d\d) in above its (date|footer|slide number), without touching it: leave 0\.1 in or more there/u.exec(
          said[0] ?? "",
        );
      expect(m).not.toBeNull();
      expect(Number(m?.[1])).toBeLessThan(0.1);
    });
  });
});

describe("changed for the whole deck", () => {
  const DECK = join(import.meta.dirname, "testing/libreoffice-masters.pptx");

  it("names no slide's footer line as words lost once deck.md's footer changes them", async () => {
    const file = copied(DECK, "Slipway.pptx");
    await ao("open", file);
    deckLineSet(file, "footer", "Orvane slipway, autumn");
    const saved = await ao("save", file);
    expect({
      exit: saved.exit,
      lost: saved.text.split("\n").filter((l) => l.includes("Orvane slipway, spring")),
      shown: footOf(file).map((s) => s.footer),
      line: / footer · .*: Orvane slipway, autumn$/mu.test(readFileSync(slidePath(file, 2), "utf8")),
    }).toEqual({
      exit: 0,
      lost: [],
      shown: [null, "Orvane slipway, autumn", "Orvane slipway, autumn", null],
      line: true,
    });
  });
});

describe("said a second time in a text box", () => {
  /** The receipt's lines under its head on the deck's foot. */
  function footSaid(text: string): string[] {
    const lines = text.split("\n");
    const from = lines.indexOf("The deck's footer and slide numbers:") + 1;
    if (from === 0) return [];
    const rest = lines.slice(from);
    const end = rest.findIndex((l) => !l.startsWith("- "));
    return rest.slice(0, end < 0 ? rest.length : end);
  }

  it("names the text boxes that say the footer or the number a second time, and leaves them", async () => {
    const foot = (n: number): string[] => [
      `text box · x 0.60 y 6.85 w 5.00 h 0.35 · text 10 pt: Tarnhollow survey`,
      `text box · x 9.00 y 6.85 w 1.20 h 0.35 · text 10 pt: Page ${n}`,
    ];
    const file = await deckOf("Tarnhollow.pptx", [pointSlide("Tarnhollow"), pointSlide("Orvane bank")]);
    for (const n of [2, 3]) for (const line of foot(n)) pieceAdded(file, n, line);
    await ao("save", file);
    deckLineSet(file, "footer", "Tarnhollow survey");
    deckLineSet(file, "slide numbers", "on, title slides too");
    const saved = await ao("save", file);
    const twice = footSaid(saved.text).filter((l) => l.includes(" also show "));
    const two = "\\{\\w+\\}, \\{\\w+\\}";
    expect({ exit: saved.exit, twice, footers: footOf(file).map((s) => s.footer) }).toEqual({
      exit: 0,
      twice: [
        expect.stringMatching(
          new RegExp(`^- Slides 2-3 also show the footer's words in a text box \\(${two}\\): delete those lines, or each slide shows them twice$`, "u"),
        ),
        expect.stringMatching(
          new RegExp(`^- Slides 2-3 also show a typed number \\(${two}\\): delete those lines, or each slide shows two$`, "u"),
        ),
      ],
      footers: [null, "Tarnhollow survey", "Tarnhollow survey"],
    });
  });
});

describe("as LibreOffice is given it", () => {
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
  });
});
