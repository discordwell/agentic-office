// A save or a look draws the slides as they are now, each at its file's name, and says why where it cannot draw.
import { chmodSync, existsSync, mkdtempSync, readdirSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { basename, join } from "node:path";
import { diskHost } from "@agentic-office/host/host";
import { afterEach, beforeAll, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { heavyPdf } from "./testing/pdf-bytes.ts";

let dir = "";

describe("drawn", () => {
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

  /** Slide n's drawing, named as its file is now. */
  const drawingOf = (file: string, n: number): string => basename(slidePath(file, n)).replace(/md$/u, "png");

  const drawings = (file: string): string[] =>
    existsSync(`${file}.pages`) ? readdirSync(`${file}.pages`).sort() : [];

  const TITLE = /^\{[a-z0-9]+\} title · .*: /u;

  const revised = (l: string): string => `${l} (revised)`;

  describe("a deck's drawings, named as its slides' files", () => {
    it("draws the slides a save changed, and gives the others' drawings the numbers they have now that one before them is deleted", async () => {
      const file = written("Deck.pptx", generatedDeck("briefing.12"));
      await aoDrawing(12, "open", file);
      await aoDrawing(12, "look", file, "--pages", "1-6");
      rmSync(slidePath(file, 2));
      for (const n of [3, 4]) edit(file, n, TITLE, revised);
      const saved = await aoDrawing(11, "save", file);
      expect({ exit: saved.exit, drawn: drawings(file) }).toEqual({ exit: 0, drawn: [1, 2, 3, 4, 5].map((n) => drawingOf(file, n)) });
    }, 60_000);
  });

  it("a look counts the slides, and only a save says how many there were before it", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.12"));
    await aoDrawing(12, "open", file);
    rmSync(slidePath(file, 2));
    edit(file, 3, TITLE, revised);
    const counted = (text: string): string[] => text.split("\n").filter((l) => /^- \d+ slides\b/u.test(l));
    expect(counted((await aoDrawing(11, "save", file)).text)).toEqual([expect.stringMatching(/ before this save$/u)]);
    expect(counted((await aoDrawing(11, "look", file)).text)).toEqual(["- 11 slides"]);
  }, 60_000);

  describe("a call replaces only the drawings of the slides it draws", () => {
    it("keeps a save's drawings of other slides through a look at one slide", async () => {
      const file = written("Deck.pptx", generatedDeck("briefing.12"));
      await aoDrawing(12, "open", file);
      for (const n of [3, 4, 5]) edit(file, n, TITLE, revised);
      await aoDrawing(12, "save", file);
      const looked = await aoDrawing(12, "look", file, "--pages", "2");
      expect({ exit: looked.exit, drawn: drawings(file) }).toEqual({
        exit: 0,
        drawn: [2, 3, 4, 5].map((n) => drawingOf(file, n)).sort(),
      });
    }, 60_000);

    it("leaves no older drawing of a slide whose change a save did not write", async () => {
      const file = written("Deck.pptx", generatedDeck("briefing.6"));
      await aoDrawing(6, "open", file);
      await aoDrawing(6, "look", file);
      // A height the table's text does not fit is not written.
      edit(file, 4, /^\{[a-z0-9]+\} content · table /u, (l) => l.replace(/ h [\d.]+/u, " h 0.10"));
      const saved = await aoDrawing(6, "save", file);
      const four = drawingOf(file, 4);
      expect({
        refused: saved.exit,
        drawn: drawings(file).length,
        four: drawings(file).includes(four),
      }).toEqual({ refused: 1, drawn: 5, four: false });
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
});

describe("the deck as it was before", () => {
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
});

describe("a save that closes", () => {
  afterEach(removeCopies);

  const UNDRAWN = "The slides this save changed are not drawn, as it closes the folder: ao look";

  it("says a closing save's slides are not drawn and how to draw them", async () => {
    const file = written("Grebe counts.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides", "02.md"), `# slide · layout "Title Only"\ntitle: Grebe counts\n`);
    const closed = await ao("save", file, "--close");
    expect(closed.exit).toBe(0);
    expect(closed.text).toContain(`${UNDRAWN} "${file}" draws them.`);
    await ao("open", file);
    const idle = await ao("save", file, "--close");
    expect(idle.text).not.toContain(UNDRAWN);
  });
});
